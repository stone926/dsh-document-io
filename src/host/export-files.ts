import { randomUUID, createHash } from 'node:crypto';
import { mkdir, rm, rmdir, readFile, writeFile } from 'node:fs/promises';
import { basename, dirname, extname, isAbsolute, join, parse, relative, resolve, sep } from 'node:path';
import { symbols } from '@deepseek-ai/cordis';
import { FsError } from '@deepseek-ai/dsh-fs';
import { HarnessError } from '@deepseek-ai/dsh-llm';
import type { Context } from '@deepseek-ai/cordis';
import type { FsTarget, FsInfo, FsWriteIntent, FsErrorCode } from '@deepseek-ai/dsh-fs';
import type { ToolExecution } from '@deepseek-ai/dsh-tools';
import type { SandboxPolicyService } from '@deepseek-ai/dsh-sandbox-policy';
import type { Source } from '../service-types.js';
import type { PreparedBundleExport, BundleExportResult, ExportFile } from '../resource-types.js';
import { publicAlerts } from '../reading-facts.js';
import { RESOURCE_NAMESPACE } from '../resource-registry.js';
import { resultNotes } from '../presentation/notes.js';
import { escapeLine } from '../presentation/escape.js';
import { HostDocumentError, noteResidualExport } from './errors.js';
import { isPublishedFile, publishLocalBinary, type PublishedFileId } from './binary-publication.js';

type ExportExecution = Pick<ToolExecution, 'agent'> & { signal?: AbortSignal };
interface ExportSource extends Partial<Pick<Source, 'path' | 'identity'>> {
  target?: FsTarget;
  targetKey?: string;
  displayPath?: string;
}
interface SaveOptions {
  source: ExportSource;
  workspace: string;
  prepared: PreparedBundleExport;
  outputDir?: string | null;
  assertFresh: (signal?: AbortSignal) => void | Promise<void>;
}
interface WrittenFile {
  path: string;
  target: FsTarget;
  bytes: Buffer;
  binaryId?: PublishedFileId;
  version?: FsInfo['version'];
}

const abort = (signal?: AbortSignal) => signal?.throwIfAborted();
const binaryExportIntents = new WeakMap<object, Set<string>>();
export function isBinaryExportIntent(actor: object | undefined, target: FsTarget) {
  return !!actor && binaryExportIntents.get(actor)?.has(target.targetKey) === true;
}
async function sourceExportIntent<T>(actor: object, target: FsTarget, work: () => Promise<T>) {
  const targets = binaryExportIntents.get(actor) ?? new Set<string>();
  targets.add(target.targetKey);
  binaryExportIntents.set(actor, targets);
  try {
    return await work();
  } finally {
    targets.delete(target.targetKey);
    if (!targets.size) binaryExportIntents.delete(actor);
  }
}
const fsError = (code: FsErrorCode, message: string) => new FsError(message, code);

function safeStem(source?: ExportSource) {
  const sourcePath = source?.path ?? source?.target?.displayPath ?? source?.displayPath ?? 'document';
  let stem = basename(sourcePath, extname(sourcePath))
    .replace(/[<>:"/\\|?*\x00-\x1f]/g, '_')
    .replace(/[. ]+$/g, '')
    .trim()
    .slice(0, 100)
    .replace(/[. ]+$/g, '');
  if (!stem) stem = 'document';
  if (/^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])$/i.test(stem)) stem = `_${stem}`;
  return stem;
}

function safeRelativeName(name: unknown) {
  if (typeof name !== 'string' || !name || name.includes('\\') || name.startsWith('/') || /^[a-zA-Z]:/.test(name))
    throw new HostDocumentError('INVALID_ARGS', 'export file names must be safe relative paths');
  if (name.split('/').some((part) => !part || part === '.' || part === '..' || /[<>:"|?*\x00-\x1f]/.test(part)))
    throw new HostDocumentError('INVALID_ARGS', 'export file names must be safe relative paths');
  return name;
}

function asBuffer(data: Uint8Array): Buffer {
  return Buffer.isBuffer(data) ? data : Buffer.from(data.buffer, data.byteOffset, data.byteLength);
}

function sandboxPolicyFor(ctx: Context, exec: ExportExecution) {
  const service = ctx.get?.('sandboxPolicy') as SandboxPolicyService | undefined;
  if (ctx.fs.sandboxMode !== undefined && typeof service?.resolve !== 'function')
    throw new HarnessError(
      'Cannot export through a confined filesystem without its sandbox policy service.',
      'FS_SANDBOX_UNAVAILABLE',
    );
  const policy = service?.resolve?.(exec.agent?.session ? { session: exec.agent.session } : undefined);
  if (policy?.mode === 'read-only')
    throw fsError('FS_SANDBOX_DENIED', 'Document export is not permitted under the current read-only policy.');
  return policy;
}

function assertWithin(root: string, child: string, message: string) {
  const rel = relative(root, child);
  if (rel === '..' || rel.startsWith(`..${sep}`) || isAbsolute(rel)) throw fsError('FS_SANDBOX_DENIED', message);
}

async function assertNoSymlinkComponents(
  ctx: Context,
  absolutePath: string,
  cwd: string | undefined,
  { allowMissing = true, allowMissingParents = allowMissing, finalType }: { allowMissing?: boolean; allowMissingParents?: boolean; finalType?: 'file' | 'directory' } = {},
) {
  const full = resolve(absolutePath);
  const root = parse(full).root;
  const pieces = relative(root, full).split(sep).filter(Boolean);
  let current = root;
  for (let i = 0; i < pieces.length; i++) {
    current = join(current, pieces[i]!);
    const leaf = i === pieces.length - 1;
    const info = await ctx.fs.lstat(current, { cwd }, undefined);
    if (!info) {
      if (!(leaf ? allowMissing : allowMissingParents)) throw fsError('FS_NOT_FOUND', `Export path does not exist: ${escapeLine(current)}`);
      continue;
    }
    if (info.type === 'symlink')
      throw fsError('FS_NOT_REGULAR_FILE', `Export path contains a symbolic link: ${escapeLine(current)}`);
    if (!leaf && info.type !== 'directory')
      throw fsError('FS_NOT_REGULAR_FILE', `Export parent is not a directory: ${escapeLine(current)}`);
    if (leaf && finalType && info.type !== finalType)
      throw fsError('FS_NOT_REGULAR_FILE', `Export target is not a ${finalType}: ${escapeLine(current)}`);
    if (leaf) return info;
  }
  return undefined;
}

async function requireLocalProvider(ctx: Context): Promise<void> {
  const provider = (ctx.fs as Context['fs'] & { [key: symbol]: unknown })[symbols.original] ?? ctx.fs;
  let LocalFileSystem: typeof import('@deepseek-ai/dsh-fs-local').LocalFileSystem;
  try {
    ({ LocalFileSystem } = await import('@deepseek-ai/dsh-fs-local'));
  } catch {
    throw new HostDocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'Binary export requires the installed DSH LocalFileSystem provider.');
  }
  if (!(provider instanceof LocalFileSystem))
    throw new HostDocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'Export is supported only by the DSH LocalFileSystem provider.');
}

async function makeDirectories(
  ctx: Context,
  absPath: string,
  cwd: string | undefined,
  signal?: AbortSignal,
  { exclusive = false }: { exclusive?: boolean } = {},
) {
  abort(signal);
  const existing = await assertNoSymlinkComponents(ctx, absPath, cwd, { finalType: exclusive ? undefined : 'directory' });
  if (!exclusive && existing?.type === 'directory') return;
  const directoryTarget = await ctx.fs.resolve(absPath, { cwd, signal });
  const processPath = ctx.fs.processPath(directoryTarget);
  if (exclusive) {
    if (await ctx.fs.stat(directoryTarget, signal))
      throw fsError('FS_NOT_OBSERVED', `Export directory already exists: ${escapeLine(directoryTarget.displayPath)}`);
    await mkdir(processPath);
  } else await mkdir(processPath, { recursive: true });
  try {
    await assertNoSymlinkComponents(ctx, absPath, cwd, { allowMissing: false, finalType: 'directory' });
  } catch (error) {
    if (exclusive) await rm(processPath, { recursive: true, force: true }).catch(() => {});
    throw error;
  }
}

function assertCreateIntent(intent: FsWriteIntent, info: FsInfo | undefined, target: FsTarget) {
  if (info) throw fsError('FS_NOT_OBSERVED', `Export target already exists: ${escapeLine(target.displayPath)}`);
  if (intent.kind !== 'createIfAbsent') {
    throw fsError('FS_NOT_OBSERVED', `Export target is not authorized for creation: ${escapeLine(target.displayPath)}`);
  }
}

export async function saveExport(
  ctx: Context,
  exec: ExportExecution,
  { source, workspace, prepared, outputDir, assertFresh }: SaveOptions,
): Promise<BundleExportResult> {
  if (typeof workspace !== 'string' || !isAbsolute(workspace) || typeof assertFresh !== 'function')
    throw new HostDocumentError('INVALID_ARGS', 'export requires a workspace and source freshness guard');
  const signal = exec.signal,
    cwd = exec.agent?.session.header.cwd ?? workspace;
  await requireLocalProvider(ctx);
  const policy = sandboxPolicyFor(ctx, exec);
  const destination =
    outputDir === undefined
      ? join(resolve(workspace), '.agents', 'docio', 'export', `${safeStem(source)}-${randomUUID()}`)
      : typeof outputDir === 'string' && outputDir.trim() && !outputDir.includes('\0')
        ? resolve(cwd, outputDir)
        : undefined;
  if (!destination) throw new HostDocumentError('INVALID_ARGS', 'output_dir must name a new directory');
  if (policy?.mode === 'workspace-write')
    assertWithin(
      resolve(policy.workspaceRoot),
      destination,
      'Export path is outside the current workspace-write root.',
    );
  await assertNoSymlinkComponents(ctx, destination, cwd);
  const target = await ctx.fs.resolve(destination, { cwd, signal });
  const processDirectory = ctx.fs.processPath(target);
  const privateFolders = ['cache', 'resources', 'resources-v5', 'resources-v6', RESOURCE_NAMESPACE];
  const privateRoots = await Promise.all(privateFolders.map(folder => ctx.fs.resolve(join(workspace, '.agents', 'docio', folder), { cwd, signal })));
  if (privateRoots.some(root => ctx.fs.contains(root, target)))
    throw fsError('FS_SANDBOX_DENIED', 'Export cannot overwrite private document resources.');
  if (target.targetKey === source.identity) throw fsError('FS_SANDBOX_DENIED', 'Export cannot replace its source.');
  if (await ctx.fs.stat(target, signal))
    throw fsError('FS_NOT_OBSERVED', 'Export destination already exists; choose a new directory.');
  const entries: ExportFile[] = [],
    names = new Set<string>();
  for (const file of prepared.files ?? []) {
    const name = safeRelativeName(file.name);
    if (
      name === 'manifest.json' ||
      name.startsWith('.docio-') ||
      names.has(name.toLowerCase()) ||
      !(file.data instanceof Uint8Array) ||
      (file.encoding !== undefined && !['utf8', 'binary'].includes(file.encoding))
    )
      throw new HostDocumentError('INVALID_ARGS', 'invalid or duplicate bundle artifact');
    names.add(name.toLowerCase());
    entries.push({ ...file, name, data: asBuffer(file.data) });
  }
  if (!entries.length || (prepared.main !== null && !names.has(prepared.main?.toLowerCase() ?? '')))
    throw new HostDocumentError('INVALID_ARGS', 'missing required export artifact');
  const files = entries.map((file) => ({
    relativePath: file.name,
    bytes: file.data.length,
    sha256: createHash('sha256').update(file.data).digest('hex'),
  }));
  const manifest = {
    schemaVersion: 5,
    status: 'complete',
    publication: 'manifest-commit',
    source: prepared.source,
    representation: prepared.representation,
    selection: prepared.selection,
    format: prepared.format,
    main: prepared.main,
    files,
    coverage: prepared.coverage,
    alerts: publicAlerts(prepared.alerts),
  };
  entries.push({ name: 'manifest.json', data: Buffer.from(JSON.stringify(manifest, null, 2) + '\n') });
  await makeDirectories(ctx, dirname(destination), cwd, signal);
  await makeDirectories(ctx, destination, cwd, signal, { exclusive: true });
  const token = randomUUID(),
    marker = join(processDirectory, '.docio-incomplete');
  const written: WrittenFile[] = [],
    directories = new Set<string>();
  let committed = false;
  try {
    await writeFile(marker, token, { flag: 'wx', mode: 0o600 });
    for (const entry of entries) {
      abort(signal);
      await assertFresh(signal);
      const path = join(processDirectory, entry.name);
      assertWithin(processDirectory, path, 'Bundle artifact escaped its directory.');
      await makeDirectories(ctx, dirname(path), cwd, signal);
      let folder = dirname(path);
      while (folder !== processDirectory) {
        directories.add(folder);
        folder = dirname(folder);
      }
      const fileTarget = await ctx.fs.resolve(path, { cwd, signal });
      const info = await ctx.fs.stat(fileTarget, signal);
      if (info) throw fsError('FS_NOT_OBSERVED', 'A bundle artifact was concurrently created.');
      ctx.emit('fs/observed', fileTarget, { kind: 'absent' }, exec);
      const approved =
        prepared.format === 'source' && entry.name === prepared.main
          ? await sourceExportIntent(exec, fileTarget, () =>
              ctx.waterfall('fs/write-intent', fileTarget, exec, () => undefined),
            )
          : await ctx.waterfall('fs/write-intent', fileTarget, exec, () => undefined);
      const intent = approved ?? { kind: 'createIfAbsent' };
      assertCreateIntent(intent, info, fileTarget);
      const item: WrittenFile = { path, target: fileTarget, bytes: entry.data };
      if (
        entry.encoding === 'binary' ||
        (entry.encoding === undefined &&
          (/\.(png|jpe?g|webp|gif)$/i.test(entry.name) ||
            (prepared.format === 'source' && entry.name === prepared.main)))
      ) {
        await assertNoSymlinkComponents(ctx, path, cwd, { allowMissingParents: false });
        await publishLocalBinary(ctx.fs.processPath(fileTarget), entry.data, signal, id => {
          item.binaryId = id;
          written.push(item);
        });
        const after = await ctx.fs.stat(fileTarget, signal);
        if (!after || !item.binaryId || !await isPublishedFile(path, item.binaryId))
          throw fsError('FS_STALE_VERSION', 'Export target changed during binary publication.');
        item.version = after.version;
        ctx.emit('fs/observed', fileTarget, { kind: 'present', version: after.version }, exec);
      } else {
        const content = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(entry.data);
        const result = await ctx.fs.writeText(fileTarget, content, intent, signal, policy);
        item.version = result.version;
        written.push(item);
        if (entry.name === 'manifest.json') committed = true;
        ctx.emit('fs/observed', fileTarget, { kind: 'present', version: result.version }, exec);
      }
    }
    await rm(marker, { force: true }).catch(() => {});
    return {
      kind: 'docio-export',
      schemaVersion: 5,
      status: 'complete',
      source: prepared.source,
      representation: prepared.representation,
      selection: prepared.selection,
      format: prepared.format,
      bundle: {
        directory: target.displayPath,
        ...(prepared.main ? { mainFile: join(target.displayPath, prepared.main) } : {}),
        manifestPath: join(target.displayPath, 'manifest.json'),
        fileCount: entries.length,
        payloadBytes: files.reduce((sum, file) => sum + file.bytes, 0),
        totalBytes: entries.reduce((sum, file) => sum + file.data.length, 0),
        files,
      },
      coverage: prepared.coverage,
      notes: resultNotes(prepared.alerts, prepared.source.format),
    };
  } catch (error) {
    if (!committed) {
      try {
        const manifestPath = join(processDirectory, 'manifest.json');
        await assertNoSymlinkComponents(ctx, manifestPath, cwd, { allowMissing: true });
        committed = (await readFile(manifestPath)).equals(entries.at(-1)!.data);
      } catch {
      }
    }
    if (!committed) {
      let owned = false;
      try {
        owned = (await readFile(marker, 'utf8')) === token;
      } catch {
      }
      if (owned) {
        for (const file of written.reverse()) {
          try {
            await assertNoSymlinkComponents(ctx, file.path, cwd, { allowMissing: true });
            const info = await ctx.fs.stat(file.target);
            if (!info || (file.version !== undefined && info.version !== file.version)) continue;
            if (file.binaryId && !await isPublishedFile(file.path, file.binaryId)) continue;
            if ((await readFile(file.path)).equals(file.bytes))
              await ctx.fs.deleteFile(file.target, { version: info.version });
          } catch {
          }
        }
        for (const folder of [...directories].sort((a, b) => b.length - a.length)) await rmdir(folder).catch(() => {});
        await rm(marker, { force: true }).catch(() => {});
        try {
          await rmdir(processDirectory);
        } catch {
          noteResidualExport(error, target.displayPath);
        }
      }
    }
    throw error;
  }
}
