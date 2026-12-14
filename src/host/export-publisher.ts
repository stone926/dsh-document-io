import { randomUUID } from 'node:crypto';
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
import type { BundleFile, ExportFile } from '../resource-types.js';
import type {
  DirectoryExportResult,
  ExportAssetsSummary,
  ExportDeliveryKind,
  ExportEvidenceSummary,
  ExportOutputPlan,
  ExportResult,
  FileExportResult,
  PreparedExport,
} from '../export/types.js';
import { safeExportStem } from '../export/capabilities.js';
import { assertSingleFileDeliverable, buildEvidenceManifest, fileDigest, prepareEvidenceFiles, toBundleFile } from '../export/package.js';
import { RESOURCE_NAMESPACE } from '../resource-registry.js';
import { resultNotes } from '../presentation/notes.js';
import type { ImageGuidance } from '../presentation/image-guidance.js';
import { escapeLine } from '../presentation/escape.js';
import { HostDocumentError, noteResidualExport } from './errors.js';
import { isPublishedFile, publishLocalBinary, type PublishedFileId } from './binary-publication.js';

type ExportExecution = Pick<ToolExecution, 'agent'> & { signal?: AbortSignal };

export interface ExportSource extends Partial<Pick<Source, 'path' | 'identity'>> {
  target?: FsTarget;
  targetKey?: string;
  displayPath?: string;
}

export interface PublishExportOptions {
  source: ExportSource;
  workspace: string;
  prepared: PreparedExport;
  outputPlan: ExportOutputPlan;
  imageGuidance?: ImageGuidance;
  assertFresh: (signal?: AbortSignal) => void | Promise<void>;
}

interface PlannedWrite {
  group: 'main' | 'asset' | 'evidence';
  relativeName: string;
  absPath: string;
  rootAbsDir: string;
  data: Buffer;
  binaryEntry: boolean;
  exemptMutation: boolean;
  isCommitManifest?: boolean;
}

interface WrittenFile {
  path: string;
  target: FsTarget;
  bytes: Buffer;
  binaryId?: PublishedFileId;
  version?: FsInfo['version'];
}

interface MarkerState {
  path: string;
  token: string;
  directory: string;
  displayPath: string;
}

const abort = (signal?: AbortSignal) => signal?.throwIfAborted();
const binaryExportIntents = new WeakMap<object, Set<string>>();

export function isBinaryExportIntent(actor: object | undefined, target: FsTarget): boolean {
  return !!actor && binaryExportIntents.get(actor)?.has(target.targetKey) === true;
}

async function withBinaryExportIntent<T>(actor: object, target: FsTarget, work: () => Promise<T>): Promise<T> {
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

function safeStem(source?: ExportSource): string {
  return safeExportStem(source?.path ?? source?.target?.displayPath ?? source?.displayPath);
}

function safeRelativeName(name: unknown): string {
  if (typeof name !== 'string' || !name || name.includes('\\') || name.startsWith('/') || /^[a-zA-Z]:/.test(name)) {
    throw new HostDocumentError('INVALID_ARGS', 'export file names must be safe relative paths');
  }
  if (name.split('/').some(part => !part || part === '.' || part === '..' || /[<>:"|?*\x00-\x1f]/.test(part))) {
    throw new HostDocumentError('INVALID_ARGS', 'export file names must be safe relative paths');
  }
  return name;
}

function asBuffer(data: Uint8Array): Buffer {
  return Buffer.isBuffer(data) ? data : Buffer.from(data.buffer, data.byteOffset, data.byteLength);
}

function sandboxPolicyFor(ctx: Context, exec: ExportExecution) {
  const service = ctx.get?.('sandboxPolicy') as SandboxPolicyService | undefined;
  if (ctx.fs.sandboxMode !== undefined && typeof service?.resolve !== 'function') {
    throw new HarnessError(
      'Cannot export through a confined filesystem without its sandbox policy service.',
      'FS_SANDBOX_UNAVAILABLE',
    );
  }
  const policy = service?.resolve?.(exec.agent?.session ? { session: exec.agent.session } : undefined);
  if (policy?.mode === 'read-only') {
    throw fsError('FS_SANDBOX_DENIED', 'Document export is not permitted under the current read-only policy.');
  }
  return policy;
}

function assertWithin(root: string, child: string, message: string): void {
  const rel = relative(root, child);
  if (rel === '..' || rel.startsWith(`..${sep}`) || isAbsolute(rel)) {
    throw fsError('FS_SANDBOX_DENIED', message);
  }
}

function pathsOverlap(first: string, second: string): boolean {
  const a = resolve(first);
  const b = resolve(second);
  const relAB = relative(a, b);
  const relBA = relative(b, a);
  const insideAB = relAB === '' || (!relAB.startsWith(`..${sep}`) && relAB !== '..' && !isAbsolute(relAB));
  const insideBA = relBA === '' || (!relBA.startsWith(`..${sep}`) && relBA !== '..' && !isAbsolute(relBA));
  return insideAB || insideBA;
}

async function assertNoSymlinkComponents(
  ctx: Context,
  absolutePath: string,
  cwd: string | undefined,
  { allowMissing = true, allowMissingParents = allowMissing, finalType }: { allowMissing?: boolean; allowMissingParents?: boolean; finalType?: 'file' | 'directory' } = {},
) {
  if (typeof ctx.fs.lstat !== 'function') return undefined;
  const full = resolve(absolutePath);
  const root = parse(full).root;
  const pieces = relative(root, full).split(sep).filter(Boolean);
  let current = root;
  for (let i = 0; i < pieces.length; i++) {
    current = join(current, pieces[i]!);
    const leaf = i === pieces.length - 1;
    const info = await ctx.fs.lstat(current, { cwd }, undefined);
    if (!info) {
      if (!(leaf ? allowMissing : allowMissingParents)) {
        throw fsError('FS_NOT_FOUND', `Export path does not exist: ${escapeLine(current)}`);
      }
      continue;
    }
    if (info.type === 'symlink') {
      throw fsError('FS_NOT_REGULAR_FILE', `Export path contains a symbolic link: ${escapeLine(current)}`);
    }
    if (!leaf && info.type !== 'directory') {
      throw fsError('FS_NOT_REGULAR_FILE', `Export parent is not a directory: ${escapeLine(current)}`);
    }
    if (leaf && finalType && info.type !== finalType) {
      throw fsError('FS_NOT_REGULAR_FILE', `Export target is not a ${finalType}: ${escapeLine(current)}`);
    }
    if (leaf) return info;
  }
  return undefined;
}

async function detectLocalProvider(ctx: Context): Promise<boolean> {
  const provider = (ctx.fs as Context['fs'] & { [key: symbol]: unknown })[symbols.original] ?? ctx.fs;
  try {
    const { LocalFileSystem } = await import('@deepseek-ai/dsh-fs-local');
    return provider instanceof LocalFileSystem;
  } catch {
    return false;
  }
}

async function makeLocalDirectories(
  ctx: Context,
  absPath: string,
  cwd: string | undefined,
  signal?: AbortSignal,
  { exclusive = false }: { exclusive?: boolean } = {},
): Promise<boolean> {
  abort(signal);
  const existing = await assertNoSymlinkComponents(ctx, absPath, cwd, { finalType: exclusive ? undefined : 'directory' });
  if (!exclusive && existing?.type === 'directory') return false;
  const directoryTarget = await ctx.fs.resolve(absPath, { cwd, signal });
  const processPath = ctx.fs.processPath(directoryTarget);
  if (exclusive) {
    if (await ctx.fs.stat(directoryTarget, signal)) {
      throw fsError('FS_NOT_OBSERVED', `Export directory already exists: ${escapeLine(directoryTarget.displayPath)}`);
    }
    await mkdir(processPath);
  } else {
    await mkdir(processPath, { recursive: true });
  }
  try {
    await assertNoSymlinkComponents(ctx, absPath, cwd, { allowMissing: false, finalType: 'directory' });
  } catch (error) {
    if (exclusive) await rm(processPath, { recursive: true, force: true }).catch(() => {});
    throw error;
  }
  return true;
}

function assertCreateIntent(intent: FsWriteIntent, info: FsInfo | undefined, target: FsTarget): void {
  if (info) throw fsError('FS_NOT_OBSERVED', `Export target already exists: ${escapeLine(target.displayPath)}`);
  if (intent.kind !== 'createIfAbsent') {
    throw fsError('FS_NOT_OBSERVED', `Export target is not authorized for creation: ${escapeLine(target.displayPath)}`);
  }
}

function isBinaryEntry(entry: ExportFile, prepared: PreparedExport, isMainFile: boolean): boolean {
  if (entry.encoding === 'binary') return true;
  if (entry.encoding === 'utf8') return false;
  return /\.(png|jpe?g|webp|gif|pdf|docx?|xlsx?|pptx?|odt|ods|odp|epub|mobi|azw3|bin)$/i.test(entry.name)
    || ((prepared.category === 'convert' || prepared.format === 'original') && isMainFile);
}

function validateFileBatch(files: readonly ExportFile[], disallowReserved: boolean): ExportFile[] {
  const result: ExportFile[] = [];
  const names = new Set<string>();
  for (const file of files) {
    const name = safeRelativeName(file.name);
    if (
      (disallowReserved && (name.toLowerCase() === 'manifest.json' || name.startsWith('.docio-')))
      || names.has(name.toLowerCase())
      || !(file.data instanceof Uint8Array)
      || (file.encoding !== undefined && !['utf8', 'binary'].includes(file.encoding))
    ) {
      throw new HostDocumentError('INVALID_ARGS', 'invalid or duplicate export artifact');
    }
    names.add(name.toLowerCase());
    result.push({ ...file, name, data: asBuffer(file.data) });
  }
  return result;
}

interface ExportLocationPlan {
  delivery: ExportDeliveryKind;
  mainAbsPath?: string;
  dirAbsPath?: string;
  assetsAbsDir?: string;
  evidenceAbsDir?: string;
  distinctRoots: { label: string; absPath: string; isFile: boolean; requireAbsent: boolean }[];
}

function resolveExportLocations(
  source: ExportSource,
  workspace: string,
  cwd: string,
  prepared: PreparedExport,
  outputPlan: ExportOutputPlan,
  mainBatch: readonly ExportFile[],
  assetBatch: readonly ExportFile[],
): ExportLocationPlan {
  let delivery: ExportDeliveryKind;
  let mainAbsPath: string | undefined;
  let dirAbsPath: string | undefined;
  let assetsAbsDir: string | undefined;
  let evidenceAbsDir: string | undefined;

  if (outputPlan.kind === 'file') {
    assertSingleFileDeliverable(prepared, outputPlan.rawOutput!);
    delivery = 'file';
    mainAbsPath = resolve(cwd, outputPlan.rawOutput!);
    if (outputPlan.assets.enabled && outputPlan.assets.externalDir && assetBatch.length > 0) {
      assetsAbsDir = resolve(cwd, outputPlan.assets.externalDir);
    }
    if (outputPlan.evidence.enabled && outputPlan.evidence.externalDir) {
      evidenceAbsDir = resolve(cwd, outputPlan.evidence.externalDir);
    }
  } else if (outputPlan.kind === 'directory') {
    delivery = 'directory';
    dirAbsPath = resolve(cwd, outputPlan.rawOutput!);
    if (outputPlan.assets.enabled && assetBatch.length > 0) {
      assetsAbsDir = join(dirAbsPath, 'assets');
    }
    if (outputPlan.evidence.enabled) {
      evidenceAbsDir = join(dirAbsPath, 'evidence');
    }
  } else {
    const useDirectory = outputPlan.preferDirectoryWhenManaged
      || mainBatch.length > 1
      || (outputPlan.assets.enabled && assetBatch.length > 0)
      || outputPlan.evidence.enabled;
    const managedBase = join(resolve(workspace), '.agents', 'docio', 'export', `${safeStem(source)}-${randomUUID()}`);
    if (useDirectory) {
      delivery = 'directory';
      dirAbsPath = managedBase;
      if (outputPlan.assets.enabled && assetBatch.length > 0) {
        assetsAbsDir = join(dirAbsPath, 'assets');
      }
      if (outputPlan.evidence.enabled) {
        evidenceAbsDir = join(dirAbsPath, 'evidence');
      }
    } else {
      delivery = 'file';
      const ext = extname(prepared.defaultFileName || mainBatch[0]!.name);
      mainAbsPath = `${managedBase}${ext}`;
    }
  }

  const distinctRoots: ExportLocationPlan['distinctRoots'] = [];
  if (delivery === 'file') {
    distinctRoots.push({ label: 'output', absPath: mainAbsPath!, isFile: true, requireAbsent: true });
    if (outputPlan.assets.enabled && outputPlan.assets.externalDir) {
      distinctRoots.push({
        label: 'assets',
        absPath: resolve(cwd, outputPlan.assets.externalDir),
        isFile: false,
        requireAbsent: Boolean(assetsAbsDir),
      });
    }
    if (evidenceAbsDir) distinctRoots.push({ label: 'evidence', absPath: evidenceAbsDir, isFile: false, requireAbsent: true });
    for (let i = 0; i < distinctRoots.length; i++) {
      for (let j = i + 1; j < distinctRoots.length; j++) {
        if (pathsOverlap(distinctRoots[i]!.absPath, distinctRoots[j]!.absPath)) {
          throw new HostDocumentError(
            'INVALID_ARGS',
            `${distinctRoots[i]!.label} and ${distinctRoots[j]!.label} paths must not overlap.`,
          );
        }
      }
    }
  } else {
    distinctRoots.push({ label: 'output', absPath: dirAbsPath!, isFile: false, requireAbsent: true });
  }

  return { delivery, mainAbsPath, dirAbsPath, assetsAbsDir, evidenceAbsDir, distinctRoots };
}

function buildPlannedWrites(
  location: ExportLocationPlan,
  prepared: PreparedExport,
  mainBatch: readonly ExportFile[],
  assetBatch: readonly ExportFile[],
  evidencePayloadBatch: readonly ExportFile[],
  manifestBuffer: Buffer | undefined,
): PlannedWrite[] {
  const { delivery, mainAbsPath, dirAbsPath, assetsAbsDir, evidenceAbsDir } = location;
  const plannedWrites: PlannedWrite[] = [];
  if (assetsAbsDir) {
    for (const entry of assetBatch) {
      const absPath = join(assetsAbsDir, entry.name);
      assertWithin(assetsAbsDir, absPath, 'Export asset escaped its directory.');
      plannedWrites.push({
        group: 'asset',
        relativeName: entry.name,
        absPath,
        rootAbsDir: delivery === 'directory' ? dirAbsPath! : assetsAbsDir,
        data: entry.data,
        binaryEntry: isBinaryEntry(entry, prepared, false),
        exemptMutation: false,
      });
    }
  }
  if (delivery === 'file') {
    const entry = mainBatch[0]!;
    const binary = isBinaryEntry(entry, prepared, true);
    plannedWrites.push({
      group: 'main',
      relativeName: entry.name,
      absPath: mainAbsPath!,
      rootAbsDir: dirname(mainAbsPath!),
      data: entry.data,
      binaryEntry: binary,
      exemptMutation: binary && (prepared.category === 'convert' || prepared.format === 'original'),
    });
  } else {
    for (const entry of mainBatch) {
      const absPath = join(dirAbsPath!, entry.name);
      assertWithin(dirAbsPath!, absPath, 'Export artifact escaped its directory.');
      const isMainFile = prepared.main !== null && entry.name.toLowerCase() === prepared.main.toLowerCase();
      const binary = isBinaryEntry(entry, prepared, isMainFile);
      plannedWrites.push({
        group: 'main',
        relativeName: entry.name,
        absPath,
        rootAbsDir: dirAbsPath!,
        data: entry.data,
        binaryEntry: binary,
        exemptMutation: binary && (prepared.category === 'convert' || prepared.format === 'original') && isMainFile,
      });
    }
  }
  if (evidenceAbsDir) {
    const evidenceRootDir = delivery === 'directory' ? dirAbsPath! : evidenceAbsDir;
    for (const entry of evidencePayloadBatch) {
      const absPath = join(evidenceAbsDir, entry.name);
      assertWithin(evidenceAbsDir, absPath, 'Evidence artifact escaped its directory.');
      plannedWrites.push({
        group: 'evidence',
        relativeName: entry.name,
        absPath,
        rootAbsDir: evidenceRootDir,
        data: entry.data,
        binaryEntry: isBinaryEntry(entry, prepared, false),
        exemptMutation: false,
      });
    }
    const manifestAbsPath = join(evidenceAbsDir, 'manifest.json');
    plannedWrites.push({
      group: 'evidence',
      relativeName: 'manifest.json',
      absPath: manifestAbsPath,
      rootAbsDir: evidenceRootDir,
      data: manifestBuffer!,
      binaryEntry: false,
      exemptMutation: false,
      isCommitManifest: true,
    });
  }
  return plannedWrites;
}

function buildExportReceipt(
  delivery: ExportDeliveryKind,
  prepared: PreparedExport,
  mainBatch: readonly ExportFile[],
  mainBundleFiles: BundleFile[],
  assetBundleFiles: BundleFile[],
  evidencePayloadBundleFiles: BundleFile[],
  manifestBuffer: Buffer | undefined,
  mainDisplayTarget: FsTarget,
  assetsDisplayTarget: FsTarget | undefined,
  evidenceDisplayTarget: FsTarget | undefined,
  imageGuidance: PublishExportOptions['imageGuidance'],
): ExportResult {
  const assetsSummary: ExportAssetsSummary | undefined = assetsDisplayTarget && assetBundleFiles.length
    ? {
        directory: assetsDisplayTarget.displayPath,
        fileCount: assetBundleFiles.length,
        bytes: assetBundleFiles.reduce((sum, file) => sum + file.bytes, 0),
        files: assetBundleFiles,
      }
    : undefined;

  const evidenceBundleFiles: BundleFile[] = manifestBuffer
    ? [...evidencePayloadBundleFiles, toBundleFile('manifest.json', manifestBuffer)]
    : [];
  const evidenceSummary: ExportEvidenceSummary | undefined = evidenceDisplayTarget && manifestBuffer
    ? {
        directory: evidenceDisplayTarget.displayPath,
        manifestPath: join(evidenceDisplayTarget.displayPath, 'manifest.json'),
        fileCount: evidenceBundleFiles.length,
        bytes: evidenceBundleFiles.reduce((sum, file) => sum + file.bytes, 0),
        files: evidenceBundleFiles,
      }
    : undefined;

  const status: 'complete' | 'partial-assets' = prepared.coverage.assets === 'partial' ? 'partial-assets' : 'complete';
  const base = {
    kind: 'docio-export' as const,
    schemaVersion: 6 as const,
    status,
    source: prepared.source,
    format: prepared.format,
    category: prepared.category,
    representation: prepared.representation,
    selection: prepared.selection,
    ...(prepared.recalculated ? { recalculated: true as const } : {}),
    ...(prepared.pageCount !== undefined ? { pageCount: prepared.pageCount } : {}),
    ...(prepared.dpi !== undefined ? { dpi: prepared.dpi } : {}),
    ...(assetsSummary ? { assets: assetsSummary } : {}),
    ...(evidenceSummary ? { evidence: evidenceSummary } : {}),
    coverage: prepared.coverage,
    notes: resultNotes(prepared.alerts, prepared.source.format, imageGuidance),
  };

  if (delivery === 'file') {
    const only = mainBatch[0]!;
    const result: FileExportResult = {
      ...base,
      delivery: 'file',
      file: {
        path: mainDisplayTarget.displayPath,
        bytes: only.data.length,
        sha256: fileDigest(only.data),
      },
    };
    return result;
  }

  const payloadBytes = mainBundleFiles.reduce((sum, file) => sum + file.bytes, 0);
  const totalBytes = payloadBytes + (assetsSummary?.bytes ?? 0) + (evidenceSummary?.bytes ?? 0);
  const result: DirectoryExportResult = {
    ...base,
    delivery: 'directory',
    directory: {
      path: mainDisplayTarget.displayPath,
      ...(prepared.main ? { mainFile: join(mainDisplayTarget.displayPath, prepared.main) } : {}),
      fileCount: mainBundleFiles.length,
      payloadBytes,
      totalBytes,
      files: mainBundleFiles,
    },
  };
  return result;
}

async function rollbackPublishedExport(
  ctx: Context,
  cwd: string,
  isLocal: boolean,
  markers: readonly MarkerState[],
  written: readonly WrittenFile[],
  createdSubDirs: ReadonlySet<string>,
  createdExclusiveDirs: readonly { processPath: string; displayPath: string }[],
  error: unknown,
): Promise<void> {
  const ownedDirs = new Set<string>();
  for (const marker of markers) {
    try {
      if ((await readFile(marker.path, 'utf8')) === marker.token) {
        ownedDirs.add(marker.directory);
      }
    } catch {
    }
  }
  for (const file of [...written].reverse()) {
    try {
      if (isLocal) {
        await assertNoSymlinkComponents(ctx, file.path, cwd, { allowMissing: true });
      }
      const info = await ctx.fs.stat(file.target);
      if (!info || (file.version !== undefined && info.version !== file.version)) continue;
      if (file.binaryId && !await isPublishedFile(file.path, file.binaryId)) continue;
      if (!isLocal || (await readFile(file.path)).equals(file.bytes)) {
        await ctx.fs.deleteFile(file.target, { version: info.version });
      }
    } catch {
    }
  }
  if (isLocal) {
    for (const folder of [...createdSubDirs].sort((a, b) => b.length - a.length)) {
      await rmdir(folder).catch(() => {});
    }
    for (const marker of markers) {
      if (ownedDirs.has(marker.directory)) {
        await rm(marker.path, { force: true }).catch(() => {});
      }
    }
    for (const dir of [...createdExclusiveDirs].reverse()) {
      if (!ownedDirs.has(dir.processPath)) continue;
      try {
        await rmdir(dir.processPath);
      } catch {
        noteResidualExport(error, dir.displayPath);
      }
    }
  }
}

export async function publishExport(
  ctx: Context,
  exec: ExportExecution,
  { source, workspace, prepared, outputPlan, imageGuidance, assertFresh }: PublishExportOptions,
): Promise<ExportResult> {
  if (typeof workspace !== 'string' || !isAbsolute(workspace) || typeof assertFresh !== 'function') {
    throw new HostDocumentError('INVALID_ARGS', 'export requires a workspace and source freshness guard');
  }
  const signal = exec.signal;
  const cwd = exec.agent?.session.header.cwd ?? workspace;
  const policy = sandboxPolicyFor(ctx, exec);

  const mainBatch = validateFileBatch(prepared.mainFiles ?? [], true);
  if (!mainBatch.length) {
    throw new HostDocumentError('INVALID_ARGS', 'missing required export artifact');
  }
  const assetBatch = outputPlan.assets.enabled ? validateFileBatch(prepared.assetFiles ?? [], true) : [];
  const evidencePayloadBatch = outputPlan.evidence.enabled ? validateFileBatch(prepareEvidenceFiles(prepared), true) : [];

  const location = resolveExportLocations(source, workspace, cwd, prepared, outputPlan, mainBatch, assetBatch);
  const { delivery, mainAbsPath, dirAbsPath, assetsAbsDir, evidenceAbsDir, distinctRoots } = location;

  const privateFolders = ['cache', 'resources', 'resources-v5', 'resources-v6', RESOURCE_NAMESPACE];
  const privateRoots = await Promise.all(
    privateFolders.map(folder => ctx.fs.resolve(join(workspace, '.agents', 'docio', folder), { cwd, signal })),
  );

  const resolvedTargets = new Map<string, FsTarget>();
  for (const root of distinctRoots) {
    if (policy?.mode === 'workspace-write') {
      assertWithin(resolve(policy.workspaceRoot), root.absPath, 'Export path is outside the current workspace-write root.');
    }
    await assertNoSymlinkComponents(ctx, root.absPath, cwd);
    const target = await ctx.fs.resolve(root.absPath, { cwd, signal });
    if (privateRoots.some(privateRoot => ctx.fs.contains(privateRoot, target))) {
      throw fsError('FS_SANDBOX_DENIED', 'Export cannot overwrite private document resources.');
    }
    if (source.identity && target.targetKey === source.identity) {
      throw fsError('FS_SANDBOX_DENIED', 'Export cannot replace its source.');
    }
    if (root.requireAbsent && await ctx.fs.stat(target, signal)) {
      throw fsError(
        'FS_NOT_OBSERVED',
        root.isFile
          ? `Export file already exists: ${escapeLine(target.displayPath)}`
          : `Export directory already exists: ${escapeLine(target.displayPath)}`,
      );
    }
    resolvedTargets.set(root.absPath, target);
  }

  const mainDisplayTarget = delivery === 'file' ? resolvedTargets.get(mainAbsPath!)! : resolvedTargets.get(dirAbsPath!)!;
  const assetsDisplayTarget = assetsAbsDir
    ? (resolvedTargets.get(assetsAbsDir) ?? await ctx.fs.resolve(assetsAbsDir, { cwd, signal }))
    : undefined;
  const evidenceDisplayTarget = evidenceAbsDir
    ? (resolvedTargets.get(evidenceAbsDir) ?? await ctx.fs.resolve(evidenceAbsDir, { cwd, signal }))
    : undefined;

  const mainBundleFiles: BundleFile[] = delivery === 'file'
    ? [toBundleFile(basename(mainAbsPath!), mainBatch[0]!.data)]
    : mainBatch.map(file => toBundleFile(file.name, file.data));
  const assetBundleFiles: BundleFile[] = assetBatch.map(file => toBundleFile(file.name, file.data));
  const evidencePayloadBundleFiles: BundleFile[] = evidencePayloadBatch.map(file => toBundleFile(file.name, file.data));

  const manifestBuffer = evidenceAbsDir
    ? buildEvidenceManifest({
        prepared,
        delivery,
        outputPath: mainDisplayTarget.displayPath,
        mainFiles: mainBundleFiles,
        ...(assetsDisplayTarget ? { assetDirectory: assetsDisplayTarget.displayPath } : {}),
        assetFiles: assetBundleFiles,
        evidenceFiles: evidencePayloadBundleFiles,
      })
    : undefined;

  const plannedWrites = buildPlannedWrites(location, prepared, mainBatch, assetBatch, evidencePayloadBatch, manifestBuffer);

  const hasBinary = plannedWrites.some(item => item.binaryEntry);
  const isLocal = await detectLocalProvider(ctx);
  if (hasBinary && !isLocal) {
    throw new HostDocumentError(
      'DOCUMENT_BACKEND_UNAVAILABLE',
      'Binary export requires the installed DSH LocalFileSystem provider; text exports work on remote workspaces.',
    );
  }

  const createdExclusiveDirs: { processPath: string; displayPath: string }[] = [];
  const createdSubDirs = new Set<string>();
  const markers: MarkerState[] = [];
  const written: WrittenFile[] = [];
  let committed = false;

  const ensureExclusiveLocalDir = async (absDir: string, displayPath: string) => {
    await makeLocalDirectories(ctx, dirname(absDir), cwd, signal);
    await makeLocalDirectories(ctx, absDir, cwd, signal, { exclusive: true });
    const dirTarget = await ctx.fs.resolve(absDir, { cwd, signal });
    const processPath = ctx.fs.processPath(dirTarget);
    createdExclusiveDirs.push({ processPath, displayPath });
    const token = randomUUID();
    const markerPath = join(processPath, '.docio-incomplete');
    await writeFile(markerPath, token, { flag: 'wx', mode: 0o600 });
    markers.push({ path: markerPath, token, directory: processPath, displayPath });
  };

  try {
    if (isLocal) {
      if (delivery === 'directory') {
        await ensureExclusiveLocalDir(dirAbsPath!, mainDisplayTarget.displayPath);
      } else {
        await makeLocalDirectories(ctx, dirname(mainAbsPath!), cwd, signal);
        if (assetsAbsDir) await ensureExclusiveLocalDir(assetsAbsDir, assetsDisplayTarget!.displayPath);
        if (evidenceAbsDir) await ensureExclusiveLocalDir(evidenceAbsDir, evidenceDisplayTarget!.displayPath);
      }
    }

    for (const item of plannedWrites) {
      abort(signal);
      await assertFresh(signal);
      if (isLocal) {
        const parentAbs = dirname(item.absPath);
        await makeLocalDirectories(ctx, parentAbs, cwd, signal);
        const rootProcessDir = ctx.fs.processPath(await ctx.fs.resolve(item.rootAbsDir, { cwd, signal }));
        let folder = ctx.fs.processPath(await ctx.fs.resolve(parentAbs, { cwd, signal }));
        while (folder !== rootProcessDir && folder !== dirname(folder)) {
          createdSubDirs.add(folder);
          folder = dirname(folder);
        }
      }
      const fileTarget = await ctx.fs.resolve(item.absPath, { cwd, signal });
      const info = await ctx.fs.stat(fileTarget, signal);
      if (info) throw fsError('FS_NOT_OBSERVED', 'An export artifact was concurrently created.');
      ctx.emit('fs/observed', fileTarget, { kind: 'absent' }, exec);
      const approved = item.exemptMutation
        ? await withBinaryExportIntent(exec, fileTarget, () =>
            ctx.waterfall('fs/write-intent', fileTarget, exec, () => undefined),
          )
        : await ctx.waterfall('fs/write-intent', fileTarget, exec, () => undefined);
      const intent = approved ?? { kind: 'createIfAbsent' };
      assertCreateIntent(intent, info, fileTarget);
      const record: WrittenFile = {
        path: isLocal ? ctx.fs.processPath(fileTarget) : item.absPath,
        target: fileTarget,
        bytes: item.data,
      };
      if (item.binaryEntry) {
        await assertNoSymlinkComponents(ctx, item.absPath, cwd, { allowMissingParents: false });
        await publishLocalBinary(ctx.fs.processPath(fileTarget), item.data, signal, id => {
          record.binaryId = id;
          written.push(record);
        });
        const after = await ctx.fs.stat(fileTarget, signal);
        if (!after || !record.binaryId || !await isPublishedFile(record.path, record.binaryId)) {
          throw fsError('FS_STALE_VERSION', 'Export target changed during binary publication.');
        }
        record.version = after.version;
        ctx.emit('fs/observed', fileTarget, { kind: 'present', version: after.version }, exec);
      } else {
        const content = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(item.data);
        const result = await ctx.fs.writeText(fileTarget, content, intent, signal, policy);
        record.version = result.version;
        written.push(record);
        if (item.isCommitManifest) committed = true;
        ctx.emit('fs/observed', fileTarget, { kind: 'present', version: result.version }, exec);
      }
    }
    committed = true;
    for (const marker of markers) {
      await rm(marker.path, { force: true }).catch(() => {});
    }

    return buildExportReceipt(
      delivery, prepared, mainBatch, mainBundleFiles, assetBundleFiles, evidencePayloadBundleFiles,
      manifestBuffer, mainDisplayTarget, assetsDisplayTarget, evidenceDisplayTarget, imageGuidance,
    );
  } catch (error) {
    if (!committed) {
      await rollbackPublishedExport(ctx, cwd, isLocal, markers, written, createdSubDirs, createdExclusiveDirs, error);
    }
    throw error;
  }
}
