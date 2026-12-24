import { randomBytes, randomUUID } from 'node:crypto';
import { rm, rmdir, readFile, writeFile } from 'node:fs/promises';
import { basename, dirname, extname, isAbsolute, join, resolve } from 'node:path';
import { HarnessError } from '@deepseek-ai/dsh-llm';
import type { Context } from '@deepseek-ai/cordis';
import type { FsTarget, FsInfo, FsWriteIntent } from '@deepseek-ai/dsh-fs';
import { validateJsonSchemaValue, type ToolExecution } from '@deepseek-ai/dsh-tools';
import { exportSchema } from '../contracts.js';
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
import { assetDelivery, assertSingleFileDeliverable, buildEvidenceManifest, fileDigest, prepareEvidenceFiles, toBundleFile } from '../export/package.js';
import { RESOURCE_NAMESPACE } from '../resource-registry.js';
import { sourceRootUri } from '../resource-uri.js';
import { resultNotes } from '../presentation/notes.js';
import type { ImageGuidance } from '../presentation/image-guidance.js';
import { escapeLine } from '../presentation/escape.js';
import { HostDocumentError, noteResidualExport } from './errors.js';
import { isPublishedFile, publishLocalBinary, type PublishedFileId } from './binary-publication.js';
import { assertWithin, bindExportPaths, fsError, type ExportPaths } from './export-paths.js';
import { resolveWorkingDirectory } from './source.js';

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
  isMainFile?: boolean;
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
    const managedBase = join(resolve(workspace), '.agents', 'docio', 'export', `${safeStem(source)}-${randomBytes(6).toString('hex')}`);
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
        isMainFile,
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
  targets: {
    output: FsTarget;
    assets?: FsTarget;
    evidence?: FsTarget;
    mainFile?: FsTarget;
    manifest?: FsTarget;
  },
  imageGuidance: PublishExportOptions['imageGuidance'],
): ExportResult {
  const { output, assets, evidence, mainFile, manifest } = targets;
  const assetsSummary: ExportAssetsSummary | undefined = assets && assetBundleFiles.length
    ? {
        directory: assets.displayPath,
        fileCount: assetBundleFiles.length,
        bytes: assetBundleFiles.reduce((sum, file) => sum + file.bytes, 0),
        files: assetBundleFiles,
      }
    : undefined;

  const evidenceBundleFiles: BundleFile[] = manifestBuffer
    ? [...evidencePayloadBundleFiles, toBundleFile('manifest.json', manifestBuffer)]
    : [];
  const evidenceSummary: ExportEvidenceSummary | undefined = evidence && manifest && manifestBuffer
    ? {
        directory: evidence.displayPath,
        manifestPath: manifest.displayPath,
        fileCount: evidenceBundleFiles.length,
        bytes: evidenceBundleFiles.reduce((sum, file) => sum + file.bytes, 0),
        files: evidenceBundleFiles,
      }
    : undefined;

  const deliverySummary = assetDelivery(prepared, assetBundleFiles);
  const base = {
    kind: 'docio-export' as const,
    ...deliverySummary,
    root: sourceRootUri(prepared.source),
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
    notes: resultNotes(prepared.alerts, prepared.source.format, imageGuidance, {
      target: delivery,
      evidence: Boolean(evidenceSummary),
    }),
  };

  if (delivery === 'file') {
    const only = mainBatch[0]!;
    const result: FileExportResult = {
      ...base,
      delivery: 'file',
      file: {
        path: output.displayPath,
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
      path: output.displayPath,
      ...(mainFile && { mainFilePath: mainFile.displayPath }),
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
  paths: ExportPaths,
  markers: readonly MarkerState[],
  written: readonly WrittenFile[],
  createdSubDirs: ReadonlySet<string>,
  createdExclusiveDirs: readonly { processPath: string; displayPath: string }[],
  error: unknown,
): Promise<void> {
  const { isLocal } = paths;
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
        await paths.check(file.path);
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
  const cwd = (await resolveWorkingDirectory(ctx, exec)) ?? workspace;
  const policy = sandboxPolicyFor(ctx, exec);

  const mainBatch = validateFileBatch(prepared.mainFiles ?? [], true);
  if (!mainBatch.length) {
    throw new HostDocumentError('INVALID_ARGS', 'missing required export artifact');
  }
  const assetBatch = outputPlan.assets.enabled ? validateFileBatch(prepared.assetFiles ?? [], true) : [];
  const evidencePayloadBatch = outputPlan.evidence.enabled ? validateFileBatch(prepareEvidenceFiles(prepared), true) : [];

  const location = resolveExportLocations(source, workspace, cwd, prepared, outputPlan, mainBatch, assetBatch);
  const { delivery, mainAbsPath, dirAbsPath, assetsAbsDir, evidenceAbsDir, distinctRoots } = location;
  const confinedRoot = policy?.mode === 'workspace-write' ? resolve(policy.workspaceRoot) : undefined;
  const paths = await bindExportPaths(ctx, cwd, confinedRoot ?? workspace, signal);
  const { isLocal } = paths;
  for (const [index, root] of distinctRoots.entries()) {
    if (confinedRoot) {
      assertWithin(confinedRoot, root.absPath, 'Export path is outside the current workspace-write root.');
    }
    for (const other of distinctRoots.slice(index + 1)) {
      if (paths.overlap(root.absPath, other.absPath)) {
        throw new HostDocumentError('INVALID_ARGS', `${root.label} and ${other.label} paths must not overlap.`);
      }
    }
  }

  const privateFolders = ['cache', RESOURCE_NAMESPACE];
  const privateRoots = await Promise.all(
    privateFolders.map(folder => ctx.fs.resolve(join(workspace, '.agents', 'docio', folder), { cwd, signal })),
  );

  const resolvedTargets = new Map<string, FsTarget>();
  for (const root of distinctRoots) {
    await paths.check(root.absPath);
    const target = await paths.target(root.absPath);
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
    ? (resolvedTargets.get(assetsAbsDir) ?? await paths.target(assetsAbsDir))
    : undefined;
  const evidenceDisplayTarget = evidenceAbsDir
    ? (resolvedTargets.get(evidenceAbsDir) ?? await paths.target(evidenceAbsDir))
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
  if (hasBinary && !isLocal) {
    throw new HostDocumentError(
      'DOCUMENT_BACKEND_UNAVAILABLE',
      'Binary export requires the installed DSH LocalFileSystem provider; text exports work on remote workspaces.',
    );
  }

  // Resolve the exact planned files. A provider's display path may be a URI.
  const mainWrite = plannedWrites.find(write => write.isMainFile);
  const manifestWrite = plannedWrites.find(write => write.isCommitManifest);
  if (delivery === 'directory' && prepared.main !== null && !mainWrite) {
    throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Main file is missing from the export artifacts');
  }
  const receipt = buildExportReceipt(
    delivery, prepared, mainBatch, mainBundleFiles, assetBundleFiles, evidencePayloadBundleFiles,
    manifestBuffer, {
      output: mainDisplayTarget, assets: assetsDisplayTarget, evidence: evidenceDisplayTarget,
      mainFile: mainWrite && await paths.target(mainWrite.absPath),
      manifest: manifestWrite && await paths.target(manifestWrite.absPath),
    }, imageGuidance,
  );
  if (validateJsonSchemaValue(exportSchema, receipt).length) {
    throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid export receipt');
  }

  const createdExclusiveDirs: { processPath: string; displayPath: string }[] = [];
  const createdSubDirs = new Set<string>();
  const markers: MarkerState[] = [];
  const written: WrittenFile[] = [];
  let committed = false;

  const ensureExclusiveLocalDir = async (absDir: string, displayPath: string) => {
    await paths.makeDirectory(dirname(absDir));
    const processPath = await paths.makeDirectory(absDir, { exclusive: true });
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
        await paths.makeDirectory(dirname(mainAbsPath!));
        if (assetsAbsDir) await ensureExclusiveLocalDir(assetsAbsDir, assetsDisplayTarget!.displayPath);
        if (evidenceAbsDir) await ensureExclusiveLocalDir(evidenceAbsDir, evidenceDisplayTarget!.displayPath);
      }
    }

    for (const item of plannedWrites) {
      abort(signal);
      await assertFresh(signal);
      if (isLocal) {
        const parentAbs = dirname(item.absPath);
        let folder = await paths.makeDirectory(parentAbs);
        const rootProcessDir = parentAbs === item.rootAbsDir ? folder : ctx.fs.processPath(await paths.target(item.rootAbsDir));
        while (folder !== rootProcessDir && folder !== dirname(folder)) {
          createdSubDirs.add(folder);
          folder = dirname(folder);
        }
      }
      const fileTarget = await paths.target(item.absPath);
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
      if (isLocal) await paths.check(item.absPath, { allowMissingParents: false });
      if (item.binaryEntry) {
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

    return receipt;
  } catch (error) {
    if (!committed) {
      await rollbackPublishedExport(ctx, paths, markers, written, createdSubDirs, createdExclusiveDirs, error);
    }
    throw error;
  }
}
