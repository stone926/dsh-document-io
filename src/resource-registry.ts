import { sheetReference } from './view/worksheet-reference.js';
import type { ResourceState, ResourceSource, ReadingRecipe, PublishedResource, ImageResource } from './resource-types.js';
import { createHash, randomBytes } from 'node:crypto';
import { constants } from 'node:fs';
import { copyFile, mkdir, open, readdir, readFile, writeFile, rename, rm, link, lstat, realpath } from 'node:fs/promises';
import { join, resolve, basename, dirname } from 'node:path';
import { DocumentError, aborted } from './errors.js';
import { retryLockOpen } from './lock-file.js';
import { readArtifact, hashArtifact } from './cache.js';
import { addressedDigest, addressedDigestName, addressedName, replaceFile, storeAddressed, storeAddressedFile } from './addressed-files.js';
import { ResourcePayloads, resourceDigest, type PayloadLocator } from './resource-payloads.js';
import { ebookImageRoute, writeEbookImageBindings, readEbookImageBinding, readEbookTextBinding, loadEbookImageResult, publishEbookImageResult } from './ebook-image-cache.js';
import { embeddedResourceMount, parseResourceUri, resourceUri } from './resource-uri.js';
import { withNumericSuffix } from './embedded-document-payload.js';
import { isEbook } from './document-formats.js';
import { decodeStoredText, encodeStoredText } from './stored-text.js';
import { boundedTasks, FILE_TASKS } from './bounded-tasks.js';

import { DecodedStates } from './decoded-states.js';
export { parseResourceUri } from './resource-uri.js';
export const RESOURCE_NAMESPACE = 'resources-v7';
const NAMESPACE_PARTS = ['.agents', 'docio', RESOURCE_NAMESPACE] as const;
interface AliasRecord {
  alias: string;
  identity: string;
  mount: string;
  version?: number;
  highestVersion?: number;
  sourceHash?: string;
  observedAt?: string;
  bytes?: number;
  trigger?: 'initial' | 'bytes-changed' | 'recipe-changed';
  unitCount?: number;
  unitKind?: 'page' | 'slide' | 'sheet' | 'section';
  sheetNames?: string[];
  readChangePending?: boolean;
  sourceEverChanged?: boolean;
  historyHelpShown?: boolean;
}
interface AliasVersion { mount: string; version: number }
export interface ListedAliasVersion extends AliasVersion {
  current: boolean;
  sourceHash?: string;
  observedAt?: string;
  bytes?: number;
  trigger?: 'initial' | 'bytes-changed' | 'recipe-changed';
  unitCount?: number;
  unitKind?: 'page' | 'slide' | 'sheet' | 'section';
}
type ReadChangeNotice = 'change' | 'history-help';
interface ResourceRegistration { version: number; mount: string; payload: string; ebookImages?: string }
interface LockOwner { pid: number; token: string }
const errorCode = (error: unknown): unknown => error && typeof error === 'object' && 'code' in error ? error.code : undefined;
const isStoredTextArtifact = (name: string) => name.endsWith('.json') || name.endsWith('.lines');
const isAliasVersion = (value: unknown): value is number => typeof value === 'number' && Number.isSafeInteger(value) && value > 0;
const SOURCE_HASH = /^[0-9a-f]{64}$/u;

async function readLockOwner(filename: string): Promise<LockOwner> {
  const changed = () => Object.assign(new Error('Registry lock changed while reading its owner.'), { code: 'ENOENT' });
  const invalid = () => new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Invalid registry lock owner.');
  const before = await lstat(filename);
  if (!before.isFile() || before.isSymbolicLink() || before.size > 256) throw invalid();
  const handle = await retryLockOpen(() => open(filename, 'r'));
  try {
    const pinned = await handle.stat();
    if (!pinned.isFile() || pinned.size > 256) throw invalid();
    if (pinned.dev !== before.dev || pinned.ino !== before.ino) throw changed();
    const current = await lstat(filename);
    if (!current.isFile() || current.isSymbolicLink()) throw invalid();
    if (current.dev !== pinned.dev || current.ino !== pinned.ino) throw changed();
    const bytes = Buffer.alloc(257);
    let size = 0;
    while (size < bytes.length) {
      const read = await handle.read(bytes, size, bytes.length - size, size);
      if (!read.bytesRead) break;
      size += read.bytesRead;
    }
    if (size > 256) throw invalid();
    const after = await lstat(filename);
    if (!after.isFile() || after.isSymbolicLink()) throw invalid();
    if (after.dev !== pinned.dev || after.ino !== pinned.ino) throw changed();
    let owner: unknown;
    try { owner = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes.subarray(0, size))); }
    catch { throw invalid(); }
    if (!owner || typeof owner !== 'object' || !('pid' in owner) || !('token' in owner) ||
      !Number.isSafeInteger(owner.pid) || typeof owner.pid !== 'number' || owner.pid < 1 || typeof owner.token !== 'string' || !owner.token) throw invalid();
    return { pid: owner.pid, token: owner.token };
  } finally { await handle.close(); }
}

export const hash = (value: import('node:crypto').BinaryLike) => createHash('sha256').update(value).digest('hex');
const registryTooLarge = (reason: string, message = 'Published resource registry exceeds its size budget.') =>
  new DocumentError('DOCUMENT_TOO_LARGE', message, { stage: 'register', reason });
function serializationFailure(error: unknown): never {
  if (error instanceof RangeError) {
    const failure = registryTooLarge('serialization-failed', 'Published resource state cannot be serialized within the configured budget.');
    (failure as Error & { cause?: unknown }).cause = error;
    throw failure;
  }
  throw error;
}
export const jsonBytes = (value: unknown) => {
  try { return Buffer.from(JSON.stringify(value, null, 2) + '\n'); }
  catch (error) { return serializationFailure(error); }
};
export function journalDigest(lines: Iterable<string>) {
  const digest = createHash('sha256');
  let first = true;
  for (const line of lines) {
    digest.update((first ? '[\n  ' : ',\n  ') + (JSON.stringify(line) ?? 'null'));
    first = false;
  }
  digest.update(first ? '[]\n' : '\n]\n');
  return digest.digest('hex');
}
async function writeRegistryState(directory: string, state: ResourceState, maxBytes: number, signal?: AbortSignal) {
  const textPayloads = new Map<object, PayloadLocator | undefined>();
  if (isEbook(state.format)) for (const resource of Object.values(state.resources)) if (resource.type === 'text') textPayloads.set(resource, undefined);
  const payload = await new ResourcePayloads(directory, maxBytes, signal, textPayloads).save(state);
  const ebookImages = await writeEbookImageBindings(directory, state, payload, maxBytes, signal, textPayloads);
  const bytes = jsonBytes({ version: 6, mount: state.mount, payload, ...(ebookImages ? { ebookImages } : {}) });
  if (bytes.length > maxBytes) throw registryTooLarge('registry-budget-exceeded');
  const staging = join(directory, `.registry-${randomBytes(8).toString('hex')}.json`);
  try {
    await writeFile(staging, bytes, { flag: 'wx', mode: 0o600 });
    aborted(signal);
    await replaceFile(staging, join(directory, 'registry.json'), signal);
  } finally { await rm(staging, { force: true }); }
  return payload;
}

export class ResourceRegistry {
  workspace: string; root: string; maxBytes: number; waitMs: number; ready: Promise<void>;
  aliases = new Map<string, string>();
  private workbookSources = new Map<string, { mount: string; payload: string; source: ResourceSource }>();
  private readonly lastTouched = new Map<string, number>();
  private writtenSincePrune = 0;
  private activePrune?: Promise<{ removed: number; reclaimedBytes: number }>;
  private readonly resourceStoreMaxBytes: number;

  private rememberWorkbookSource(state: ResourceState, payload: string) {
    if (state.format !== 'xlsx' || !state.alias) return;
    if (!this.workbookSources.has(state.alias) && this.workbookSources.size >= 256) {
      this.workbookSources.delete(this.workbookSources.keys().next().value!);
    }
    this.workbookSources.set(state.alias, { mount: state.mount, payload, source: { ...state.source } });
  }

  async workbookRootSource(alias: string, signal?: AbortSignal): Promise<ResourceSource | undefined> {
    const known = this.workbookSources.get(alias);
    if (!known) return;
    aborted(signal);
    if (await this.aliasMount(alias) !== known.mount) return;
    const bytes = await readArtifact(await this.directory(known.mount), 'registry.json', this.maxBytes);
    let record: { version?: number; mount?: string; payload?: string } | null;
    try { record = JSON.parse(bytes.toString('utf8')); } catch { return; }
    aborted(signal);
    return record?.version === 6 && record.mount === known.mount && record.payload === known.payload ? { ...known.source } : undefined;
  }
  constructor(
    workspace: string,
    maxBytes = 256 * 1024 * 1024,
    waitMs = 120000,
    private readonly decoded = new DecodedStates(),
    private readonly maxInputBytes = maxBytes,
    resourceStoreMaxBytes = 2 * 1024 * 1024 * 1024,
  ) {
    this.workspace = resolve(workspace);
    this.root = join(this.workspace, ...NAMESPACE_PARTS);
    this.maxBytes = maxBytes;
    this.waitMs = waitMs;
    this.resourceStoreMaxBytes = resourceStoreMaxBytes;
    this.ready = this.prepare();
    this.ready.catch(() => {});
  }
  private touchMount(mount: string) {
    this.lastTouched.set(mount, Date.now());
  }
  private schedulePrune(protectedMount: string, writtenBytes: number) {
    if (this.resourceStoreMaxBytes <= 0) return;
    this.writtenSincePrune += Math.max(0, writtenBytes);
    const threshold = Math.min(64 * 1024 * 1024, Math.max(256 * 1024, Math.floor(this.resourceStoreMaxBytes / 4)));
    if (this.writtenSincePrune < threshold || this.activePrune) return;
    this.writtenSincePrune = 0;
    const task = this.pruneMounts(protectedMount).catch(() => ({ removed: 0, reclaimedBytes: 0 }));
    this.activePrune = task;
    task.finally(() => { if (this.activePrune === task) this.activePrune = undefined; });
  }
  async flushPrune(): Promise<void> {
    await this.activePrune?.catch(() => {});
  }
  async pruneMounts(protectedMount?: string): Promise<{ removed: number; reclaimedBytes: number }> {
    if (this.resourceStoreMaxBytes <= 0) return { removed: 0, reclaimedBytes: 0 };
    await this.ready;
    const entries = await readdir(this.root, { withFileTypes: true }).catch(() => []);
    const mountDirs: { mount: string; dir: string; bytes: number; touchedMs: number; locked: boolean }[] = [];
    const dirBytes = async (dir: string): Promise<number> => {
      let sum = 0;
      const children = await readdir(dir, { withFileTypes: true }).catch(() => []);
      for (const child of children) {
        const full = join(dir, child.name);
        if (child.isDirectory()) sum += await dirBytes(full);
        else {
          const st = await lstat(full).catch(() => undefined);
          if (st?.isFile()) sum += st.size;
        }
      }
      return sum;
    };
    let totalBytes = 0;
    for (const entry of entries) {
      if (!entry.isDirectory() || !/^r_[0-9a-f]{24}$/.test(entry.name)) continue;
      const dir = join(this.root, entry.name);
      const lockStat = await lstat(join(dir, '.lock.json')).catch(() => undefined);
      const regStat = await lstat(join(dir, 'registry.json')).catch(() => undefined);
      const dirStat = await lstat(dir).catch(() => undefined);
      const bytes = await dirBytes(dir);
      totalBytes += bytes;
      const touchedMs = Math.max(
        this.lastTouched.get(entry.name) ?? 0,
        regStat?.mtimeMs ?? 0,
        dirStat?.mtimeMs ?? 0,
      );
      mountDirs.push({ mount: entry.name, dir, bytes, touchedMs, locked: Boolean(lockStat) });
    }
    if (totalBytes <= this.resourceStoreMaxBytes || mountDirs.length <= 1) {
      return { removed: 0, reclaimedBytes: 0 };
    }
    mountDirs.sort((a, b) => a.touchedMs - b.touchedMs);
    let removed = 0;
    let reclaimedBytes = 0;
    let remaining = mountDirs.length;
    for (const item of mountDirs) {
      if (totalBytes <= this.resourceStoreMaxBytes || remaining <= 1) break;
      if (item.locked || item.mount === protectedMount) continue;
      // Double-check no lock appeared before removing
      const lockNow = await lstat(join(item.dir, '.lock.json')).catch(() => undefined);
      if (lockNow) continue;
      await rm(item.dir, { recursive: true, force: true }).catch(() => {});
      this.lastTouched.delete(item.mount);
      totalBytes -= item.bytes;
      reclaimedBytes += item.bytes;
      removed++;
      remaining--;
    }
    return { removed, reclaimedBytes };
  }
  async prepare() {
    await mkdir(this.workspace, { recursive: true, mode: 0o700 });
    let current = this.workspace;
    for (const part of NAMESPACE_PARTS) {
      current = join(current, part);
      await mkdir(current, { recursive: false, mode: 0o700 }).catch(e => { if (errorCode(e) !== 'EEXIST') throw e; });
      const info = await lstat(current);
      if (info.isSymbolicLink() || !info.isDirectory()) throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Resource storage must contain real directories.');
    }
    const canonical = (value: string) => process.platform === 'win32' ? value.toLowerCase() : value;
    if (canonical(await realpath(this.root)) !== canonical(join(await realpath(this.workspace), ...NAMESPACE_PARTS))) throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Resource storage escaped its workspace.');
  }
  addressName(mount: string): string {
    return this.aliases.get(mount) ?? mount;
  }
  uri(mount: string, route: string) {
    return resourceUri(this.addressName(mount), route);
  }
  async directory(mount: string) {
    await this.ready;
    if (!/^r_[0-9a-f]{24}$/.test(mount)) throw new DocumentError('DOCUMENT_INVALID_URI', 'Invalid resource mount.');
    const directory = join(this.root, mount);
    const info = await lstat(directory).catch(e => { if (errorCode(e) === 'ENOENT') throw new DocumentError('DOCUMENT_RESOURCE_EXPIRED', 'Resource registration is unavailable; read the source again.'); throw e; });
    if (!info.isDirectory() || info.isSymbolicLink()) throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Invalid resource storage.');
    return directory;
  }
  private async aliasMount(alias: string): Promise<string> {
    return (await this.resolveVersion(alias)).mount;
  }
  async version(alias: string, signal?: AbortSignal): Promise<number> {
    return (await this.resolveVersion(alias, undefined, signal)).version;
  }
  async resolveVersion(alias: string, requestedVersion?: number, signal?: AbortSignal): Promise<AliasVersion> {
    if (requestedVersion !== undefined && !isAliasVersion(requestedVersion)) {
      throw new DocumentError('DOCUMENT_INVALID_URI', 'Invalid document version.');
    }
    const record = await this.requireAlias(alias, signal);
    const version = requestedVersion ?? record.version ?? 1;
    if (version > (record.highestVersion ?? record.version ?? 1)) {
      throw new DocumentError('DOCUMENT_RESOURCE_NOT_FOUND', 'The requested document version is unavailable in this workspace.', { reason: 'alias-version-not-registered' });
    }
    return { mount: (await this.committedVersion(record, version, signal)).mount, version };
  }
  async listVersions(alias: string, offset: number, limit: number, signal?: AbortSignal): Promise<{
    total: number; currentVersion: number; versions: ListedAliasVersion[];
  }> {
    if (!isAliasVersion(offset) || !isAliasVersion(limit)) {
      throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Invalid version history window.');
    }
    const record = await this.requireAlias(alias, signal);
    const currentVersion = record.version ?? 1;
    const total = record.highestVersion ?? currentVersion;
    const count = Math.min(limit, Math.max(0, total - offset + 1));
    const versions: ListedAliasVersion[] = [];
    await boundedTasks(FILE_TASKS, async start => {
      for (let index = 0; index < count; index++) {
        await start(async () => {
          const version = offset + index;
          const entry = await this.committedVersion(record, version, signal);
          versions[index] = {
            mount: entry.mount,
            version,
            current: version === currentVersion,
            ...(entry.sourceHash ? { sourceHash: entry.sourceHash } : {}),
            ...(entry.observedAt ? { observedAt: entry.observedAt } : {}),
            ...(entry.bytes !== undefined ? { bytes: entry.bytes } : {}),
            ...(entry.trigger ? { trigger: entry.trigger } : {}),
            ...(entry.unitCount !== undefined ? { unitCount: entry.unitCount } : {}),
            ...(entry.unitKind ? { unitKind: entry.unitKind } : {}),
          };
        });
      }
    });
    return { total, currentVersion, versions };
  }
  private async requireAlias(alias: string, signal?: AbortSignal): Promise<AliasRecord> {
    await this.ready;
    aborted(signal);
    const record = await this.aliasRecord(alias);
    aborted(signal);
    if (!record) {
      throw new DocumentError('DOCUMENT_RESOURCE_NOT_FOUND', 'No document is registered under this docio alias in this workspace; read the original file path first.', { reason: 'alias-not-registered' });
    }
    if (record.alias !== alias) throw new DocumentError('DOCUMENT_RESOURCE_ACCESS_DENIED', 'Document alias identity mismatch.');
    return record;
  }
  private async committedVersion(record: AliasRecord, version: number, signal?: AbortSignal): Promise<AliasRecord> {
    aborted(signal);
    if (version === (record.version ?? 1)) return record;
    const historical = await this.aliasRecord(record.alias, version);
    aborted(signal);
    if (historical?.alias !== record.alias || historical.identity !== record.identity || historical.version !== version) {
      throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Invalid document version record.');
    }
    return historical;
  }
  async resolveEmbeddedRoot(alias: string, rootHash: string, signal?: AbortSignal): Promise<AliasVersion | undefined> {
    await this.ready;
    aborted(signal);
    if (!SOURCE_HASH.test(rootHash)) return;
    const head = await this.aliasRecord(alias);
    aborted(signal);
    if (head?.alias !== alias) return;
    const version = await this.indexedAliasVersion(head, rootHash);
    aborted(signal);
    return version;
  }
  async load(mount: string, signal?: AbortSignal): Promise<ResourceState> {
    const registration = await this.registration(mount, signal);
    return this.loadRegistered(registration.directory, registration.record, signal);
  }
  private async registration(mount: string, signal?: AbortSignal) {
    aborted(signal);
    if (!/^r_[0-9a-f]{24}$/.test(mount)) mount = (await this.resolveVersion(mount, undefined, signal)).mount;
    const directory = await this.directory(mount);
    const bytes = await readArtifact(directory, 'registry.json', this.maxBytes);
    let record: ResourceRegistration;
    try { record = JSON.parse(bytes.toString('utf8')); } catch { throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Resource registration is corrupt.'); }
    if (!record || record.version !== 6 || record.mount !== mount || typeof record.payload !== 'string') throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Invalid resource registration.');
    return { directory, record };
  }
  private async loadRegistered(directory: string, { mount, payload }: ResourceRegistration, signal?: AbortSignal): Promise<ResourceState> {
    aborted(signal);
    let state = this.decoded.take(directory, payload) as ResourceState | undefined;
    if (!state) {
      state = await this.decode(directory, mount, payload, signal);
      this.decoded.keep(directory, payload, state);
    }
    if (state.alias) this.aliases.set(mount, state.alias);
    this.touchMount(mount);
    this.rememberWorkbookSource(state, payload);
    return state;
  }
  private async decode(directory: string, mount: string, payload: string, signal?: AbortSignal): Promise<ResourceState> {
    const state = await new ResourcePayloads(directory, this.maxBytes, signal).load(payload) as ResourceState;
    if (!state || state.mount !== mount || state.version !== 6 || !state.resources || !state.source || !Array.isArray(state.journal?.lines) || typeof state.key !== 'string') throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Invalid resource registration.');
    if (!(state.format === 'pdf' && state.journal.pdfSlice) && state.journal.digest && state.journal.digest !== journalDigest(state.journal.lines)) throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Published reading prefix does not match its recorded digest.');
    return state;
  }
  async loadImage(mount: string, route: string, signal?: AbortSignal): Promise<ResourceState> {
    return ebookImageRoute(route) ? this.loadEbookBinding(mount, route, false, signal) : this.load(mount, signal);
  }
  async loadText(mount: string, route: string, signal?: AbortSignal): Promise<ResourceState> {
    return this.loadEbookBinding(mount, route, true, signal);
  }
  private async loadEbookBinding(mount: string, route: string, text: boolean, signal?: AbortSignal): Promise<ResourceState> {
    const { directory, record: registration } = await this.registration(mount, signal);
    if (!/^[a-f0-9]{64}\.payload$/.test(registration.payload)) throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Invalid resource registration.');
    if (registration.ebookImages === undefined) return this.loadRegistered(directory, registration, signal);
    if (typeof registration.ebookImages !== 'string') throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Invalid electronic book image index pointer.');
    const state = text ? await readEbookTextBinding(directory, registration.ebookImages, registration.payload, registration.mount, route, this.maxBytes, signal)
      : await readEbookImageBinding(directory, registration.ebookImages, registration.payload, registration.mount, route, this.maxBytes, signal);
    if (!state) return this.loadRegistered(directory, registration, signal);
    if (state.alias) this.aliases.set(registration.mount, state.alias);
    return state;
  }
  async loadEbookImage(state: ResourceState, recipe: ImageResource, fingerprint: string, maxImageBytes = this.maxBytes, signal?: AbortSignal) {
    return loadEbookImageResult(await this.directory(state.mount), recipe, state.source.sourceHash, fingerprint, Math.min(this.maxBytes, maxImageBytes), signal);
  }
  async publishEbookImage(state: ResourceState, recipe: ImageResource, fingerprint: string, image: Buffer, validateSource: () => Promise<void>, maxImageBytes = this.maxBytes, signal?: AbortSignal) {
    return publishEbookImageResult(await this.directory(state.mount), recipe, state.source.sourceHash, fingerprint, image, Math.min(this.maxBytes, maxImageBytes), validateSource, signal);
  }
  async findOrCreate(key: string, source: ResourceSource, format: string, recipe: ReadingRecipe, snapshot: Buffer | { file: string } | (() => Promise<Buffer>), textRoute?: string): Promise<ResourceState> {
    await this.ready;
    const index = join(this.root, `key-${key}.json`);
    try {
      const info = await lstat(index);
      if (!info.isFile() || info.isSymbolicLink() || info.size > 256) throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Invalid resource index.');
      const mount = (JSON.parse(await readFile(index, 'utf8')) as { mount: string }).mount;
      const state = textRoute === undefined ? await this.load(mount) : await this.loadText(mount, textRoute);
      if (state.key !== key) throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Resource index identity mismatch.');
      return state;
    } catch (e) {
      if (e instanceof DocumentError && e.code === 'DOCUMENT_RESOURCE_EXPIRED') {
        await rm(index, { force: true }).catch(() => {});
      } else if (errorCode(e) !== 'ENOENT') {
        throw e;
      }
    }
    const mount = `r_${randomBytes(12).toString('hex')}`;
    const directory = join(this.root, mount);
    await mkdir(directory, { mode: 0o700 });
    const state: ResourceState = { version: 6, mount, key, source, format, recipe, resources: {}, pages: {}, journal: { lines: [], blocks: [], references: [], alerts: [], processedUnits: 0, totalUnits: null, sealed: false }, failures: {} };
    try {
      const target = join(directory, 'source.bin');
      let writtenBytes = 0;
      if (typeof snapshot === 'object' && 'file' in snapshot) {
        await copyFile(snapshot.file, target, constants.COPYFILE_EXCL | constants.COPYFILE_FICLONE);
        writtenBytes = (await lstat(target).catch(() => undefined))?.size ?? 0;
      } else {
        const data = typeof snapshot === 'function' ? await snapshot() : snapshot;
        writtenBytes = data.byteLength;
        await writeFile(target, data, { flag: 'wx', mode: 0o600 });
      }
      await writeRegistryState(directory, state, this.maxBytes);
      const indexStaging = join(directory, 'index.json');
      await writeFile(indexStaging, JSON.stringify({ mount }), { flag: 'wx', mode: 0o600 });
      try { await link(indexStaging, index); }
      catch (e) {
        if (errorCode(e) !== 'EEXIST') throw e;
        await rm(directory, { recursive: true, force: true });
        return this.load((JSON.parse(await readFile(index, 'utf8')) as { mount: string }).mount);
      }
      this.touchMount(mount);
      this.schedulePrune(mount, writtenBytes);
      return state;
    } catch (error) {
      await rm(directory, { recursive: true, force: true });
      throw error;
    }
  }
  private aliasIdentity(state: ResourceState): string {
    const { sourceIdentity, world, scope, embedding } = state.source;
    return hash(jsonBytes(state.format === 'pdf' && !embedding ? [sourceIdentity, world, scope] : [sourceIdentity, world]));
  }

  private async sameAliasSource(existing: AliasRecord, identity: string, alias: string, signal?: AbortSignal) {
    if (existing.alias !== alias) return false;
    if (existing.identity === identity) return true;
    const prior = await this.loadAliasState(existing, signal);
    return prior?.alias === alias && existing.identity === prior.key && this.aliasIdentity(prior) === identity;
  }

  private async loadAliasState(record: AliasRecord, signal?: AbortSignal) {
    return this.load(record.mount, signal).catch(error => {
      if (errorCode(error) === 'DOCUMENT_RESOURCE_EXPIRED' || errorCode(error) === 'ENOENT') return undefined;
      throw error;
    });
  }

  private embeddedBaseName(state: ResourceState): string {
    const { semanticName, filename, addressSha256 } = state.source.embedding!;
    const digest = addressSha256 ?? state.source.sourceHash;
    const shortFingerprint = `${digest.slice(0, 6)}.${state.format}`;
    for (const candidate of [semanticName, filename, shortFingerprint]) {
      if (!candidate) continue;
      try {
        const mount = embeddedResourceMount(state.source.embedding!.parentAlias, candidate);
        parseResourceUri(resourceUri(mount, 'reading.txt'));
        return candidate;
      } catch (error) {
        if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_INVALID_URI') throw error;
      }
    }
    return shortFingerprint;
  }
  private embeddedClaimFilename(alias: string): string {
    return `claim-${hash(alias.normalize('NFC').toLowerCase())}.json`;
  }
  private async loadEmbeddedClaim(alias: string): Promise<{ identity: string; alias: string } | undefined> {
    let bytes: Buffer;
    try {
      bytes = await readFile(join(this.root, this.embeddedClaimFilename(alias)));
    } catch (error) {
      if (errorCode(error) === 'ENOENT') return undefined;
      throw error;
    }
    try {
      const record = JSON.parse(bytes.toString()) as { identity?: unknown; alias?: unknown } | null;
      if (typeof record?.identity === 'string' && typeof record.alias === 'string') {
        return { identity: record.identity, alias: record.alias };
      }
    } catch {
      return undefined;
    }
    return undefined;
  }
  private async writeEmbeddedClaim(alias: string, identity: string, signal?: AbortSignal): Promise<void> {
    const target = join(this.root, this.embeddedClaimFilename(alias));
    const staging = join(this.root, `.claim-${randomBytes(12).toString('hex')}.json`);
    await writeFile(staging, jsonBytes({ identity, alias }), { flag: 'wx', mode: 0o600 });
    try {
      aborted(signal);
      await replaceFile(staging, target, signal);
    } finally {
      await rm(staging, { force: true });
    }
  }
  private identityAliasFilename(identity: string): string {
    return `id-${hash(identity)}.json`;
  }
  private async loadIdentityAlias(identity: string): Promise<string | undefined> {
    let bytes: Buffer;
    try {
      bytes = await readFile(join(this.root, this.identityAliasFilename(identity)));
    } catch (error) {
      if (errorCode(error) === 'ENOENT') return undefined;
      throw error;
    }
    try {
      const record = JSON.parse(bytes.toString()) as { identity?: unknown; alias?: unknown } | null;
      if (record?.identity === identity && typeof record.alias === 'string' && record.alias.length > 0) {
        return record.alias;
      }
    } catch {
      return undefined;
    }
    return undefined;
  }
  private async writeIdentityAlias(identity: string, alias: string, signal?: AbortSignal): Promise<void> {
    const target = join(this.root, this.identityAliasFilename(identity));
    const staging = join(this.root, `.id-${randomBytes(12).toString('hex')}.json`);
    await writeFile(staging, jsonBytes({ identity, alias }), { flag: 'wx', mode: 0o600 });
    try {
      aborted(signal);
      await replaceFile(staging, target, signal);
    } finally {
      await rm(staging, { force: true });
    }
  }
  private aliasFilename(alias: string, versionOrIndex?: number | string) {
    const key = hash(alias);
    if (typeof versionOrIndex === 'string') {
      const index = versionOrIndex.startsWith('r_') ? 'mount' : 'root';
      return `version-${index}-${key}-${versionOrIndex}.json`;
    }
    return versionOrIndex === undefined ? `alias-${key}.json` : `version-${key}-${versionOrIndex}.json`;
  }
  async updateVersionSummary(
    alias: string,
    version: number,
    summary: { unitCount?: number; unitKind?: 'page' | 'slide' | 'sheet' | 'section'; sheetNames?: string[] },
    signal?: AbortSignal,
  ): Promise<void> {
    await this.ready;
    aborted(signal);
    await this.aliasLocked(async () => {
      const head = await this.aliasRecord(alias);
      if (!head || head.alias !== alias) return;
      const target = await this.aliasRecord(alias, version);
      const apply = (rec: AliasRecord) => {
        if (summary.unitCount !== undefined) rec.unitCount = summary.unitCount;
        if (summary.unitKind !== undefined) rec.unitKind = summary.unitKind;
        if (summary.sheetNames !== undefined) rec.sheetNames = summary.sheetNames;
      };
      if (target && target.alias === alias && target.identity === head.identity) {
        apply(target);
        await this.writeAliasRecord(this.aliasFilename(alias, version), target, true, signal);
      }
      if ((head.version ?? 1) === version) {
        apply(head);
        await this.writeAliasRecord(this.aliasFilename(alias), head, true, signal);
      }
    }, signal).catch(() => {});
  }
  async sheetReorderNotice(
    alias: string,
    currentVersion: number,
    sheetIndex: number,
    currentSheetName: string,
    signal?: AbortSignal,
  ): Promise<string | undefined> {
    if (currentVersion <= 1 || sheetIndex < 1) return undefined;
    await this.ready;
    aborted(signal);
    const head = await this.aliasRecord(alias);
    if (!head || head.alias !== alias) return undefined;
    for (let v = currentVersion - 1; v >= 1; v--) {
      const prior = await this.aliasRecord(alias, v);
      if (!prior) continue;
      let names = prior.sheetNames;
      if (!names) {
        const priorState = await this.loadAliasState(prior, signal);
        names = priorState?.workbook?.sheetNames;
      }
      if (!names) continue;
      const previousName = names[sheetIndex - 1];
      if (previousName !== undefined && previousName !== currentSheetName) {
        return `Sheet ${sheetIndex} is now ${JSON.stringify(currentSheetName)} (was ${JSON.stringify(previousName)} in version ${v}). Read index.txt or pass range=${JSON.stringify(sheetReference(previousName))} on ${resourceUri(alias, '')}.`;
      }
      return undefined;
    }
    return undefined;
  }
  private async aliasRecord(alias: string, versionOrIndex?: number | string): Promise<AliasRecord | undefined> {
    let bytes: Buffer;
    try {
      bytes = await readArtifact(this.root, this.aliasFilename(alias, versionOrIndex), 65536);
    } catch (error) {
      if (errorCode(error) === 'ENOENT') return undefined;
      throw error;
    }
    const record = JSON.parse(bytes.toString()) as Partial<AliasRecord> | null;
    if (typeof record?.alias !== 'string' || typeof record.identity !== 'string' || typeof record.mount !== 'string'
      || !/^r_[0-9a-f]{24}$/.test(record.mount) || (record.version !== undefined && !isAliasVersion(record.version))
      || (record.highestVersion !== undefined && (!isAliasVersion(record.highestVersion) || record.highestVersion < (record.version ?? 1)))
      || (record.sourceEverChanged !== undefined && typeof record.sourceEverChanged !== 'boolean')
      || (record.historyHelpShown !== undefined && typeof record.historyHelpShown !== 'boolean')) {
      throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Invalid document alias record.');
    }
    return record as AliasRecord;
  }
  private async writeAliasRecord(filename: string, record: AliasRecord, replace: boolean, signal?: AbortSignal, validate?: () => Promise<void>) {
    const target = join(this.root, filename);
    const staging = join(this.root, `.alias-${randomBytes(12).toString('hex')}.json`);
    await writeFile(staging, jsonBytes(record), { flag: 'wx', mode: 0o600 });
    try {
      if (validate) await validate();
      aborted(signal);
      if (replace) await replaceFile(staging, target, signal);
      else await link(staging, target);
    } finally { await rm(staging, { force: true }); }
  }
  private async sourceEverChanged(record: AliasRecord, signal?: AbortSignal): Promise<boolean> {
    if (record.sourceEverChanged !== undefined) return record.sourceEverChanged;
    if (record.readChangePending === true) return true;
    const currentVersion = record.version ?? 1;
    if (currentVersion === 1) return false;
    let baseline = record.sourceHash ?? (await this.loadAliasState(record, signal))?.source.sourceHash;
    for (let version = currentVersion - 1; version > 0; version--) {
      const prior = await this.committedVersion(record, version, signal);
      const sourceHash = prior.sourceHash ?? (await this.loadAliasState(prior, signal))?.source.sourceHash;
      if (sourceHash === undefined) continue;
      if (baseline !== undefined && sourceHash !== baseline) return true;
      baseline ??= sourceHash;
    }
    return false;
  }
  async hasSourceChanged(alias: string, signal?: AbortSignal): Promise<boolean> {
    await this.ready;
    aborted(signal);
    const record = await this.aliasRecord(alias);
    aborted(signal);
    if (record?.alias !== alias) return false;
    if (record.sourceEverChanged !== undefined) return record.sourceEverChanged;
    return this.aliasLocked(async () => {
      const current = await this.requireAlias(alias, signal);
      if (current.sourceEverChanged !== undefined) return current.sourceEverChanged;
      current.sourceEverChanged = await this.sourceEverChanged(current, signal);
      await this.writeAliasRecord(this.aliasFilename(alias), current, true, signal);
      return current.sourceEverChanged;
    }, signal);
  }
  private async pendingReadChange(alias: string, sourceHash: string, signal?: AbortSignal, version?: number) {
    await this.ready;
    aborted(signal);
    const record = await this.aliasRecord(alias);
    aborted(signal);
    if (record?.alias === alias && record.sourceHash === sourceHash && record.readChangePending === true
      && (version === undefined || record.version === version)) return record;
  }
  async hasReadChange(alias: string, sourceHash: string, signal?: AbortSignal, version?: number): Promise<boolean> {
    return (await this.pendingReadChange(alias, sourceHash, signal, version)) !== undefined;
  }
  async readChangeNotice(alias: string, sourceHash: string, signal?: AbortSignal, version?: number): Promise<ReadChangeNotice | undefined> {
    const record = await this.pendingReadChange(alias, sourceHash, signal, version);
    return record && this.readChangeKind(record);
  }
  private readChangeKind(record: AliasRecord): ReadChangeNotice {
    return record.historyHelpShown ? 'change' : 'history-help';
  }
  async consumeReadChange(alias: string, sourceHash: string, signal?: AbortSignal, version?: number,
    verify?: () => Promise<void>, expected?: ReadChangeNotice): Promise<boolean> {
    if (!await this.hasReadChange(alias, sourceHash, signal, version)) return false;
    return this.aliasLocked(async () => {
      const record = await this.pendingReadChange(alias, sourceHash, signal, version);
      if (!record || (expected !== undefined && expected !== this.readChangeKind(record))) return false;
      delete record.readChangePending;
      record.sourceEverChanged = true;
      record.historyHelpShown = true;
      await this.writeAliasRecord(this.aliasFilename(alias), record, true, signal, verify);
      return true;
    }, signal);
  }
  private async committedAlias(state: ResourceState): Promise<AliasRecord | undefined> {
    if (!state.alias) return;
    const record = await this.aliasRecord(state.alias);
    if (record?.alias === state.alias
      && record.identity === this.aliasIdentity(state)
      && record.mount === state.mount) return record;
  }
  async assignAlias(state: ResourceState, validate: () => Promise<void>, signal?: AbortSignal, preferCurrent = false): Promise<ResourceState> {
    return (await this.assignAliasVersion(state, validate, signal, preferCurrent)).state;
  }
  async assignAliasVersion(state: ResourceState, validate: () => Promise<void>, signal?: AbortSignal, preferCurrent = false,
    archived = false, reopen?: (previousVersion: number) => Promise<ResourceState>): Promise<{ state: ResourceState; version: number }> {
    await this.ready;
    const record = await this.committedAlias(state);
    if (record) {
      await validate();
      aborted(signal);
      this.aliases.set(state.mount, record.alias);
      return { state, version: record.version ?? 1 };
    }
    return this.assignAliasLocked(state, validate, signal, preferCurrent, archived && state.source.embedding !== undefined, reopen);
  }
  private async indexedAliasVersion(existing: AliasRecord, key: string): Promise<AliasVersion | undefined> {
    const pointer = await this.aliasRecord(existing.alias, key);
    const version = pointer?.version;
    if (pointer?.alias !== existing.alias || pointer.identity !== existing.identity || version === undefined
      || version > (existing.highestVersion ?? existing.version ?? 1)) return;
    const record = await this.aliasRecord(existing.alias, version);
    if (record?.alias === existing.alias && record.identity === existing.identity && record.mount === pointer.mount && record.version === version) {
      return { mount: record.mount, version };
    }
  }
  private async assignAliasLocked(state: ResourceState, validate: () => Promise<void>, signal: AbortSignal | undefined,
    preferCurrent: boolean, archived: boolean, reopen?: (previousVersion: number) => Promise<ResourceState>) {
    return this.aliasLocked(async () => {
      await validate();
      aborted(signal);
      const path = state.source.sourcePath.replaceAll('\\', '/');
      const clean = (value: string) => value.replace(/[/\\\x00-\x1f\x7f]/g, '_');
      const name = clean(basename(path)) || `document.${state.format}`;
      const title = /^r_[0-9a-f]{24}$/.test(name) ? `${name} (${state.format})` : name;
      const identity = this.aliasIdentity(state);
      const parent = clean(basename(dirname(path)));
      const embedded = state.source.embedding;
      const rootHash = embedded?.root.sourceHash;
      const pinnedEmbeddedAlias = embedded ? await this.loadIdentityAlias(identity) : undefined;
      const embeddedBase = embedded ? this.embeddedBaseName(state) : undefined;
      const candidates = embedded
        ? [
            ...(pinnedEmbeddedAlias ? [pinnedEmbeddedAlias] : []),
            ...(state.alias && state.alias !== pinnedEmbeddedAlias ? [state.alias] : []),
          ]
        : [...new Set([state.alias, title, parent && parent !== '.' ? `${parent} — ${title}` : undefined].filter((value): value is string => Boolean(value)))];
      const nextEmbeddedAlias = (ordinal: number): string | undefined => {
        if (!embedded || !embeddedBase) return undefined;
        const candidateName = withNumericSuffix(embeddedBase, ordinal);
        try {
          const mount = embeddedResourceMount(embedded.parentAlias, candidateName);
          parseResourceUri(resourceUri(mount, 'reading.txt'));
          return mount;
        } catch {
          return undefined;
        }
      };
      for (let index = 0; index < 10000; index++) {
        let alias: string | undefined;
        if (index < candidates.length) {
          alias = candidates[index]!;
        } else if (embedded) {
          alias = nextEmbeddedAlias(index - candidates.length + 1);
          if (!alias || candidates.includes(alias)) continue;
        } else {
          alias = `${title} (${index - candidates.length + 2})`;
        }
        const existing = await this.aliasRecord(alias);
        if (embedded && !existing) {
          const claim = await this.loadEmbeddedClaim(alias);
          if (claim && claim.identity !== identity) continue;
        }
        let previousHash = existing?.sourceHash;
        let recordedVersion: number | undefined;
        if (existing) {
          if (!await this.sameAliasSource(existing, identity, alias, signal)) continue;
          if (embedded && existing.mount !== state.mount) {
            const recorded = await this.indexedAliasVersion(existing, state.mount);
            if (recorded?.mount === state.mount) recordedVersion = recorded.version;
          }
          const priorVersion = existing.mount === state.mount ? existing.version ?? 1
            : archived ? recordedVersion : undefined;
          if (priorVersion !== undefined) {
            const committed = state.alias === alias ? state : await this.load(state.mount, signal);
            await validate();
            aborted(signal);
            this.aliases.set(state.mount, alias);
            return { state: committed, version: priorVersion };
          }
          const publishedMount = reopen !== undefined && state.alias === alias;
          const preferPublishedRecipe = !archived && (preferCurrent || publishedMount);
          const prior = previousHash === undefined || preferPublishedRecipe
            ? await this.loadAliasState(existing, signal) : undefined;
          previousHash ??= prior?.source.sourceHash;
          const comparableRecipe = (recipe: ReadingRecipe) => preferCurrent ? { ...recipe, backend: null } : recipe;
          if (preferPublishedRecipe && prior && prior.alias === alias && prior.format === state.format
            && prior.source.sourceHash === state.source.sourceHash
            && hash(jsonBytes(comparableRecipe(prior.recipe))) === hash(jsonBytes(comparableRecipe(state.recipe)))) {
            await validate();
            aborted(signal);
            return { state: prior, version: existing.version ?? 1 };
          }
          if (!archived && publishedMount && previousHash === state.source.sourceHash) {
            // The earlier mount can contain links to its own numbered version.
            state = await reopen(existing.highestVersion ?? existing.version ?? 1);
          }
        }
        const version = existing ? (existing.highestVersion ?? existing.version ?? 1) + 1 : 1;
        if (!isAliasVersion(version)) throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Document version limit reached.');
        const sourceHash = state.source.sourceHash;
        const bytesChanged = !archived && previousHash !== undefined && previousHash !== sourceHash;
        const readChangePending = existing?.readChangePending === true || bytesChanged;
        const trigger: AliasRecord['trigger'] = !existing ? 'initial' : bytesChanged ? 'bytes-changed' : 'recipe-changed';
        const observedAt = new Date().toISOString();
        let sourceBytes = state.source.embedding?.bytes;
        if (sourceBytes === undefined) {
          sourceBytes = (await lstat(join(await this.directory(state.mount), 'source.bin')).catch(() => undefined))?.size;
        }
        const unitCount = state.workbook?.sheetNames.length ?? (typeof state.sourcePageCount === 'number' && state.sourcePageCount > 0 ? state.sourcePageCount : undefined);
        const unitKind: AliasRecord['unitKind'] = state.workbook ? 'sheet'
          : state.format === 'pdf' ? 'page'
          : state.format === 'pptx' || state.format === 'ppt' ? 'slide'
          : isEbook(state.format) ? 'section'
          : undefined;
        const flags = {
          sourceEverChanged: bytesChanged || (existing !== undefined && await this.sourceEverChanged(existing, signal)),
          historyHelpShown: existing?.historyHelpShown === true,
        };
        const versionRecord: AliasRecord = {
          alias,
          identity,
          mount: state.mount,
          version,
          sourceHash,
          observedAt,
          ...(sourceBytes !== undefined ? { bytes: sourceBytes } : {}),
          trigger,
          ...(unitCount !== undefined && unitKind ? { unitCount, unitKind } : {}),
          ...(state.workbook?.sheetNames ? { sheetNames: state.workbook.sheetNames } : {}),
        };
        const head: AliasRecord = archived && existing ? { ...existing, identity, highestVersion: version, ...flags }
          : { ...versionRecord, ...flags, ...(readChangePending && { readChangePending }) };
        const updated = await this.locked(state.mount, current => {
          current.alias = alias;
          return current;
        }, signal);
        if (existing && existing.version === undefined) {
          const previous = { alias, identity, mount: existing.mount, version: 1, sourceHash: previousHash };
          await this.writeAliasRecord(this.aliasFilename(alias, 1), previous, true, signal);
          if (embedded) await this.writeAliasRecord(this.aliasFilename(alias, existing.mount), previous, true, signal);
          head.version ??= 1;
        }
        await this.writeAliasRecord(this.aliasFilename(alias, version), versionRecord, true, signal);
        if (embedded && recordedVersion === undefined) {
          await this.writeAliasRecord(this.aliasFilename(alias, state.mount), versionRecord, true, signal);
        }
        if (rootHash && SOURCE_HASH.test(rootHash) && (!existing || !await this.indexedAliasVersion(existing, rootHash))) {
          await this.writeAliasRecord(this.aliasFilename(alias, rootHash), versionRecord, true, signal);
        }
        await this.writeAliasRecord(this.aliasFilename(alias), head, existing !== undefined, signal, validate);
        if (embedded) {
          if (pinnedEmbeddedAlias !== alias) {
            await this.writeIdentityAlias(identity, alias, signal);
          }
          await this.writeEmbeddedClaim(alias, identity, signal);
        }
        this.aliases.set(state.mount, alias);
        return { state: updated, version };
      }
      throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Cannot allocate a unique document alias.');
    }, signal);
  }
  async aliasLocked<T>(work: () => Promise<T>, signal?: AbortSignal): Promise<T> {
    const token = randomBytes(16).toString('hex'), lock = join(this.root, '.aliases.lock.json');
    const candidate = join(this.root, `.alias-lock-${token}.json`);
    await writeFile(candidate, JSON.stringify({pid:process.pid,token}), {flag:'wx',mode:0o600});
    const start = Date.now(); let acquired = false;
    try {
      while (!acquired) {
        aborted(signal);
        try { await link(candidate,lock); acquired=true; }
        catch(error) {
          if(errorCode(error)!=='EEXIST') throw error;
          try {
            const owner = await readLockOwner(lock);
            if (!Number.isSafeInteger(owner.pid)||owner.pid<1) throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE','Invalid alias lock.');
            try {process.kill(owner.pid,0);} catch(dead) {if(errorCode(dead)==='ESRCH'){await this.recoverLock(lock,owner,candidate,signal);continue;}}
          } catch(race) {if(errorCode(race)==='ENOENT')continue;throw race;}
          if(Date.now()-start>this.waitMs) throw new DocumentError('DOCUMENT_BUSY','Document alias registration is busy.',{retryable:true});
          await new Promise(done=>setTimeout(done,25));
        }
      }
      return await work();
    } finally {
      if(acquired){const owner=await readLockOwner(lock);if(owner.token===token)await rm(lock,{force:true});}
      await rm(candidate,{force:true});
    }
  }
  async locked<T>(mount: string, work: (state: ResourceState) => T | Promise<T>, signal?: AbortSignal): Promise<T> {
    const directory = await this.directory(mount);
    const lock = join(directory, '.lock.json');
    const token = randomBytes(16).toString('hex');
    const candidate = join(directory, `.lock-${token}.json`);
    await writeFile(candidate, JSON.stringify({ pid: process.pid, token }), { flag: 'wx', mode: 0o600 });
    const start = Date.now();
    try { while (true) {
      aborted(signal);
      try { await link(candidate, lock); break; }
      catch (e) {
        if (errorCode(e) !== 'EEXIST') throw e;
        try {
          const owner = await readLockOwner(lock);
          if (Number.isSafeInteger(owner.pid) && owner.pid > 0) {
            try { process.kill(owner.pid, 0); }
            catch (dead) { if (errorCode(dead) === 'ESRCH') { await this.recoverLock(lock, owner, candidate, signal); continue; } }
          }
        } catch (race) { if (errorCode(race) === 'ENOENT') continue; throw race; }
        if (Date.now() - start > this.waitMs) throw new DocumentError('DOCUMENT_BUSY', 'Another request owns this resource; retry after it finishes.', { retryable: true, retryClass: 'after-capacity' });
        await new Promise(done => setTimeout(done, 25));
      }
    } } catch (error) { await rm(candidate, { force: true }); throw error; }
    try {
      const state = await this.load(mount, signal);
      const result = await work(state);
      aborted(signal);
      if (!(state.format === 'pdf' && state.journal.pdfSlice)) state.journal.digest = journalDigest(state.journal.lines);
      const payload = await writeRegistryState(directory, state, this.maxBytes, signal);
      this.rememberWorkbookSource(state, payload);
      this.decoded.keep(directory, payload, state);
      return result;
    } finally {
      try { const owner = await readLockOwner(lock); if (owner.token === token) await rm(lock, { force: true }); }
      finally { await rm(candidate, { force: true }); }
    }
  }
  async recoverLock(lock: string, observed: LockOwner, candidate: string, signal?: AbortSignal, depth = 0): Promise<void> {
    aborted(signal);
    if (depth > 4) throw new DocumentError('DOCUMENT_BUSY', 'Repeatedly interrupted registry recovery requires storage maintenance.');
    const reaper = `${lock}.reaper`;
    let acquired = false;
    try {
      try { await link(candidate, reaper); acquired = true; }
      catch (error) {
        if (errorCode(error) !== 'EEXIST') throw error;
        const other = await readLockOwner(reaper);
        if (!Number.isSafeInteger(other.pid) || other.pid < 1) throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Invalid registry lock owner.');
        try { process.kill(other.pid, 0); }
        catch (dead) { if (errorCode(dead) === 'ESRCH') await this.recoverLock(reaper, other, candidate, signal, depth + 1); }
        return;
      }
      let current: LockOwner;
      try { current = await readLockOwner(lock); }
      catch (error) { if (errorCode(error) === 'ENOENT') return; throw error; }
      if (current.token !== observed.token || current.pid !== observed.pid) return;
      try { process.kill(current.pid, 0); return; }
      catch (dead) { if (errorCode(dead) !== 'ESRCH') return; }
      const retired = `${lock}.retired-${randomBytes(8).toString('hex')}`;
      await rename(lock, retired);
      await rm(retired, { force: true });
    } finally { if (acquired) await rm(reaper, { force: true }); }
  }
  private readonly frozenPublished = new WeakMap<PublishedResource, PublishedResource>();
  publish(state: ResourceState, route: string, resource: PublishedResource, allowReplace = false) {
    const address = this.uri(state.mount, route);
    const cached = Object.isFrozen(resource) ? this.frozenPublished.get(resource) : undefined;
    const published = cached ?? { ...resource, digest: resourceDigest(resource) };
    if (!cached && Object.isFrozen(resource)) this.frozenPublished.set(resource, published);
    const previous = state.resources[route];
    if (previous && previous.digest !== published.digest && !allowReplace) {
      throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'A published resource cannot be replaced with different content.');
    }
    state.resources[route] = published;
    return address;
  }
  verify(resource: PublishedResource | undefined) {
    if (!resource || !resource.digest) return;
    const { digest, ...body } = resource;
    if (digest !== resourceDigest(body)) throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Published resource content does not match its recorded digest.');
  }
  private expectedDigest(state: ResourceState, name: string): string | undefined {
    return name === 'source.bin' ? state.source.sourceHash : addressedDigest(name);
  }
  async bytes(state: ResourceState, name: string) {
    const stored = await readArtifact(await this.directory(state.mount), name, name === 'source.bin' ? this.maxInputBytes : this.maxBytes);
    const expected = this.expectedDigest(state, name);
    const bytes = expected && isStoredTextArtifact(name) ? await decodeStoredText(stored, this.maxBytes) : stored;
    if (expected && hash(bytes) !== expected) throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Stored source evidence failed its content digest check.');
    return bytes;
  }
  async verifyBytes(state: ResourceState, name: string, observe?: (chunk: Buffer) => void) {
    const expected = this.expectedDigest(state, name);
    if (expected && isStoredTextArtifact(name)) {
      const bytes = await this.bytes(state, name);
      observe?.(bytes);
      return;
    }
    const digest = await hashArtifact(await this.directory(state.mount), name, name === 'source.bin' ? this.maxInputBytes : this.maxBytes, observe);
    if (expected && digest !== expected) throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Stored source evidence failed its content digest check.');
  }
  async storedFile(state: ResourceState, name: string): Promise<{ file: string; sha256: string }> {
    const sha256 = this.expectedDigest(state, name);
    if (!sha256) throw new DocumentError('DOCUMENT_RESOURCE_NOT_FOUND', 'The stored artifact has no content digest.');
    return { file: join(await this.directory(state.mount), name), sha256 };
  }
  async putBytes(state: ResourceState, bytes: Buffer, extension = 'bin') {
    if (bytes.length > this.maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Resource artifact exceeds its budget.');
    const name = addressedName(bytes, extension);
    const encoded = isStoredTextArtifact(name) ? await encodeStoredText(bytes) : bytes;
    await storeAddressed(await this.directory(state.mount), name, encoded);
    this.touchMount(state.mount);
    this.schedulePrune(state.mount, encoded.byteLength);
    return name;
  }
  async putFile(state: ResourceState, directory: string, filename: string, sha256: string, extension: string) {
    if (await hashArtifact(directory, filename, this.maxBytes) !== sha256) {
      throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'A produced artifact does not have its stated content digest.');
    }
    const name = addressedDigestName(sha256, extension);
    const sourceFile = join(directory, filename);
    const size = (await lstat(sourceFile).catch(() => undefined))?.size ?? 0;
    await storeAddressedFile(await this.directory(state.mount), name, sourceFile);
    this.touchMount(state.mount);
    this.schedulePrune(state.mount, size);
    return name;
  }
}
