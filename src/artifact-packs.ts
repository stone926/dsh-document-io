import { createHash } from 'node:crypto';
import { join } from 'node:path';
import { readArtifactRange } from './cache.js';
import { DigestFile } from './digest-file.js';
import { DocumentError } from './errors.js';
import type { ResourceRegistry } from './resource-registry.js';
import type { ResourceState } from './resource-types.js';

export interface PackedRange { file: string; offset: number; bytes: number; sha256: string }
interface PackFile { file: string; bytes: number; sha256: string }

export class ArtifactPackWriter {
  private readonly files: PackFile[] = [];
  private ranges: PackedRange[] = [];
  private writer?: DigestFile;
  private size = 0;

  constructor(private readonly directory: string, private readonly suffix: string, private readonly maxBytes: number) {}

  private name() { return `pack-${this.files.length}.${this.suffix}`; }
  private tooLarge(): never { throw new DocumentError('DOCUMENT_TOO_LARGE', 'Indexed block exceeds the artifact size limit.'); }

  append(bytes: Buffer): PackedRange {
    if (!bytes.length || bytes.length > this.maxBytes) this.tooLarge();
    if (this.size + bytes.length > this.maxBytes) this.seal();
    this.writer ??= new DigestFile(join(this.directory, this.name()), this.maxBytes, () => this.tooLarge());
    this.writer.write(bytes);
    const range = { file: '', offset: this.size, bytes: bytes.length, sha256: createHash('sha256').update(bytes).digest('hex') };
    this.size += bytes.length;
    this.ranges.push(range);
    return range;
  }

  private seal() {
    if (!this.writer) return;
    const pack = { file: this.name(), ...this.writer.finish() };
    this.close();
    this.files.push(pack);
    const name = `${pack.sha256}.${this.suffix}`;
    for (const range of this.ranges) range.file = name;
    this.ranges = [];
    this.size = 0;
  }

  finish() {
    this.seal();
    return this.files;
  }

  close() {
    this.writer?.close();
    this.writer = undefined;
  }
}

export async function readPackedRange(registry: Pick<ResourceRegistry, 'directory' | 'maxBytes'>, state: ResourceState,
  range: PackedRange, suffix: string, signal?: AbortSignal): Promise<Buffer> {
  if (typeof range.file !== 'string' || !/^[a-f0-9]{64}\.[a-z0-9]+$/.test(range.file) || !range.file.endsWith('.' + suffix)) {
    throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Invalid stored block pack.');
  }
  const bytes = await readArtifactRange(await registry.directory(state.mount), range.file, range.offset, range.bytes, registry.maxBytes, signal);
  if (createHash('sha256').update(bytes).digest('hex') !== range.sha256) {
    throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Stored block failed its digest check.');
  }
  return bytes;
}
