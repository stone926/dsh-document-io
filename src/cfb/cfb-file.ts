import { CfbAllocation, CFB_END, CFB_FREE, CFB_MINI_SIZE, type CfbProofLimits } from './cfb-allocation.js';
import { extendCfbAllocation, type CfbAppendLimits, type CfbExtension } from './cfb-append.js';
import { CfbProofError, CfbSource, cfbBudget, type CfbMode } from './cfb-source.js';
import { packageStorage } from './cfb-storage.js';
import { CfbTree, type CfbEntry } from './cfb-tree.js';

export type { CfbEntry } from './cfb-tree.js';
export { hasCfbSignature } from './cfb-source.js';

const MIB = 1024 * 1024;

interface CfbOptions {
  mode?: CfbMode;
  maxEntries?: number;
  maxInputBytes?: number;
  maxStreamBytes?: number;
  maxTotalStreamBytes?: number;
  writable?: boolean;
  allowUnusedTail?: boolean;
  proof?: CfbProofLimits;
}

interface CfbLayout {
  origins: (index: number) => number;
  block: number;
}

export class CfbStream {
  constructor(readonly size: number, private readonly source: CfbSource, private readonly layout: CfbLayout) {}

  private spans(offset: number, length: number, consume: (physical: number, bytes: number, cursor: number) => void): void {
    if (!Number.isSafeInteger(offset) || !Number.isSafeInteger(length) || offset < 0 || length < 0 || offset + length > this.size) {
      throw new RangeError('Requested bytes are outside the CFB stream.');
    }
    const { block, origins } = this.layout;
    let consumed = 0;
    while (consumed < length) {
      const logical = offset + consumed;
      const index = Math.floor(logical / block);
      const within = logical % block;
      const first = origins(index);
      let size = Math.min(length - consumed, block - within);
      for (let next = index + 1; consumed + size < length && origins(next) === first + (next - index) * block; next++) {
        size += Math.min(length - consumed - size, block);
      }
      consume(first + within, size, consumed);
      consumed += size;
    }
  }

  read(offset: number, length: number): Buffer {
    let bytes: Buffer | undefined;
    this.spans(offset, length, (physical, count, position) => {
      bytes ??= Buffer.allocUnsafe(length);
      this.source.readInto(physical, count, bytes, position);
    });
    return bytes ?? Buffer.alloc(0);
  }

  write(offset: number, bytes: Uint8Array): void {
    const data = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    this.spans(offset, data.length, (physical, count, position) => {
      this.source.write(physical, data.subarray(position, position + count));
    });
  }

  writeInto(target: Buffer, offset: number, bytes: Buffer): void {
    this.spans(offset, bytes.length, (physical, count, cursor) => {
      bytes.copy(target, physical, cursor, cursor + count);
    });
  }
}

export class CfbFile {
  readonly entries: readonly CfbEntry[];
  readonly warnings: readonly string[];
  readonly rootClsid: string;
  readonly tailPaddingBytes: number;
  private readonly tree: CfbTree;
  private readonly streams = new Map<number, CfbStream>();
  private readonly regularChains = new Map<number, readonly number[]>();
  private readonly allocation: CfbAllocation;

  constructor(private readonly source: CfbSource, options: CfbOptions) {
    const mode = options.mode ?? 'streams';
    const allocation = this.allocation = new CfbAllocation(source, mode, options.proof, options.allowUnusedTail && !options.writable);
    this.tree = new CfbTree(allocation, options.maxEntries ?? (mode === 'append-proof' ? 20000 : 50000));
    this.entries = Array.from(this.tree.entries.values());
    this.warnings = allocation.warnings;
    this.rootClsid = this.tree.rootClsid;
    if (mode !== 'directory') this.buildStreams(allocation, options);
    this.tailPaddingBytes = (mode === 'padding' || mode === 'streams') && allocation.remainder ? allocation.sectorSize - allocation.remainder : 0;
  }

  private buildStreams(allocation: CfbAllocation, options: CfbOptions): void {
    const { mode, sectorSize, header, cutoff } = allocation;
    const root = this.tree.root;
    if (root.size > this.source.size) allocation.fail('CFB root mini-stream size exceeds the file length.');
    if (root.size % CFB_MINI_SIZE) allocation.recover('CFB root mini-stream does not contain complete mini sectors');
    const miniCapacity = Math.ceil(root.size / CFB_MINI_SIZE);
    const miniCount = header.readUInt32LE(64);
    if (mode === 'padding' && miniCount !== Math.ceil(miniCapacity / (sectorSize / 4))) {
      allocation.fail('CFB MiniFAT exceeds the minimal proof coverage.');
    }
    const miniIds = allocation.chain(header.readUInt32LE(60), { count: miniCount, metadata: true });
    const miniFat = new Uint32Array(Math.min(miniCapacity, miniCount * sectorSize / 4));
    let miniSlot = 0;
    for (const sid of miniIds) {
      const sector = allocation.sector(sid);
      for (let offset = 0; offset < sector.length; offset += 4, miniSlot++) {
        const value = sector.readUInt32LE(offset);
        if (miniSlot < miniFat.length) miniFat[miniSlot] = value;
        else if (value !== CFB_FREE) allocation.recover('CFB MiniFAT contains allocations beyond the mini-stream');
      }
    }
    if (mode === 'padding' && miniCapacity > miniFat.length) allocation.fail('CFB MiniFAT does not cover the mini-stream.');
    const rootIds = allocation.chain(root.start, { count: Math.ceil(root.size / sectorSize), size: root.size });
    const owners = new Uint8Array(miniFat.length);
    let actual = 0;
    for (const entry of this.tree.entries.values()) {
      if (entry.type !== 'stream') continue;
      actual += entry.size;
      if (entry.size > (options.maxStreamBytes ?? 64 * MIB) || actual > (options.maxTotalStreamBytes ?? 100 * MIB)) {
        cfbBudget('CFB streams exceed their byte budget.', mode);
      }
      let layout: CfbLayout;
      if (!entry.size || entry.size >= cutoff) {
        const ids = allocation.chain(entry.start, { count: Math.ceil(entry.size / sectorSize), size: entry.size });
        layout = { origins: index => allocation.position(ids[index]!), block: sectorSize };
        if (mode === 'append-proof' && entry.size) this.regularChains.set(entry.id, ids);
      } else {
        const ids: number[] = [];
        let next = entry.start;
        for (let index = 0; index < Math.ceil(entry.size / CFB_MINI_SIZE); index++) {
          if (next >= miniFat.length || owners[next]) allocation.fail('CFB mini-stream chains overlap, cycle or reference missing data.');
          const bytes = Math.min(CFB_MINI_SIZE, entry.size - index * CFB_MINI_SIZE);
          if (next * CFB_MINI_SIZE + bytes > root.size) allocation.fail('CFB mini-stream references missing live data.');
          owners[next] = 1;
          ids.push(next);
          next = miniFat[next]!;
        }
        if (next !== CFB_END) allocation.fail('CFB mini-stream chain does not end at its declared length.');
        layout = {
          origins: index => {
            const logical = ids[index]! * CFB_MINI_SIZE;
            return allocation.position(rootIds[Math.floor(logical / sectorSize)]!) + logical % sectorSize;
          },
          block: CFB_MINI_SIZE,
        };
      }
      this.streams.set(entry.id, new CfbStream(entry.size, this.source, layout));
    }
    if (miniFat.some((value, sid) => value !== CFB_FREE && !owners[sid])) allocation.recover('CFB MiniFAT contains unreachable allocated mini sectors');
    allocation.verifyCoverage();
  }

  entry(path: string | readonly string[]): CfbEntry | undefined {
    return this.tree.entry(path);
  }

  stream(entryOrPath: CfbEntry | string | readonly string[]): CfbStream | undefined {
    const entry = typeof entryOrPath === 'object' && 'id' in entryOrPath ? entryOrPath : this.entry(entryOrPath);
    return entry && this.tree.entries.get(entry.id) === entry ? this.streams.get(entry.id) : undefined;
  }

  storageBytes(path: string | readonly string[], maximum: number) {
    const root = this.tree.entry(path);
    if (root?.type === 'storage') return packageStorage(this.tree, root, entry => this.stream(entry), maximum);
  }

  appendStream(
    entry: CfbEntry, appendix: Buffer, patch: { entry: CfbEntry; changes: readonly { offset: number; bytes: Buffer }[] },
    limits: CfbAppendLimits,
  ): CfbExtension {
    const chain = this.regularChains.get(entry.id);
    const patchedStream = this.stream(patch.entry);
    if (this.tree.entries.get(entry.id) !== entry || !chain || !patchedStream || !this.regularChains.has(patch.entry.id) || patch.entry === entry) {
      throw new CfbProofError('DOC_BOOKMARK_CFB_UNSUPPORTED', 'WordDocument and Table must be distinct regular CFB streams.');
    }
    const extendedChain = [...chain];
    const size = entry.size + appendix.length;
    const output = extendCfbAllocation(this.allocation, extendedChain, size, limits);
    const block = this.allocation.sectorSize;
    const extendedStream = new CfbStream(size, this.source, { block, origins: index => (extendedChain[index]! + 1) * block });
    extendedStream.writeInto(output.bytes, entry.size, appendix);
    output.bytes.writeBigUInt64LE(BigInt(size), this.tree.position(entry.id) + 120);
    for (const { offset, bytes } of patch.changes) patchedStream.writeInto(output.bytes, offset, bytes);
    return output;
  }

  close(): void {
    this.source.close();
  }
}

export function openCfb(source: string | Uint8Array, options: CfbOptions = {}): CfbFile {
  const input = new CfbSource(source, options.mode ?? 'streams', options.maxInputBytes ?? 100 * MIB, options.writable ?? false);
  try {
    return new CfbFile(input, options);
  } catch (error) {
    input.close();
    throw error;
  }
}
