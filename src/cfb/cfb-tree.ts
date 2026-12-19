import { CFB_FREE, type CfbAllocation } from './cfb-allocation.js';
import { cfbBudget, CfbProofError } from './cfb-source.js';

const ENTRY_SIZE = 128;
const TYPE = { 1: 'storage', 2: 'stream', 5: 'root' } as const;
const utf16 = new TextDecoder('utf-16le', { ignoreBOM: true });
const strictUtf16 = new TextDecoder('utf-16le', { fatal: true, ignoreBOM: true });

export interface CfbEntry {
  readonly id: number;
  readonly name: string;
  readonly type: 'root' | 'storage' | 'stream';
  readonly size: number;
  readonly parentId: number | null;
}

export interface CfbDirectoryRecord extends CfbEntry {
  readonly start: number;
  readonly left: number;
  readonly right: number;
  readonly child: number;
  readonly color: number;
}

export function cfbDirectoryNameKey(name: string): string {
  const units = name.split('').map(character => {
    const upper = character.toUpperCase();
    if (upper.length === 1) return upper;
    const unit = character.charCodeAt(0);
    if (unit >= 0x1f80 && unit <= 0x1fa7 && unit % 16 < 8) return String.fromCharCode(unit + 8);
    if (unit === 0x1fb3 || unit === 0x1fc3 || unit === 0x1ff3) return String.fromCharCode(unit + 9);
    return character;
  });
  return String.fromCharCode(name.length) + units.join('');
}

interface PendingEntry {
  id: number;
  parent: number;
  depth: number;
  prefix: string;
  lower?: string;
  upper?: string;
  parentRed?: boolean;
}

export class CfbTree {
  readonly root: CfbDirectoryRecord;
  readonly rootClsid: string;
  readonly entries = new Map<number, CfbDirectoryRecord>();
  private readonly names = new Map<number, Map<string, CfbDirectoryRecord>>();
  private readonly sectors: readonly number[];

  constructor(private readonly allocation: CfbAllocation, limit: number) {
    const { header, major, mode, sectorSize } = allocation;
    const slotsPerSector = sectorSize / ENTRY_SIZE;
    const slotLimit = mode === 'padding' ? 10000 : mode === 'append-proof' ? limit : Math.max(50000, limit + 1) * 2;
    const sectors = allocation.chain(header.readUInt32LE(48), {
      metadata: true,
      slotBudget: Math.ceil(slotLimit / slotsPerSector),
    });
    this.sectors = sectors;
    if (!sectors.length) allocation.fail('CFB directory chain is empty.');
    if (mode !== 'directory' && major === 4 && sectors.length !== header.readUInt32LE(40)) {
      allocation.recover('incorrect version 4 CFB directory sector count');
    }
    const finalSlots = Math.floor(allocation.sector(sectors.at(-1)!, false).length / ENTRY_SIZE);
    const total = (sectors.length - 1) * slotsPerSector + finalSlots;
    if (total < 1) allocation.fail('CFB directory chain is empty.');
    if (mode === 'padding' && total > slotLimit) allocation.fail('CFB directory exceeds its proof budget.');
    if (mode === 'append-proof' && total > slotLimit) cfbBudget('CFB directory exceeds its entry budget.', mode);
    const raw = (id: number) => {
      const index = id % slotsPerSector;
      const sector = allocation.sector(sectors[Math.floor(id / slotsPerSector)]!, false);
      return sector.subarray(index * ENTRY_SIZE, (index + 1) * ENTRY_SIZE);
    };
    const load = (id: number, parentId: number | null): CfbDirectoryRecord | undefined => {
      const record = raw(id);
      const kind = record.readUInt8(66);
      const type = TYPE[kind as keyof typeof TYPE];
      if (type === undefined) return;
      const length = record.readUInt16LE(64);
      const start = record.readUInt32LE(116);
      const lowSize = record.readUInt32LE(120);
      const highSize = record.readUInt32LE(124);
      const child = record.readUInt32LE(76);
      const color = record.readUInt8(67);
      if (mode === 'append-proof') {
        if (color > 1 || length < 4 || length > 64 || length % 2 || record.readUInt16LE(length - 2) !== 0) {
          throw new CfbProofError('DOC_BOOKMARK_CFB_INVALID', 'Directory name bounds or object color are invalid.', { directoryId: id });
        }
        if (type === 'stream' && child !== CFB_FREE) allocation.fail('A stream directory entry has children.');
      } else if (mode !== 'directory') {
        if (color > 1 || length < 2 || length > 64 || length % 2 || record.readUInt16LE(length - 2) !== 0) {
          allocation.recover('incorrect CFB directory entry metadata');
        }
        if (major === 3 && (highSize !== 0 || lowSize > 0x80000000)) allocation.recover('incorrect CFB version 3 stream size');
        if (type === 'storage' && (start !== 0 || lowSize !== 0 || highSize !== 0) || type === 'stream' && child !== CFB_FREE) {
          allocation.recover('incorrect CFB storage or stream directory fields');
        }
      }
      const nameEnd = Math.max(0, Math.min(length, 64) - 2);
      const size = major === 4 ? lowSize + highSize * 0x100000000 : lowSize;
      const nameBytes = record.subarray(0, nameEnd);
      let name: string;
      try { name = (mode === 'append-proof' ? strictUtf16 : utf16).decode(nameBytes); }
      catch {
        throw new CfbProofError('DOC_BOOKMARK_CFB_INVALID', 'Directory name has malformed UTF-16.', { directoryId: id });
      }
      if (mode === 'append-proof' && /[\u0000/\\:!]/.test(name)) {
        throw new CfbProofError('DOC_BOOKMARK_CFB_UNSUPPORTED', 'Directory name cannot be addressed unambiguously.', { directoryId: id });
      }
      return { id, name, type, parentId, size, start, child, color,
        left: record.readUInt32LE(68), right: record.readUInt32LE(72) };
    };
    const root = load(0, null);
    if (!root || root.type !== 'root') allocation.fail('CFB root directory entry is invalid.');
    if (mode !== 'directory' && (root.left !== CFB_FREE || root.right !== CFB_FREE)) {
      allocation.recover('incorrect CFB root sibling references');
    }
    this.root = root;
    const clsid = raw(0).subarray(80, 96);
    this.rootClsid = clsid.some(Boolean) ? [
      Buffer.from(clsid.subarray(0, 4)).reverse(), Buffer.from(clsid.subarray(4, 6)).reverse(),
      Buffer.from(clsid.subarray(6, 8)).reverse(), clsid.subarray(8, 10), clsid.subarray(10),
    ].map(segment => segment.toString('hex')).join('-').toUpperCase() : '';
    this.entries.set(0, root);
    const pending: PendingEntry[] = [{ id: root.child, parent: 0, depth: 0, prefix: '' }];
    let pathCharacters = 0;
    while (pending.length) {
      const { id, parent, depth, prefix, lower, upper, parentRed } = pending.pop()!;
      if (id === CFB_FREE) continue;
      if (id >= total || this.entries.has(id)) {
        if (mode !== 'directory') allocation.fail('CFB directory tree has an invalid reference, overlap or cycle.');
        continue;
      }
      const entry = load(id, parent);
      if (!entry || entry.type === 'root') {
        if (mode !== 'directory') allocation.fail('CFB directory tree references an invalid entry.');
        continue;
      }
      this.entries.set(id, entry);
      if (this.entries.size - 1 > limit) cfbBudget('CFB directory exceeds its entry budget.', mode);
      let siblings = this.names.get(parent);
      if (!siblings) this.names.set(parent, siblings = new Map());
      const key = cfbDirectoryNameKey(entry.name);
      const path = prefix + entry.name;
      const red = entry.color === 0;
      if (mode === 'append-proof') {
        if (depth > (allocation.proof.maxDirectoryDepth ?? 256)) allocation.fail('Directory tree exceeds its depth bound.');
        if ((lower !== undefined && key <= lower) || (upper !== undefined && key >= upper)) {
          throw new CfbProofError('DOC_BOOKMARK_CFB_DIRECTORY_ORDER', 'Sibling directory names are duplicated or violate their full binary-search-tree bounds.', { directoryId: id });
        }
        if (parentRed && red) {
          throw new CfbProofError('DOC_BOOKMARK_CFB_DIRECTORY_COLOR', 'Sibling directory tree has consecutive red nodes.', { directoryId: id });
        }
        pathCharacters += [...path].length;
        if (pathCharacters > (allocation.proof.maxPathCharacters ?? 1_000_000)) cfbBudget('CFB directory paths exceed their character budget.', mode);
      }
      if (siblings.has(key)) {
        if (mode !== 'directory') allocation.fail('CFB storage contains duplicate names.');
      } else {
        siblings.set(key, entry);
      }
      const child = { id: entry.child, parent: entry.id, depth: depth + 1, prefix: mode === 'append-proof' ? path + '/' : '' };
      if (entry.type === 'storage' && mode !== 'append-proof') pending.push(child);
      pending.push({ id: entry.right, parent, depth: depth + 1, prefix, lower: key, upper, parentRed: red },
        { id: entry.left, parent, depth: depth + 1, prefix, lower, upper: key, parentRed: red });
      if (entry.type === 'storage' && mode === 'append-proof') pending.push(child);
    }
    if (mode !== 'directory') {
      for (let id = 1; id < total; id++) {
        if (!this.entries.has(id) && raw(id).readUInt8(66) !== 0) {
          allocation.recover('CFB directory contains unreachable allocated entries');
          break;
        }
      }
    }
  }

  children(storage: CfbEntry): readonly CfbDirectoryRecord[] {
    if (this.entries.get(storage.id) !== storage) return [];
    return Array.from(this.names.get(storage.id)?.values() ?? []);
  }

  record(entry: CfbEntry) {
    return this.allocation.source.read(this.position(entry.id), ENTRY_SIZE);
  }

  position(id: number): number {
    const slotsPerSector = this.allocation.sectorSize / ENTRY_SIZE;
    return this.allocation.position(this.sectors[Math.floor(id / slotsPerSector)]!) + id % slotsPerSector * ENTRY_SIZE;
  }

  entry(path: string | readonly string[]): CfbDirectoryRecord | undefined {
    const parts = typeof path === 'string' ? path.split('/') : path;
    let current: CfbDirectoryRecord | undefined = this.root;
    for (const name of parts) {
      current = this.names.get(current.id)?.get(cfbDirectoryNameKey(name));
      if (!current) return;
    }
    return current;
  }
}
