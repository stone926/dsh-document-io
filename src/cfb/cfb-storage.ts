import { CFB_END, CFB_FREE, CFB_HEADER_BYTES, CFB_MINI_SIZE, DIFAT_SECTOR, FAT_SECTOR } from './cfb-allocation.js';
import { allocationSize, indexAllocation } from './cfb-append.js';
import { CFB_SIGNATURE } from './cfb-source.js';
import type { CfbStream } from './cfb-file.js';
import type { CfbDirectoryRecord, CfbTree } from './cfb-tree.js';
import { DocumentError } from '../errors.js';

const sector = CFB_HEADER_BYTES;
const blocks = (bytes: number) => Math.ceil(bytes / sector);
const position = (id: number) => sector * (id + 1);
const invalid = (): never => { throw new DocumentError('DOCUMENT_CORRUPT', 'Incomplete embedded CFB storage.'); };

// Native ObjectPool substorages have a directory and data streams, but
// share the parent's sector tables. Build a self-contained V3 envelope
// from exactly the reachable entries. Never copy other streams or slack.
export function packageStorage(tree: CfbTree, root: CfbDirectoryRecord,
  streamOf: (entry: CfbDirectoryRecord) => CfbStream | undefined, maximum: number) {
  const entries = [root], directoryIds = new Map<number, number>([[root.id, 0]]);
  let miniCount = 0, normalCount = 0;
  for (let i = 0; i < entries.length; i++) {
    const entry = entries[i]!;
    if (entry.type === 'storage') {
      for (const child of tree.children(entry)) {
        if (directoryIds.has(child.id)) invalid();
        directoryIds.set(child.id, entries.length);
        entries.push(child);
      }
    } else if (entry.size < 4096) miniCount += Math.ceil(entry.size / CFB_MINI_SIZE);
    else normalCount += blocks(entry.size);
  }
  const dirs = blocks(entries.length * 128), miniFat = blocks(miniCount * 4), miniBytes = miniCount * CFB_MINI_SIZE;
  const miniStart = dirs + miniFat, normalStart = miniStart + blocks(miniBytes), fatStart = normalStart + normalCount;
  const { fatCount, difatCount, total } = allocationSize(fatStart, sector);
  const length = position(total);
  if (!Number.isSafeInteger(maximum) || length > maximum || length > 0x7fffffff) {
    throw new DocumentError('DOCUMENT_TOO_LARGE', 'Embedded CFB document exceeds its byte budget.');
  }
  const out = Buffer.alloc(length);
  CFB_SIGNATURE.copy(out);
  out.writeUInt16LE(0x3e, 24);
  out.writeUInt16LE(3, 26);
  out.writeUInt16LE(0xfffe, 28);
  out.writeUInt16LE(9, 30);
  out.writeUInt16LE(6, 32);
  out.writeUInt32LE(4096, 56);
  out.writeUInt32LE(miniFat ? dirs : CFB_END, 60);
  out.writeUInt32LE(miniFat, 64);
  const fat = position(fatStart), small = position(dirs);
  out.fill(0xff, small, position(miniStart));
  out.fill(0xff, fat);
  const fatIds = Array.from({ length: fatCount }, (_, i) => fatStart + i);
  const difatIds = Array.from({ length: difatCount }, (_, i) => fatStart + fatCount + i);
  indexAllocation(out, sector, fatIds, difatIds);
  for (const id of fatIds) out.writeUInt32LE(FAT_SECTOR, fat + 4 * id);
  for (const id of difatIds) out.writeUInt32LE(DIFAT_SECTOR, fat + 4 * id);
  const chain = (offset: number, start: number, count: number) => {
    for (let i = 0; i < count; i++) {
      out.writeUInt32LE(i + 1 < count ? start + i + 1 : CFB_END, offset + 4 * (start + i));
    }
  };
  chain(fat, 0, dirs);
  chain(fat, dirs, miniFat);
  chain(fat, miniStart, blocks(miniBytes));

  const remap = (id: number) => id === CFB_FREE ? CFB_FREE : directoryIds.get(id) ?? invalid();
  let mini = 0, normal = normalStart;
  for (const [id, entry] of entries.entries()) {
    const offset = sector + id * 128;
    const name = id ? entry.name : 'Root Entry';
    if (!name || name.length > 31 || /[\u0000/\\:!]/u.test(name)) invalid();
    out.write(name, offset, 'utf16le');
    out.writeUInt16LE((name.length + 1) * 2, offset + 64);
    out[offset + 66] = id === 0 ? 5 : entry.type === 'stream' ? 2 : 1;
    out[offset + 67] = id === 0 ? 1 : entry.color;
    out.writeUInt32LE(id ? remap(entry.left) : CFB_FREE, offset + 68);
    out.writeUInt32LE(id ? remap(entry.right) : CFB_FREE, offset + 72);
    out.writeUInt32LE(entry.type === 'storage' ? remap(entry.child) : CFB_FREE, offset + 76);
    if (entry.type === 'storage') {
      tree.record(entry).copy(out, offset + 80, 80, 116);
      if (!id) {
        out.fill(0, offset + 100, offset + 108);
        out.writeUInt32LE(miniBytes ? miniStart : CFB_END, offset + 116);
        out.writeUInt32LE(miniBytes, offset + 120);
      }
      continue;
    }
    const source = streamOf(entry);
    if (!source || source.size !== entry.size) return invalid();
    const tiny = entry.size < 4096, first = tiny ? mini : normal;
    out.writeUInt32LE(entry.size ? first : CFB_END, offset + 116);
    out.writeUInt32LE(entry.size, offset + 120);
    const start = tiny ? position(miniStart) + mini * CFB_MINI_SIZE : position(normal);
    const count = Math.ceil(entry.size / (tiny ? CFB_MINI_SIZE : sector));
    chain(tiny ? small : fat, first, count);
    for (let pos = 0; pos < entry.size; pos += 65536) {
      source.read(pos, Math.min(65536, entry.size - pos)).copy(out, start + pos);
    }
    if (tiny) mini += count;
    else normal += count;
  }
  return out;
}
