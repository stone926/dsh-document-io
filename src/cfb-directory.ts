import type { DocumentConfig } from './service-types.js';
import { DEFAULT_CONFIG } from './config.js';
import { DocumentError } from './errors.js';

export type CfbDocumentFormat = 'doc' | 'xls' | 'ppt';

const SIGNATURE = Buffer.from('d0cf11e0a1b11ae1', 'hex');
const HEADER_BYTES = 512;
const ENTRY_BYTES = 128;
const END_OF_CHAIN = 0xfffffffe;
const FREE_SECTOR = 0xffffffff;
const NO_STREAM = 0xffffffff;
const HEADER_FAT_SECTORS = 109;
const STORAGE = 1;
const STREAM = 2;
const MAIN_STREAMS: readonly [CfbDocumentFormat, readonly string[]][] = [
  ['doc', ['worddocument']],
  ['xls', ['workbook', 'book']],
  ['ppt', ['powerpoint document']],
];
const ENCRYPTION_STREAMS = ['encryptedpackage', 'encryptioninfo'];

interface DirectoryEntry {
  name: string;
  type: number;
  left: number;
  right: number;
  child: number;
  claimed: boolean;
  children: DirectoryEntry[];
}

function unreadable(): never {
  throw new DocumentError('DOCUMENT_CORRUPT', 'Document container cannot be read to identify its format.');
}

export function hasCfbSignature(bytes: Buffer): boolean {
  return bytes.length >= SIGNATURE.length && bytes.subarray(0, SIGNATURE.length).equals(SIGNATURE);
}

class Sectors {
  readonly size: number;
  readonly count: number;

  constructor(private readonly bytes: Buffer) {
    const shift = bytes.readUInt16LE(30);
    if (shift < 2) unreadable();
    this.size = 2 ** shift;
    this.count = Math.ceil(bytes.length / this.size) - 1;
  }

  whole(index: number): Buffer {
    const start = (index + 1) * this.size;
    if (start + this.size > this.bytes.length) unreadable();
    return this.bytes.subarray(start, start + this.size);
  }

  available(index: number): Buffer {
    const start = (index + 1) * this.size;
    return this.bytes.subarray(Math.min(start, this.bytes.length), Math.min(start + this.size, this.bytes.length));
  }
}

function appendTableSectors(list: Buffer, slots: number, sectors: Sectors, table: number[]): void {
  for (let slot = 0; slot < slots; slot++) {
    const index = list.readUInt32LE(slot * 4);
    if (index === END_OF_CHAIN || index === FREE_SECTOR) return;
    const sector = sectors.whole(index);
    for (let offset = 0; offset < sector.length && table.length < sectors.count; offset += 4) table.push(sector.readUInt32LE(offset));
  }
}

function allocationTable(bytes: Buffer, sectors: Sectors): number[] {
  const table: number[] = [];
  appendTableSectors(bytes.subarray(76, HEADER_BYTES), HEADER_FAT_SECTORS, sectors, table);
  const tableSectors = bytes.readUInt32LE(44);
  const difatSectors = bytes.readUInt32LE(72);
  if (difatSectors !== 0) {
    let next = bytes.readUInt32LE(68);
    if (next >= sectors.count || difatSectors > sectors.count) unreadable();
    const slots = sectors.size / 4 - 1;
    if (difatSectors !== Math.floor((tableSectors - HEADER_FAT_SECTORS + slots - 1) / slots)) unreadable();
    for (let index = 0; index < difatSectors; index++) {
      const sector = sectors.whole(next);
      appendTableSectors(sector, slots, sectors, table);
      next = sector.readUInt32LE(slots * 4);
    }
    if (next !== END_OF_CHAIN && next !== FREE_SECTOR) unreadable();
  }
  return table;
}

function directoryBytes(bytes: Buffer, sectors: Sectors, table: readonly number[]): Buffer {
  const parts: Buffer[] = [];
  let sector = bytes.readUInt32LE(48);
  for (let step = 0; step < table.length && sector !== END_OF_CHAIN && sector < table.length; step++) {
    parts.push(sectors.available(sector));
    sector = table[sector]!;
  }
  return Buffer.concat(parts);
}

const utf16 = new TextDecoder('utf-16le', { ignoreBOM: true });

function directoryEntry(directory: Buffer, index: number): DirectoryEntry {
  const record = directory.subarray(index * ENTRY_BYTES, (index + 1) * ENTRY_BYTES);
  const nameEnd = Math.min(record.readUInt16LE(64), 64) - 2;
  return {
    name: utf16.decode(record.subarray(0, nameEnd < 0 ? 64 + nameEnd : nameEnd)),
    type: record.readUInt8(66),
    left: record.readUInt32LE(68),
    right: record.readUInt32LE(72),
    child: record.readUInt32LE(76),
    claimed: false,
    children: [],
  };
}

function directoryTree(directory: Buffer): DirectoryEntry {
  const total = Math.floor(directory.length / ENTRY_BYTES);
  if (total < 1) unreadable();
  const loaded = new Map<number, DirectoryEntry>();
  const entry = (index: number) => {
    let value = loaded.get(index);
    if (!value) {
      value = directoryEntry(directory, index);
      loaded.set(index, value);
    }
    return value;
  };
  const root = entry(0);
  type Step = { visit: number; storage: DirectoryEntry } | { list: DirectoryEntry; storage: DirectoryEntry }
    | { descend: DirectoryEntry };
  const pending: Step[] = [{ descend: root }];
  while (pending.length) {
    const step = pending.pop()!;
    if ('descend' in step) {
      if (step.descend.child !== NO_STREAM) pending.push({ visit: step.descend.child, storage: step.descend });
    } else if ('list' in step) {
      step.storage.children.push(step.list);
    } else if (step.visit !== NO_STREAM && step.visit < total) {
      const current = entry(step.visit);
      if (current.claimed) continue;
      current.claimed = true;
      pending.push({ descend: current }, { visit: current.right, storage: step.storage },
        { list: current, storage: step.storage }, { visit: current.left, storage: step.storage });
    }
  }
  return root;
}

function listedEntries(root: DirectoryEntry): number {
  let count = 0;
  const pending = [root];
  while (pending.length) {
    for (const child of pending.pop()!.children) {
      if (child.type !== STORAGE && child.type !== STREAM) continue;
      count += 1;
      if (child.type === STORAGE) pending.push(child);
    }
  }
  return count;
}

export function detectCfbDocument(bytes: Buffer, config: Pick<DocumentConfig, 'maxArchiveEntries'>): CfbDocumentFormat {
  if (bytes.length < HEADER_BYTES || !hasCfbSignature(bytes)) unreadable();
  const sectors = new Sectors(bytes);
  const root = directoryTree(directoryBytes(bytes, sectors, allocationTable(bytes, sectors)));
  if (listedEntries(root) > (config.maxArchiveEntries ?? DEFAULT_CONFIG.maxArchiveEntries)) {
    throw new DocumentError('DOCUMENT_TOO_LARGE', 'CFB directory exceeds its entry budget.');
  }
  const names = new Set(root.children.map(child => child.name.toLowerCase()));
  const formats = MAIN_STREAMS.filter(([, streams]) => streams.some(name => names.has(name))).map(([format]) => format);
  if (!formats.length && ENCRYPTION_STREAMS.some(name => names.has(name))) {
    throw new DocumentError('DOCUMENT_ENCRYPTED', 'Office package requires decryption before reading.');
  }
  if (formats.length !== 1) {
    throw new DocumentError('DOCUMENT_TYPE_MISMATCH', 'Content does not identify one supported document format.');
  }
  return formats[0]!;
}
