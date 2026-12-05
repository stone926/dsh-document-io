interface CmapRange {
  start: number;
  end: number;
  value: number;
  offset?: number;
}

interface CmapSubtable {
  symbol: boolean;
  priority: number;
  format: number;
  data: Buffer;
  ranges: CmapRange[];
}

export interface SfntCmap {
  isSymbol: boolean;
  hasUnicode: boolean;
  covers(codePoint: number): boolean;
  coversAll(sample: string): boolean;
  hasSymbolByte(byte: number): boolean;
}

const MAX_CMAP_SUBTABLES = 32;
const MAX_CMAP_RANGES = 128 * 1024;

function cmapPriority(platform: number, encoding: number): number {
  if (platform === 3) return encoding === 0 ? 0 : encoding === 10 ? 1 : 3;
  if (platform === 0) return encoding === 4 || encoding === 6 ? 2 : 7 - encoding;
  return 8;
}

function cmapRanges(data: Buffer, format: number, maxRanges: number): CmapRange[] | undefined {
  if (maxRanges <= 0) return;
  if (format === 0) {
    return data.length === 262 ? [{ start: 0, end: 255, value: 0, offset: 6 }] : undefined;
  }
  if (format === 6 || format === 10) {
    const header = format === 6 ? 10 : 20;
    if (data.length < header) return;
    const start = format === 6 ? data.readUInt16BE(6) : data.readUInt32BE(12);
    const count = format === 6 ? data.readUInt16BE(8) : data.readUInt32BE(16);
    if (header + count * 2 > data.length) return;
    return count ? [{ start, end: start + count - 1, value: 0, offset: header }] : [];
  }

  if (data.length < 16) return;
  const ranges: CmapRange[] = [];
  let previousEnd = -1;
  if (format === 4) {
    const segments = data.readUInt16BE(6) / 2;
    const glyphArrayStart = 16 + segments * 8;
    if (!Number.isInteger(segments) || !segments || segments > maxRanges || glyphArrayStart > data.length) return;
    for (let i = 0; i < segments; i++) {
      const end = data.readUInt16BE(14 + i * 2);
      const start = data.readUInt16BE(16 + (segments + i) * 2);
      if (start > end || start <= previousEnd) return;
      const value = data.readInt16BE(16 + (segments * 2 + i) * 2);
      const offsetPosition = 16 + (segments * 3 + i) * 2;
      const relativeOffset = data.readUInt16BE(offsetPosition);
      const offset = relativeOffset ? offsetPosition + relativeOffset : undefined;
      if (offset !== undefined && (offset % 2 || offset < glyphArrayStart || offset + (end - start + 1) * 2 > data.length)) return;
      ranges.push({ start, end, value, offset });
      previousEnd = end;
    }
  } else {
    const groups = data.readUInt32BE(12);
    if (groups > maxRanges || 16 + groups * 12 > data.length) return;
    for (let i = 0; i < groups; i++) {
      const group = 16 + i * 12;
      const start = data.readUInt32BE(group);
      const end = data.readUInt32BE(group + 4);
      if (start > end || start <= previousEnd) return;
      ranges.push({ start, end, value: data.readUInt32BE(group + 8) });
      previousEnd = end;
    }
  }
  return ranges;
}

export function parseCmapSubtables(table: Buffer, strict: boolean): CmapSubtable[] | undefined {
  if (table.length < 4 || table.readUInt16BE(0) !== 0) return;
  const count = table.readUInt16BE(2);
  const recordsEnd = 4 + count * 8;
  if (recordsEnd > table.length || (strict && count > MAX_CMAP_SUBTABLES)) return;
  const subtables: CmapSubtable[] = [];
  const seen = new Map<number, CmapSubtable | null>();
  let maxRanges = MAX_CMAP_RANGES;
  for (let i = 0; i < count; i++) {
    const entry = 4 + i * 8;
    const platform = table.readUInt16BE(entry);
    const encoding = table.readUInt16BE(entry + 2);
    const symbol = platform === 3 && encoding === 0;
    const unicode = platform === 0 && encoding <= 6 && encoding !== 5
      || platform === 2 && encoding === 1
      || platform === 3 && (encoding === 1 || encoding === 10);
    if (!symbol && !unicode) continue;
    const start = table.readUInt32BE(entry + 4);
    const key = start * 2 + Number(symbol);
    const priority = cmapPriority(platform, encoding);
    const previous = seen.get(key);
    if (previous !== undefined) {
      if (previous) previous.priority = Math.min(previous.priority, priority);
      continue;
    }
    if (seen.size >= MAX_CMAP_SUBTABLES) break;
    seen.set(key, null);
    if (start < recordsEnd || start + 8 > table.length) {
      if (strict) return;
      continue;
    }
    const format = table.readUInt16BE(start);
    if (format === 14) continue;
    if (format !== 0 && format !== 4 && format !== 6 && format !== 10 && format !== 12 && format !== 13) {
      if (strict) return;
      continue;
    }
    const length = format >= 10 ? table.readUInt32BE(start + 4) : table.readUInt16BE(start + 2);
    const data = table.subarray(start, start + length);
    const ranges = start + length <= table.length ? cmapRanges(data, format, maxRanges) : undefined;
    const last = ranges?.at(-1);
    if (!ranges || (last && last.end > 0x10ffff)) {
      if (strict) return;
      continue;
    }
    const subtable = { symbol, priority, format, data, ranges };
    seen.set(key, subtable);
    subtables.push(subtable);
    maxRanges -= ranges.length;
  }
  return subtables;
}

export function cmapGlyph(subtable: CmapSubtable, range: CmapRange, code: number): number {
  const { format, data } = subtable;
  if (range.offset !== undefined) {
    const index = code - range.start;
    if (format === 0) return data[range.offset + index]!;
    const glyph = data.readUInt16BE(range.offset + index * 2);
    return glyph ? (glyph + range.value) & 0xffff : 0;
  }
  if (format === 4) return (code + range.value) & 0xffff;
  return format === 12 ? range.value + code - range.start : range.value;
}

function cmapLookup(subtable: CmapSubtable, code: number): number {
  let low = 0;
  let high = subtable.ranges.length - 1;
  while (low <= high) {
    const mid = (low + high) >> 1;
    const range = subtable.ranges[mid]!;
    if (code < range.start) high = mid - 1;
    else if (code > range.end) low = mid + 1;
    else return cmapGlyph(subtable, range, code);
  }
  return 0;
}

export function parseCmap(table: Buffer | undefined): SfntCmap {
  const subtables = table ? parseCmapSubtables(table, false) ?? [] : [];
  const unicode = subtables.filter(subtable => !subtable.symbol);
  const symbols = subtables.filter(subtable => subtable.symbol);
  const covers = (codePoint: number) => unicode.some(subtable => cmapLookup(subtable, codePoint) !== 0);
  return {
    isSymbol: symbols.length > 0,
    hasUnicode: unicode.length > 0,
    covers,
    coversAll(sample: string): boolean {
      for (const ch of sample) if (!covers(ch.codePointAt(0)!)) return false;
      return true;
    },
    hasSymbolByte(byte: number): boolean {
      if (byte < 0 || byte > 0xff) return false;
      return symbols.some(subtable => cmapLookup(subtable, 0xf000 + byte) !== 0 || cmapLookup(subtable, byte) !== 0);
    },
  };
}
