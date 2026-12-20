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

interface CmapVariation {
  selector: number;
  start: number;
  end: number;
  glyphId?: number;
}

export interface SfntCmap {
  isSymbol: boolean;
  hasUnicode: boolean;
  covers(codePoint: number): boolean;
  coversAll(sample: string): boolean;
  hasSymbolByte(byte: number): boolean;
  symbolRenderingCode(byte: number): number | undefined;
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

// With an explicitly symbolic PDF font, a lone (1, 0) table maps bytes
// directly to glyphs. Keep this lookup out of Unicode font resolution.
export function macByteCmap(table: Buffer): CmapSubtable | undefined {
  if (table.length < 12 || table.readUInt32BE(0) !== 1 || table.readUInt32BE(4) !== 0x10000) return;
  const start = table.readUInt32BE(8);
  if (start < 12 || start + 6 > table.length) return;
  const format = table.readUInt16BE(start), length = table.readUInt16BE(start + 2);
  if ((format !== 0 && format !== 6) || length < 6 || start + length > table.length) return;
  const data = table.subarray(start, start + length), ranges = cmapRanges(data, format, 1);
  if (ranges?.length === 1 && ranges[0]!.end < 256) return { symbol: true, priority: 0, format, data, ranges };
}

export function parseCmapSubtables(table: Buffer, strict: boolean): CmapSubtable[] | undefined {
  if (table.length < 4 || table.readUInt16BE(0) !== 0) return;
  const count = table.readUInt16BE(2);
  const recordsEnd = 4 + count * 8;
  if (recordsEnd > table.length) return;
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
    if (seen.size >= MAX_CMAP_SUBTABLES) {
      if (strict) return;
      break;
    }
    seen.set(key, null);
    if (start < recordsEnd || start + 8 > table.length) {
      if (strict) return;
      continue;
    }
    const format = table.readUInt16BE(start);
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

function readVariationRanges(data: Buffer, headerEnd: number, offset: number, selector: number,
  isDefault: boolean, budget: number): CmapVariation[] | undefined {
  if (!offset) return [];
  if (offset < headerEnd || offset + 4 > data.length) return;
  const count = data.readUInt32BE(offset);
  const size = isDefault ? 4 : 5;
  if (count > budget || offset + 4 + count * size > data.length) return;
  const ranges: CmapVariation[] = [];
  let previousEnd = -1;
  for (let index = 0; index < count; index++) {
    const position = offset + 4 + index * size;
    const start = data.readUIntBE(position, 3);
    const end = start + (isDefault ? data[position + 3]! : 0);
    if (start <= previousEnd || end > 0x10ffff || (start <= 0xdfff && end >= 0xd800)) return;
    ranges.push({ selector, start, end, ...(isDefault ? {} : { glyphId: data.readUInt16BE(position + 3) }) });
    previousEnd = end;
  }
  return ranges;
}

export function parseCmapVariations(table: Buffer): CmapVariation[] | undefined {
  if (table.length < 4 || table.readUInt16BE(0) !== 0) return;
  const count = table.readUInt16BE(2);
  const recordsEnd = 4 + count * 8;
  if (recordsEnd > table.length) return;
  const variations: CmapVariation[] = [];
  let subtableOffset: number | undefined;
  for (let index = 0; index < count; index++) {
    const record = 4 + 8 * index;
    if (table.readUInt16BE(record) !== 0 || table.readUInt16BE(record + 2) !== 5) continue;
    const offset = table.readUInt32BE(record + 4);
    if (offset === subtableOffset) continue;
    if (subtableOffset !== undefined || offset < recordsEnd || offset + 10 > table.length || table.readUInt16BE(offset) !== 14) return;
    subtableOffset = offset;
    const length = table.readUInt32BE(offset + 2);
    const selectorCount = table.readUInt32BE(offset + 6);
    const headerEnd = 10 + 11 * selectorCount;
    if (selectorCount > MAX_CMAP_RANGES || headerEnd > length || offset + length > table.length) return;
    const data = table.subarray(offset, offset + length);
    let previousSelector = -1;
    for (let selectorIndex = 0; selectorIndex < selectorCount; selectorIndex++) {
      const position = 10 + 11 * selectorIndex;
      const selector = data.readUIntBE(position, 3);
      if (selector <= previousSelector || selector > 0x10ffff || !/\p{Variation_Selector}/u.test(String.fromCodePoint(selector))) return;
      const defaults = readVariationRanges(data, headerEnd, data.readUInt32BE(position + 3), selector, true, MAX_CMAP_RANGES - variations.length);
      if (!defaults) return;
      const additions = readVariationRanges(data, headerEnd, data.readUInt32BE(position + 7), selector, false,
        MAX_CMAP_RANGES - variations.length - defaults.length);
      if (!additions) return;
      let defaultIndex = 0;
      for (const addition of additions) {
        while (defaultIndex < defaults.length && defaults[defaultIndex]!.end < addition.start) defaultIndex++;
        if (defaults[defaultIndex] && defaults[defaultIndex]!.start <= addition.start) return;
      }
      for (const variation of defaults) variations.push(variation);
      for (const variation of additions) variations.push(variation);
      previousSelector = selector;
    }
  }
  return variations;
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

export function cmapLookup(subtable: CmapSubtable, code: number): number {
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
    symbolRenderingCode(byte: number): number | undefined {
      if (!Number.isInteger(byte) || byte < 0 || byte > 0xff) return;
      const codes = [0xf000 + byte, byte];
      const ids = new Set(codes.flatMap(code => symbols.map(table => cmapLookup(table, code))).filter(Boolean));
      if (ids.size !== 1) return;
      return codes.find(code => symbols.some(table => cmapLookup(table, code) !== 0)
        && unicode.every(table => { const id = cmapLookup(table, code); return !id || ids.has(id); }));
    },
  };
}
