import { cmapGlyph, parseCmapSubtables } from './font-cmap.js';
import { glyphNameToUnicode, isFontPuaTarget } from './font-glyph-names.js';
import { parsePostGlyphNames } from './font-post.js';
import { parseSfntTableDirectory } from './font-sfnt.js';
import { isPuaCode } from './symbol-maps.js';

export { ADOBE_GLYPH_LIST_FILE, glyphNameToUnicode, isFontPuaTarget } from './font-glyph-names.js';

export const FONT_PUA_ALGORITHM = 'embedded-sfnt-v1';
export const FONT_PUA_MAX_BYTES = 16 * 1024 ** 2;
const MAX_CMAP_BYTES = 2 * 1024 ** 2;
const MAX_POST_BYTES = 2 * 1024 ** 2;
const MAX_CMAP_CODES = 512 * 1024;
const AMBIGUOUS = -1;

export interface FontPuaMapping {
  text: string;
  basis: 'reverse-cmap' | 'glyph-name';
  glyphId: number;
  glyphName?: string;
}

export interface FontPuaResolver {
  (code: number): FontPuaMapping | undefined;
  byGlyphId(glyphId: number): FontPuaMapping | undefined;
  symbolByteByGlyphId(glyphId: number): number | undefined;
  hasConflict(code: number): boolean;
  hasGlyphConflict(glyphId: number): boolean;
}

function recordUnique(map: Map<number, number>, key: number, value: number): void {
  const previous = map.get(key);
  map.set(key, previous === undefined || previous === value ? value : AMBIGUOUS);
}

export function createFontPuaResolver(bytes: Buffer): FontPuaResolver | undefined {
  if (bytes.length > FONT_PUA_MAX_BYTES) return;
  const tables = parseSfntTableDirectory(bytes, 0);
  if (!tables) return;
  const entries = [...tables.values()].filter(entry => entry.length > 0).sort((a, b) => a.offset - b.offset);
  let end = 12 + 16 * tables.size;
  for (const entry of entries) {
    if (entry.offset < end) return;
    end = entry.offset + entry.length;
  }
  const table = (tag: number) => {
    const entry = tables.get(tag);
    return entry && bytes.subarray(entry.offset, entry.offset + entry.length);
  };
  const maxp = table(0x6d617870);
  const cmap = table(0x636d6170);
  const post = table(0x706f7374);
  if (!maxp || maxp.length < 6 || (cmap && cmap.length > MAX_CMAP_BYTES) || (post && post.length > MAX_POST_BYTES)) return;
  const version = maxp.readUInt32BE(0);
  if (version !== 0x00010000 && version !== 0x00005000) return;
  const glyphCount = maxp.readUInt16BE(4);
  if (!glyphCount) return;
  const subtables = cmap ? parseCmapSubtables(cmap, true) : [];
  if (!subtables) return;
  const names = parsePostGlyphNames(post, glyphCount);
  if (!names && !subtables.length) return;

  const puaGlyphs = new Map<number, number>();
  const symbolBytes = new Map<number, number>();
  const unicodeGlyphs = new Map<number, number>();
  const reverse = new Int32Array(glyphCount);
  let budget = MAX_CMAP_CODES;
  for (const subtable of subtables) {
    for (const range of subtable.ranges) {
      budget -= range.end - range.start + 1;
      if (budget < 0) return;
      for (let code = range.start; code <= range.end; code++) {
        const glyphId = cmapGlyph(subtable, range, code);
        if (glyphId >= glyphCount) return;
        if (!glyphId) continue;
        if (subtable.symbol) {
          if (code <= 0xff || (code >= 0xf000 && code <= 0xf0ff)) {
            const byte = code & 0xff;
            recordUnique(puaGlyphs, 0xf000 + byte, glyphId);
            recordUnique(symbolBytes, glyphId, byte);
          }
        } else if (isPuaCode(code)) {
          recordUnique(puaGlyphs, code, glyphId);
        } else if (isFontPuaTarget(String.fromCodePoint(code))) {
          recordUnique(unicodeGlyphs, code, glyphId);
          const previous = reverse[glyphId];
          reverse[glyphId] = !previous || previous === code ? code : AMBIGUOUS;
        }
      }
    }
  }
  for (let glyphId = 1; glyphId < reverse.length; glyphId++) {
    const code = reverse[glyphId]!;
    if (code > 0 && unicodeGlyphs.get(code) !== glyphId) reverse[glyphId] = AMBIGUOUS;
  }

  const results = new Map<number, FontPuaMapping | typeof AMBIGUOUS | undefined>();
  const find = (glyphId: number) => {
    if (!Number.isInteger(glyphId) || glyphId <= 0 || glyphId >= glyphCount) return;
    if (results.has(glyphId)) return results.get(glyphId);
    const code = reverse[glyphId]!;
    const glyphName = names?.(glyphId);
    const named = glyphNameToUnicode(glyphName);
    const text = code > 0 ? String.fromCodePoint(code) : undefined;
    let result: FontPuaMapping | typeof AMBIGUOUS | undefined;
    if (code === AMBIGUOUS || (text && named && named !== text)) {
      result = AMBIGUOUS;
    } else if (text) {
      result = { text, basis: 'reverse-cmap', glyphId, ...(named && { glyphName }) };
    } else if (named && glyphName) {
      result = { text: named, basis: 'glyph-name', glyphId, glyphName };
    }
    results.set(glyphId, result);
    return result;
  };
  const byGlyphId = (glyphId: number) => {
    const result = find(glyphId);
    return result === AMBIGUOUS ? undefined : result;
  };
  const byCode = (code: number) => {
    const glyphId = puaGlyphs.get(code);
    return glyphId === undefined ? undefined : byGlyphId(glyphId);
  };
  return Object.assign(byCode, {
    byGlyphId,
    symbolByteByGlyphId(glyphId: number): number | undefined {
      const byte = symbolBytes.get(glyphId);
      if (byte !== undefined && byte !== AMBIGUOUS && puaGlyphs.get(0xf000 + byte) === glyphId) return byte;
    },
    hasConflict(code: number): boolean {
      const glyphId = puaGlyphs.get(code);
      return glyphId === AMBIGUOUS || (glyphId !== undefined && find(glyphId) === AMBIGUOUS);
    },
    hasGlyphConflict: (glyphId: number) => find(glyphId) === AMBIGUOUS,
  });
}
