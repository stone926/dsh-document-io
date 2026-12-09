import { cmapGlyph, parseCmapSubtables } from './font-cmap.js';
import { glyphNameToUnicode, isFontPuaTarget } from './font-glyph-names.js';
import { parsePostGlyphNames } from './font-post.js';
import { compareFontPuaCandidates, MAX_FONT_PUA_ALTERNATIVES, selectFontPuaCandidate } from './font-pua-policy.js';
import type { CountOmittedFontPuaAlternatives, FontPuaCandidate, FontPuaConflict } from './font-pua-policy.js';
import { parseSfntTableDirectory } from './font-sfnt.js';
import { isPuaCode } from './symbol-maps.js';

export { ADOBE_GLYPH_LIST_FILE, ZAPF_DINGBATS_GLYPH_LIST_FILE, glyphNameToUnicode, isFontPuaTarget } from './font-glyph-names.js';

export const FONT_PUA_ALGORITHM = 'embedded-sfnt-v2';
export const FONT_PUA_MAX_BYTES = 16 * 1024 ** 2;
const MAX_CMAP_BYTES = 2 * 1024 ** 2;
const MAX_POST_BYTES = 2 * 1024 ** 2;
const MAX_CMAP_CODES = 512 * 1024;
const MANY_TO_ONE_PRIORITY = 16;
const MAX_GLYPH_ALIASES = MAX_FONT_PUA_ALTERNATIVES + 1;

export interface FontPuaGlyphEvidence {
  glyphId: number;
  glyphName?: string;
}

type GlyphRule = 'reverse-cmap' | 'glyph-name' | 'reverse-cmap-alias';
type GlyphCandidate = FontPuaCandidate<FontPuaGlyphEvidence> & { rule: GlyphRule; glyphId: number };
interface GlyphCandidates {
  candidates: readonly GlyphCandidate[];
  countOmittedAlternatives?: CountOmittedFontPuaAlternatives;
}

export interface FontPuaMapping extends FontPuaGlyphEvidence {
  text: string;
  basis: GlyphRule;
  conflict?: FontPuaConflict;
}

export interface FontPuaResolver {
  (code: number): FontPuaMapping | undefined;
  byGlyphId(glyphId: number): FontPuaMapping | undefined;
  candidatesByCode(code: number): GlyphCandidates;
  candidatesByGlyphId(glyphId: number): GlyphCandidates;
  hasGlyphId(glyphId: number): boolean;
  glyphIdsByCode(code: number): readonly number[];
  symbolBytesByGlyphId(glyphId: number): readonly number[];
}

type CmapIndex = Map<number, Map<number, number>>;

function indexCmap(index: CmapIndex, key: number, value: number, priority: number): void {
  let candidates = index.get(key);
  if (!candidates) index.set(key, candidates = new Map());
  const previous = candidates.get(value);
  if (previous === undefined || priority < previous) candidates.set(value, priority);
}

function rankCmap(index: CmapIndex, key: number): [number, number][] {
  return [...(index.get(key) ?? [])].sort(([valueA, priorityA], [valueB, priorityB]) => priorityA - priorityB || valueA - valueB);
}

function resolveCandidates({ candidates, countOmittedAlternatives }: GlyphCandidates): FontPuaMapping | undefined {
  const result = selectFontPuaCandidate(candidates, countOmittedAlternatives);
  if (result) return { text: result.selected.text, basis: result.selected.rule, ...result.selected.evidence,
    ...(result.conflict && { conflict: result.conflict }) };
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
  const head = table(0x68656164);
  if (head && (head.length < 54 || (head.readUInt16BE(16) & 0x4000) !== 0)) return;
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

  const puaGlyphs: CmapIndex = new Map();
  const symbolBytes: CmapIndex = new Map();
  const reverse: CmapIndex = new Map();
  const unicodeGlyphs = new Map<number, number>();
  let budget = MAX_CMAP_CODES;
  for (const subtable of subtables) {
    const direct = subtable.format !== 13;
    const priority = subtable.priority + (direct ? 0 : MANY_TO_ONE_PRIORITY);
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
            const symbolPriority = priority * 2 + Number(code <= 0xff);
            indexCmap(puaGlyphs, 0xf000 + byte, glyphId, symbolPriority);
            indexCmap(symbolBytes, glyphId, byte, symbolPriority);
          }
        } else if (isPuaCode(code)) {
          indexCmap(puaGlyphs, code, glyphId, priority * 2);
        } else if (isFontPuaTarget(String.fromCodePoint(code))) {
          if (direct) {
            const prior = unicodeGlyphs.get(code);
            unicodeGlyphs.set(code, prior === undefined || prior === glyphId ? glyphId : 0);
          }
          indexCmap(reverse, glyphId, code, priority);
        }
      }
    }
  }
  const hasGlyphId = (glyphId: number) => Number.isInteger(glyphId) && glyphId > 0 && glyphId < glyphCount;
  const empty: GlyphCandidates = { candidates: [] };
  const results = new Map<number, GlyphCandidates>();
  const candidatesByGlyphId = (glyphId: number): GlyphCandidates => {
    if (!hasGlyphId(glyphId)) return empty;
    const cached = results.get(glyphId);
    if (cached) return cached;
    const aliases = reverse.get(glyphId);
    const glyphName = names?.(glyphId);
    const named = glyphNameToUnicode(glyphName);
    let directAliases = 0;
    for (const priority of aliases?.values() ?? []) {
      if (priority < MANY_TO_ONE_PRIORITY && ++directAliases === 2) break;
    }
    const candidates: GlyphCandidate[] = [];
    for (const [code, priority] of aliases ?? []) {
      const text = String.fromCodePoint(code);
      const rule = directAliases === 1 && priority < MANY_TO_ONE_PRIORITY && unicodeGlyphs.get(code) === glyphId
        ? 'reverse-cmap' : 'reverse-cmap-alias';
      const evidence = { glyphId, ...(text === named && { glyphName }) };
      const candidate: GlyphCandidate = { rule, text, ...evidence, evidence, preference: [priority] };
      if (candidates.length === MAX_GLYPH_ALIASES && compareFontPuaCandidates(candidate, candidates.at(-1)!) >= 0) continue;
      const position = candidates.findIndex(prior => compareFontPuaCandidates(candidate, prior) < 0);
      if (position >= 0) candidates.splice(position, 0, candidate);
      else candidates.push(candidate);
      if (candidates.length > MAX_GLYPH_ALIASES) candidates.pop();
    }
    const omittedAlternatives = (aliases?.size ?? 0) - candidates.length;
    const visibleAliases = omittedAlternatives ? new Set(candidates.map(candidate => candidate.text)) : undefined;
    const countOmittedAlternatives = visibleAliases && ((selectedText: string) => {
      const point = selectedText.codePointAt(0);
      const agrees = point !== undefined && aliases!.has(point) && selectedText === String.fromCodePoint(point)
        && !visibleAliases.has(selectedText);
      return omittedAlternatives - Number(agrees);
    });
    if (named && glyphName) candidates.push({ rule: 'glyph-name', text: named, glyphId, glyphName,
      evidence: { glyphId, glyphName } });
    const result = { candidates, ...(countOmittedAlternatives && { countOmittedAlternatives }) };
    results.set(glyphId, result);
    return result;
  };
  const candidatesByCode = (code: number): GlyphCandidates => {
    const candidates: GlyphCandidate[] = [];
    const counts: CountOmittedFontPuaAlternatives[] = [];
    for (const [glyphId, priority] of rankCmap(puaGlyphs, code)) {
      const result = candidatesByGlyphId(glyphId);
      for (const candidate of result.candidates) candidates.push({ ...candidate, preference: [priority, ...(candidate.preference ?? [])] });
      if (result.countOmittedAlternatives) counts.push(result.countOmittedAlternatives);
    }
    return { candidates, ...(counts.length && { countOmittedAlternatives: (selectedText: string) =>
      counts.reduce((total, count) => total + count(selectedText), 0) }) };
  };
  const byGlyphId = (glyphId: number) => resolveCandidates(candidatesByGlyphId(glyphId));
  const byCode = (code: number) => resolveCandidates(candidatesByCode(code));
  const symbolBytesByGlyphId = (glyphId: number) => rankCmap(symbolBytes, glyphId).map(([byte]) => byte);
  return Object.assign(byCode, {
    byGlyphId,
    candidatesByCode,
    candidatesByGlyphId,
    hasGlyphId,
    glyphIdsByCode: (code: number) => rankCmap(puaGlyphs, code).map(([glyphId]) => glyphId),
    symbolBytesByGlyphId,
  });
}
