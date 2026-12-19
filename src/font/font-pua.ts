import { cmapGlyph, cmapLookup, parseCmapSubtables, parseCmapVariations } from './font-cmap.js';
import { glyphNameMapping, isFontPuaTarget, type GlyphNameScope } from './font-glyph-names.js';
import { parsePostGlyphNames } from './font-post.js';
import { compareFontPuaCandidates, decideFontPuaCandidate, MAX_FONT_PUA_ALTERNATIVES } from './font-pua-policy.js';
import type { CountOmittedFontPuaAlternatives, FontPuaCandidate, FontPuaUnresolved, FontPuaConflict, MathTokenRole } from './font-pua-policy.js';
import { parseSfntTableDirectory } from './font-sfnt.js';
import type { RecoveryAssessment } from '../recovery-policy.js';
import { isPuaCode } from './symbol-maps.js';

export { ADOBE_GLYPH_LIST_FILE, ZAPF_DINGBATS_GLYPH_LIST_FILE, glyphNameToUnicode, isFontPuaTarget } from './font-glyph-names.js';

export const FONT_PUA_MAX_BYTES = 16 * 1024 ** 2;
const MAX_CMAP_BYTES = 2 * 1024 ** 2;
const MAX_POST_BYTES = 2 * 1024 ** 2;
const MAX_CMAP_CODES = 512 * 1024;
const MANY_TO_ONE_PRIORITY = 16;
const MAX_GLYPH_ALIASES = MAX_FONT_PUA_ALTERNATIVES + 1;

export interface FontPuaGlyphEvidence {
  glyphId: number;
  glyphName?: string;
  glyphNameScope?: GlyphNameScope;
}

type GlyphRule = 'reverse-cmap' | 'glyph-name' | 'reverse-cmap-alias';
type GlyphCandidate = FontPuaCandidate<FontPuaGlyphEvidence> & { rule: GlyphRule; glyphId: number };
interface GlyphCandidates {
  candidates: readonly GlyphCandidate[];
  countOmittedAlternatives?: CountOmittedFontPuaAlternatives;
}

interface SourceGlyphCandidates extends GlyphCandidates {
  binding: 'bound' | 'absent' | 'conflicting' | 'unverified';
}

export interface FontPuaMapping extends FontPuaGlyphEvidence {
  text: string;
  basis: GlyphRule;
  conflict?: FontPuaConflict;
  recovery: RecoveryAssessment;
}

export type FontPuaDecision =
  | { mapping: FontPuaMapping }
  | (FontPuaUnresolved & { mapping?: undefined });

export interface FontPuaResolver {
  (code: number, role?: MathTokenRole): FontPuaMapping | undefined;
  decide(code: number, role?: MathTokenRole): FontPuaDecision;
  byGlyphId(glyphId: number): FontPuaMapping | undefined;
  candidatesByCode(code: number): SourceGlyphCandidates;
  candidatesBySymbolCode(code: number): SourceGlyphCandidates;
  candidatesByGlyphId(glyphId: number): GlyphCandidates;
  hasGlyphId(glyphId: number): boolean;
  glyphIdsByCode(code: number): readonly number[];
  glyphIdsBySymbolCode(code: number): readonly number[];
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

function decideCandidates({ candidates, countOmittedAlternatives }: GlyphCandidates, role?: MathTokenRole): FontPuaDecision {
  const result = decideFontPuaCandidate(candidates, countOmittedAlternatives, role);
  if (!result.selected) return result;
  return { mapping: { text: result.selected.text, basis: result.selected.rule, ...result.selected.evidence,
    recovery: result.recovery, ...(result.conflict && { conflict: result.conflict }) } };
}

export function createFontPuaResolver(bytes: Buffer, options?: { glyphNameScope?: GlyphNameScope }): FontPuaResolver | undefined {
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
  const completeSubtables = cmap ? parseCmapSubtables(cmap, true) : [];
  const subtables = completeSubtables ?? (cmap && parseCmapSubtables(cmap, false)) ?? [];
  const names = parsePostGlyphNames(post, glyphCount);
  if (!names && !subtables.length) return;

  const sourceGlyphs: CmapIndex = new Map();
  const symbolGlyphs: CmapIndex = new Map();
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
            indexCmap(symbolGlyphs, byte, glyphId, symbolPriority);
            indexCmap(symbolBytes, glyphId, byte, symbolPriority);
          }
        } else {
          const pua = isPuaCode(code);
          if (pua || code <= 0xff) indexCmap(sourceGlyphs, code, glyphId, priority * 2);
          if (pua || !isFontPuaTarget(String.fromCodePoint(code))) continue;
          if (direct) {
            const prior = unicodeGlyphs.get(code);
            unicodeGlyphs.set(code, prior === undefined || prior === glyphId ? glyphId : 0);
          }
          indexCmap(reverse, glyphId, code, priority);
        }
      }
    }
  }
  const variationAliases = new Map<number, Set<string>>();
  const variations = cmap ? parseCmapVariations(cmap) : [];
  const unicodeSubtables = subtables.filter(subtable => !subtable.symbol);
  let variationIndexComplete = completeSubtables !== undefined && variations !== undefined;
  for (const { selector, start, end, glyphId } of variations ?? []) {
    budget -= (end - start + 1) * (glyphId === undefined ? Math.max(1, unicodeSubtables.length) : 1);
    if (budget < 0 || (glyphId !== undefined && glyphId >= glyphCount)) {
      variationIndexComplete = false;
      break;
    }
    for (let code = start; code <= end; code++) {
      const text = String.fromCodePoint(code, selector);
      if (!isFontPuaTarget(text)) continue;
      const glyphs = glyphId === undefined ? unicodeSubtables.map(subtable => cmapLookup(subtable, code)) : [glyphId];
      for (const glyph of glyphs) {
        if (!glyph) continue;
        let aliases = variationAliases.get(glyph);
        if (!aliases) variationAliases.set(glyph, aliases = new Set());
        aliases.add(text);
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
    const variants = variationAliases.get(glyphId);
    const postName = names?.(glyphId);
    const glyphName = postName?.name;
    const named = glyphNameMapping(glyphName, options?.glyphNameScope);
    const nameEvidence = { glyphId, glyphName, ...(named?.kind === 'zapf-dingbats' && { glyphNameScope: 'zapf-dingbats' as const }) };
    const aliasCount = (aliases?.size ?? 0) + (variants?.size ?? 0);
    const candidates: GlyphCandidate[] = [];
    const addAlias = (text: string, priority: number, unique: boolean, weak: boolean) => {
      const rule = unique ? 'reverse-cmap' : 'reverse-cmap-alias';
      const evidence = text === named?.text ? nameEvidence : { glyphId };
      const candidate: GlyphCandidate = { rule, text, ...evidence, evidence, preference: [priority],
        ...(weak && { support: [{ domain: 'font-program', strength: 'weak' }] }) };
      if (candidates.length === MAX_GLYPH_ALIASES && compareFontPuaCandidates(candidate, candidates.at(-1)!) >= 0) return;
      const position = candidates.findIndex(prior => compareFontPuaCandidates(candidate, prior) < 0);
      if (position >= 0) candidates.splice(position, 0, candidate);
      else candidates.push(candidate);
      if (candidates.length > MAX_GLYPH_ALIASES) candidates.pop();
    };
    for (const [code, priority] of aliases ?? []) {
      const direct = priority < MANY_TO_ONE_PRIORITY;
      const unique = variationIndexComplete && aliasCount === 1 && direct && unicodeGlyphs.get(code) === glyphId;
      addAlias(String.fromCodePoint(code), priority, unique, !direct || !variationIndexComplete || unicodeGlyphs.get(code) !== glyphId);
    }
    for (const variant of variants ?? []) addAlias(variant, 0, false, !variationIndexComplete);
    const omittedAlternatives = aliasCount - candidates.length;
    const visibleAliases = omittedAlternatives ? new Set(candidates.map(candidate => candidate.text)) : undefined;
    const countOmittedAlternatives = visibleAliases && ((selectedText: string) => {
      const point = selectedText.codePointAt(0);
      const listed = point !== undefined && aliases?.has(point) && selectedText === String.fromCodePoint(point);
      const agrees = (listed || variants?.has(selectedText)) && !visibleAliases.has(selectedText);
      return omittedAlternatives - Number(agrees);
    });
    if (named && glyphName) {
      const conventional = named.kind !== 'agl' || postName?.standard;
      candidates.push({ rule: 'glyph-name', text: named.text, glyphId, glyphName, evidence: nameEvidence,
        ...(conventional && { admission: 'conventional-mapping' }) });
    }
    const result = { candidates, ...(countOmittedAlternatives && { countOmittedAlternatives }) };
    results.set(glyphId, result);
    return result;
  };
  const mergeBindings = (code: number, byte: number): [number, number][] => {
    const bindings = new Map(sourceGlyphs.get(code));
    for (const [glyphId, priority] of symbolGlyphs.get(byte) ?? []) {
      bindings.set(glyphId, Math.min(bindings.get(glyphId) ?? Infinity, priority));
    }
    return [...bindings].sort(([glyphA, rankA], [glyphB, rankB]) => rankA - rankB || glyphA - glyphB);
  };
  const puaBindings = (code: number) => {
    if (!isPuaCode(code)) return [];
    return code >= 0xf000 && code <= 0xf0ff ? mergeBindings(code, code - 0xf000) : rankCmap(sourceGlyphs, code);
  };
  const symbolBindings = (code: number) => {
    return code >= 0 && code <= 0xff ? mergeBindings(code, code) : puaBindings(code);
  };
  const candidatesForBindings = (bindings: readonly [number, number][]): SourceGlyphCandidates => {
    if (completeSubtables === undefined) return { ...empty, binding: 'unverified' };
    if (bindings.length !== 1) return { ...empty, binding: bindings.length ? 'conflicting' : 'absent' };
    const [glyphId, priority] = bindings[0]!;
    const source = candidatesByGlyphId(glyphId);
    const candidates = source.candidates.map(candidate => {
      const admission = candidate.rule === 'reverse-cmap' ? 'nominal-glyph-equivalence' : candidate.admission;
      return { ...candidate, admission: priority < MANY_TO_ONE_PRIORITY * 2 ? admission : undefined };
    });
    return { ...source, candidates, binding: 'bound' };
  };
  const candidatesByCode = (code: number) => candidatesForBindings(puaBindings(code));
  const byGlyphId = (glyphId: number) => decideCandidates(candidatesByGlyphId(glyphId)).mapping;
  const decide = (code: number, role?: MathTokenRole) => decideCandidates(candidatesByCode(code), role);
  const byCode = (code: number, role?: MathTokenRole) => decide(code, role).mapping;
  const symbolBytesByGlyphId = (glyphId: number) => rankCmap(symbolBytes, glyphId).map(([byte]) => byte);
  return Object.assign(byCode, {
    decide,
    byGlyphId,
    candidatesByCode,
    candidatesBySymbolCode: (code: number) => candidatesForBindings(symbolBindings(code)),
    candidatesByGlyphId,
    hasGlyphId,
    glyphIdsByCode: (code: number) => puaBindings(code).map(([glyphId]) => glyphId),
    glyphIdsBySymbolCode: (code: number) => symbolBindings(code).map(([glyphId]) => glyphId),
    symbolBytesByGlyphId,
  });
}
