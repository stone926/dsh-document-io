import { isFontPuaTarget, isPostGlyphName } from './font-glyph-names.js';

export const FONT_PUA_RULES = [
  'reverse-cmap',
  'source-glyph-name',
  'source-symbol-byte',
  'glyph-name',
  'reverse-cmap-alias',
  'declared-font-map',
] as const;

export type FontPuaRule = (typeof FONT_PUA_RULES)[number];

export interface FontPuaCandidateDescription {
  rule: FontPuaRule;
  text: string;
  glyphId?: number;
  glyphName?: string;
  mappedByte?: number;
}

export interface FontPuaCandidate<T> extends FontPuaCandidateDescription {
  evidence: T;
  preference?: readonly number[];
}

export interface FontPuaConflict {
  selected: FontPuaCandidateDescription;
  alternatives: FontPuaCandidateDescription[];
  omittedAlternatives?: number;
}

export const MAX_FONT_PUA_ALTERNATIVES = 8;
export type CountOmittedFontPuaAlternatives = (selectedText: string) => number;

function isCandidateDescription(value: unknown): value is FontPuaCandidateDescription {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
  const item = value as Record<string, unknown>;
  const codeInRange = (code: unknown, min: number, max: number) =>
    typeof code === 'number' && Number.isInteger(code) && code >= min && code <= max;
  return FONT_PUA_RULES.includes(item.rule as FontPuaRule) && isFontPuaTarget(item.text)
    && (item.glyphId === undefined || codeInRange(item.glyphId, 1, 65535))
    && (item.mappedByte === undefined || codeInRange(item.mappedByte, 0, 255))
    && (item.glyphName === undefined || isPostGlyphName(item.glyphName));
}

export function isFontPuaConflict(value: unknown): value is FontPuaConflict {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
  const { selected, alternatives, omittedAlternatives } = value as Record<string, unknown>;
  if (!isCandidateDescription(selected) || !Array.isArray(alternatives) || !alternatives.length
    || alternatives.length > MAX_FONT_PUA_ALTERNATIVES
    || (omittedAlternatives !== undefined && (!Number.isSafeInteger(omittedAlternatives) || (omittedAlternatives as number) <= 0))) return false;
  let rank = FONT_PUA_RULES.indexOf(selected.rule);
  const seen = new Set<string>();
  for (const alternative of alternatives) {
    if (!isCandidateDescription(alternative) || !fontPuaCandidatesDisagree(selected, alternative)) return false;
    const nextRank = FONT_PUA_RULES.indexOf(alternative.rule);
    if (nextRank < rank) return false;
    rank = nextRank;
    const key = JSON.stringify(describe(alternative));
    if (seen.has(key)) return false;
    seen.add(key);
  }
  return true;
}

function compareText(a: string, b: string): number {
  let i = 0;
  while (i < a.length && i < b.length) {
    const left = a.codePointAt(i)!, right = b.codePointAt(i)!;
    if (left !== right) return left - right;
    i += left > 0xffff ? 2 : 1;
  }
  return a.length - b.length;
}

export function compareFontPuaCandidates(a: FontPuaCandidate<unknown>, b: FontPuaCandidate<unknown>): number {
  const rank = FONT_PUA_RULES.indexOf(a.rule) - FONT_PUA_RULES.indexOf(b.rule);
  if (rank) return rank;
  const left = a.preference ?? [], right = b.preference ?? [];
  for (let i = 0; i < Math.max(left.length, right.length); i++) {
    const preference = (left[i] ?? 0) - (right[i] ?? 0);
    if (preference) return preference;
  }
  const compatibility = Number(a.text.normalize('NFKC') !== a.text) - Number(b.text.normalize('NFKC') !== b.text);
  return compatibility || compareText(a.text, b.text) || (a.glyphId ?? 0) - (b.glyphId ?? 0)
    || (a.mappedByte ?? -1) - (b.mappedByte ?? -1) || compareText(a.glyphName ?? '', b.glyphName ?? '');
}

export function fontPuaCandidatesDisagree(a: FontPuaCandidateDescription, b: FontPuaCandidateDescription): boolean {
  return a.text !== b.text;
}

function describe({ rule, text, glyphId, glyphName, mappedByte }: FontPuaCandidateDescription): FontPuaCandidateDescription {
  return { rule, text, ...(glyphId !== undefined && { glyphId }), ...(glyphName !== undefined && { glyphName }),
    ...(mappedByte !== undefined && { mappedByte }) };
}

export function selectFontPuaCandidate<T extends FontPuaCandidate<unknown>>(candidates: Iterable<T>,
  countOmittedAlternatives?: CountOmittedFontPuaAlternatives):
  { selected: T; conflict?: FontPuaConflict } | undefined {
  const ranked = [...candidates].sort(compareFontPuaCandidates);
  const selected = ranked[0];
  if (selected === undefined) return;
  let omittedAlternatives = countOmittedAlternatives?.(selected.text) ?? 0;
  const alternatives: FontPuaCandidateDescription[] = [];
  const seen = new Set<string>();
  for (let i = 1; i < ranked.length; i++) {
    const candidate = ranked[i]!;
    if (!fontPuaCandidatesDisagree(selected, candidate)) continue;
    const description = describe(candidate), key = JSON.stringify(description);
    if (seen.has(key)) continue;
    seen.add(key);
    if (alternatives.length < MAX_FONT_PUA_ALTERNATIVES) alternatives.push(description);
    else omittedAlternatives++;
  }
  if (!alternatives.length) return { selected };
  return { selected, conflict: { selected: describe(selected), alternatives, ...(omittedAlternatives && { omittedAlternatives }) } };
}
