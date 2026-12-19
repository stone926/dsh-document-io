import { isFontPuaTarget, isPostGlyphName } from './font-glyph-names.js';
import { currentRecoveryMode, recoveryAssessment, type RecoveryAssessment } from '../recovery-policy.js';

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
  admission?: 'normative-decoding' | 'conventional-mapping' | 'nominal-glyph-equivalence';
  support?: readonly FontPuaSupport[];
  blocked?: boolean;
  blocksStrict?: boolean;
}

export interface FontPuaSupport {
  domain: string;
  strength: 'weak' | 'moderate' | 'strong';
}

export type MathTokenRole = 'operator' | 'number' | 'identifier';
const tokenShape: Record<MathTokenRole, RegExp> = {
  operator: /^\p{Sm}+$/u, number: /^\p{N}+$/u, identifier: /^\p{L}[\p{L}\p{M}]*$/u,
};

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

export function isFontPuaCandidateList(value: unknown): value is FontPuaCandidateDescription[] {
  if (!Array.isArray(value) || !value.length || value.length > MAX_FONT_PUA_ALTERNATIVES) return false;
  let rank = -1;
  const seen = new Set<string>();
  for (const item of value) {
    if (!isCandidateDescription(item)) return false;
    const nextRank = FONT_PUA_RULES.indexOf(item.rule);
    if (nextRank < rank) return false;
    rank = nextRank;
    const key = JSON.stringify(describe(item));
    if (seen.has(key)) return false;
    seen.add(key);
  }
  return true;
}

export function isFontPuaConflict(value: unknown): value is FontPuaConflict {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
  const { selected, alternatives, omittedAlternatives } = value as Record<string, unknown>;
  return isCandidateDescription(selected) && isFontPuaCandidateList(alternatives)
    && alternatives.every(other => fontPuaCandidatesDisagree(selected, other))
    && (omittedAlternatives === undefined || (Number.isSafeInteger(omittedAlternatives) && (omittedAlternatives as number) > 0));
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

function fontPuaCandidatesDisagree(a: FontPuaCandidateDescription, b: FontPuaCandidateDescription): boolean {
  return a.text !== b.text;
}

function describe({ rule, text, glyphId, glyphName, mappedByte }: FontPuaCandidateDescription): FontPuaCandidateDescription {
  return { rule, text, ...(glyphId !== undefined && { glyphId }), ...(glyphName !== undefined && { glyphName }),
    ...(mappedByte !== undefined && { mappedByte }) };
}

// The empty string cannot be a decoded glyph. It counts all omitted
// alternatives when there is no accepted reading to exclude.
function candidateSummary(ranked: readonly FontPuaCandidate<unknown>[],
  countOmitted: CountOmittedFontPuaAlternatives | undefined, selected?: FontPuaCandidateDescription) {
  const candidates: FontPuaCandidateDescription[] = [];
  let omittedCandidates = countOmitted?.(selected?.text ?? '') ?? 0;
  const seen = new Set<string>();
  for (const candidate of ranked) {
    if (selected && (candidate.blocksStrict === false || !fontPuaCandidatesDisagree(selected, candidate))) continue;
    const description = describe(candidate), key = JSON.stringify(description);
    if (seen.has(key)) continue;
    seen.add(key);
    if (candidates.length < MAX_FONT_PUA_ALTERNATIVES) candidates.push(description);
    else omittedCandidates++;
  }
  return { candidates, ...(omittedCandidates && { omittedCandidates }) };
}

const strength = { weak: 1, moderate: 2, strong: 3 } as const;
const fallbackSupport: Record<FontPuaRule, FontPuaSupport> = {
  'reverse-cmap': { domain: 'font-program', strength: 'strong' },
  'reverse-cmap-alias': { domain: 'font-program', strength: 'moderate' },
  'source-glyph-name': { domain: 'font-program', strength: 'moderate' },
  'glyph-name': { domain: 'font-program', strength: 'moderate' },
  'source-symbol-byte': { domain: 'symbol-convention', strength: 'strong' },
  'declared-font-map': { domain: 'symbol-convention', strength: 'moderate' },
};

interface Hypothesis<T> {
  candidate: T;
  score: number;
  domains: number;
  hasCharacterEvidence: boolean;
}

function scoreHypotheses<T extends FontPuaCandidate<unknown>>(candidates: readonly T[], role?: MathTokenRole): Hypothesis<T>[] {
  const byText = new Map<string, { candidate: T; domains: Map<string, number> }>();
  for (const candidate of candidates) {
    let hypothesis = byText.get(candidate.text);
    if (!hypothesis) byText.set(candidate.text, hypothesis = { candidate, domains: new Map() });
    for (const support of candidate.support ?? [fallbackSupport[candidate.rule]]) {
      const previous = hypothesis.domains.get(support.domain) ?? 0;
      hypothesis.domains.set(support.domain, Math.max(previous, strength[support.strength]));
    }
  }
  if (role && byText.size > 1) for (const [text, { domains }] of byText) {
    if (tokenShape[role].test(text)) domains.set('context', Math.max(domains.get('context') ?? 0, strength.weak));
  }
  return Array.from(byText.values(), ({ candidate, domains }) => ({
    candidate, domains: domains.size, score: [...domains.values()].reduce((sum, value) => sum + value, 0),
    hasCharacterEvidence: [...domains.keys()].some(domain => domain !== 'context'),
  })).sort((a, b) => b.score - a.score);
}

interface FontPuaSelection<T> {
  selected: T;
  recovery: RecoveryAssessment;
  conflict?: FontPuaConflict;
}

export interface FontPuaUnresolved {
  selected?: undefined;
  recovery: RecoveryAssessment;
  candidates?: FontPuaCandidateDescription[];
  omittedCandidates?: number;
}

export function decideFontPuaCandidate<T extends FontPuaCandidate<unknown>>(candidates: Iterable<T>,
  countOmittedAlternatives?: CountOmittedFontPuaAlternatives, role?: MathTokenRole): FontPuaSelection<T> | FontPuaUnresolved {
  const ranked = [...candidates].filter(candidate => isFontPuaTarget(candidate.text)).sort(compareFontPuaCandidates);
  const eligible = ranked.filter(candidate => !candidate.blocked);
  const materialTexts = new Set(eligible.filter(candidate => candidate.admission || candidate.blocksStrict !== false).map(candidate => candidate.text));
  const admitted = eligible.find(candidate => candidate.admission
    && materialTexts.size === 1
    && !countOmittedAlternatives?.(candidate.text));
  if (admitted) return { selected: admitted, recovery: recoveryAssessment({
    sourceLayer: 'original', derivation: admitted.admission!, evidenceStatus: 'supported', decision: 'accept',
  }), ...conflictDetails(admitted, ranked, countOmittedAlternatives) };

  const [best, next] = scoreHypotheses(eligible, currentRecoveryMode() === 'heuristic' ? role : undefined);
  const omitted = best && countOmittedAlternatives?.(best.candidate.text);
  if (currentRecoveryMode() === 'heuristic' && best?.hasCharacterEvidence && best.score >= 2 && !omitted
    && (!next || best.score - next.score >= (best.domains > 1 ? 1 : 2))) {
    return { selected: best.candidate, recovery: recoveryAssessment({
      sourceLayer: 'original', derivation: 'heuristic', evidenceStatus: 'supported', decision: 'accept',
    }), ...conflictDetails(best.candidate, ranked, countOmittedAlternatives) };
  }
  const evidenceStatus = omitted || next ? 'ambiguous' : 'unresolved';
  return {
    recovery: recoveryAssessment({ sourceLayer: 'original', derivation: 'unresolved',
      evidenceStatus, decision: 'retain-unresolved',
    }),
    ...(evidenceStatus === 'ambiguous' ? candidateSummary(eligible, countOmittedAlternatives) : {}),
  };
}

function conflictDetails<T extends FontPuaCandidate<unknown>>(selected: T, ranked: readonly T[],
  countOmittedAlternatives: CountOmittedFontPuaAlternatives | undefined): { conflict?: FontPuaConflict } {
  const { candidates: alternatives, omittedCandidates: omittedAlternatives } = candidateSummary(ranked, countOmittedAlternatives, selected);
  return alternatives.length ? { conflict: { selected: describe(selected), alternatives, ...(omittedAlternatives && { omittedAlternatives }) } } : {};
}

export function selectFontPuaCandidate<T extends FontPuaCandidate<unknown>>(candidates: Iterable<T>,
  countOmittedAlternatives?: CountOmittedFontPuaAlternatives, role?: MathTokenRole): FontPuaSelection<T> | undefined {
  const result = decideFontPuaCandidate(candidates, countOmittedAlternatives, role);
  if (result.selected !== undefined) return { ...result, selected: result.selected };
}
