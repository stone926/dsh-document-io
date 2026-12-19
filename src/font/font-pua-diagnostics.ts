import type { FontPuaCandidateDescription, FontPuaConflict } from './font-pua-policy.js';

export function describeFontPuaConflict({ selected, alternatives, omittedAlternatives = 0 }: FontPuaConflict) {
  const showGlyphIds = alternatives.some(alternative => alternative.text === selected.text
    && alternative.rule === selected.rule && alternative.mappedByte === selected.mappedByte
    && alternative.glyphId !== undefined && alternative.glyphId !== selected.glyphId);
  return { selected: describe(selected, showGlyphIds), alternatives: list(alternatives, omittedAlternatives, showGlyphIds) };
}

function describe({ text, rule, mappedByte, glyphId }: FontPuaCandidateDescription, showGlyphIds: boolean) {
  const byte = mappedByte === undefined ? '' : ' 0x' + mappedByte.toString(16).toUpperCase().padStart(2, '0');
  const glyph = showGlyphIds && glyphId !== undefined ? ', glyph ' + glyphId : '';
  return JSON.stringify(text) + ' (' + rule + byte + glyph + ')';
}

function list(alternatives: readonly FontPuaCandidateDescription[], omitted: number, showGlyphIds: boolean) {
  const visible = alternatives.slice(0, 3).map(value => describe(value, showGlyphIds));
  const more = alternatives.length - visible.length + omitted;
  if (more) visible.push(more + ' more');
  return visible.join(', ');
}

// Keep the ledger short. The source map retains each occurrence.
export class PuaIssueSamples {
  private readonly examples = new Map<string, string>();

  add(location: string, marker: string, candidates: readonly FontPuaCandidateDescription[], omitted = 0) {
    if (this.examples.size >= 8) return;
    const detail = marker + ' candidates: ' + list(candidates, omitted, false);
    if (!this.examples.has(detail)) this.examples.set(detail, '- ' + location + ' | ' + detail);
  }

  lines() { return [...this.examples.values()]; }
}
