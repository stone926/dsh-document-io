import type { FontPuaCandidateDescription, FontPuaConflict } from './font-pua-policy.js';

export function describeFontPuaConflict({ selected, alternatives, omittedAlternatives = 0 }: FontPuaConflict) {
  const showGlyphIds = alternatives.some(alternative => alternative.text === selected.text
    && alternative.rule === selected.rule && alternative.mappedByte === selected.mappedByte
    && alternative.glyphId !== undefined && alternative.glyphId !== selected.glyphId);
  const describe = ({ text, rule, mappedByte, glyphId }: FontPuaCandidateDescription) => {
    const byte = mappedByte === undefined ? '' : ` 0x${mappedByte.toString(16).toUpperCase().padStart(2, '0')}`;
    const glyph = showGlyphIds && glyphId !== undefined ? `, glyph ${glyphId}` : '';
    return `${JSON.stringify(text)} (${rule}${byte}${glyph})`;
  };
  const visible = alternatives.slice(0, 3).map(describe);
  const more = alternatives.length - visible.length + omittedAlternatives;
  if (more) visible.push(`${more} more`);
  return { selected: describe(selected), alternatives: visible.join(', ') };
}
