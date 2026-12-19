import { canonicalSymbolFont, decodeSymbol } from '../font/symbol-maps.js';
import type { MtefReader, Node } from './word-mtef-reader.js';

export interface MathPreview {
  text: string;
  runs: readonly { text: string; font: string; pos: number; symbolByte?: number }[];
  sha256: string;
}

// A few v3 writers put a symbol byte in a private character slot. The
// low byte alone is insufficient. Require one unknown, the exact named
// symbol font, one glyph per run and a match of the whole saved layout.
export function corroborateLegacySymbol(reader: MtefReader, nodes: Node[], preview: MathPreview) {
  const [line] = nodes, [diagnostic] = reader.diagnostics;
  if (reader.version !== 3 || reader.failureStart !== undefined || reader.diagnostics.length !== 1
    || diagnostic?.code !== 'MTEF_CHAR_ENCODING' || nodes.length !== 1 || line?.tag !== 'line'
    || !preview.runs.length || preview.runs.length > 256) return;
  const proof: { glyph: Extract<Node, { tag: 'char' }>; index: number }[] = [];
  let index = 0;
  const literal = (glyph: Node) => {
    const run = preview.runs[index++];
    if (!run || glyph.tag !== 'char' || glyph.embellishments.length || [...run.text].length !== 1) return;
    if (glyph.code !== null) {
      const expected = String.fromCharCode(glyph.code);
      // Symbol font delta can be encoded as the increment sign.
      if (run.text !== expected && !(expected === 'Δ' && run.text === '∆')) return;
    } else {
      const font = reader.fonts[-glyph.face]?.name, name = canonicalSymbolFont(font);
      const position = glyph.fontPosition;
      if (!name || glyph.face >= 0 || glyph.start !== diagnostic.offset || canonicalSymbolFont(run.font) !== name
        || position === null || position < 0xf720 || position > 0xf7ff || run.symbolByte !== position - 0xf700
        || decodeSymbol(font, run.symbolByte.toString(16))[0] !== run.text) return;
      proof.push({ glyph, index: index - 1 });
    }
    return run.text;
  };
  let expected = '';
  for (const item of line.children) {
    if (item.tag === 'char') {
      const value = literal(item);
      if (!value) return;
      expected += value;
    } else {
      if (item.tag !== 'template' || item.selector < 27 || item.selector > 29 || item.options || item.variation
        || item.children.length !== 2) return;
      for (const [i, slot] of item.children.entries()) {
        if (slot.tag !== 'line') return;
        if (!slot.children.length) continue;
        const tag = i ? 'sup' : 'sub';
        expected += '<' + tag + '>';
        for (const child of slot.children) {
          const value = literal(child);
          if (!value) return;
          expected += value;
        }
        expected += '</' + tag + '>';
      }
    }
  }
  if (index !== preview.runs.length || expected !== preview.text || proof.length !== 1) return;
  const match = proof[0]!, run = preview.runs[match.index]!;
  match.glyph.fontCharacter = run.text;
  reader.characterMappings.push({ basis: 'bound-wmf-symbol', offset: match.glyph.start, typeface: match.glyph.face,
    fontPosition: match.glyph.fontPosition, text: run.text, previewSha256: preview.sha256,
    font: run.font, previewOffset: run.pos, symbolByte: run.symbolByte, sourceDiagnostic: diagnostic });
  reader.diagnostics.pop();
}
