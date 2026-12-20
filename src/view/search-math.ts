import { latexSymbolCommand, naryCommand } from '../office/office-math-latex.js';
import type { MappedText } from './search-projection.js';

// Expand only glyphs requested by the literal query. Fences, ordinary
// prose, regular expressions and field values remain in source spelling.
export function mathQuery(pattern: string) {
  const commands = new Map<string, string>();
  for (const glyph of pattern) {
    const name = latexSymbolCommand(glyph);
    if (name) commands.set(name, glyph);
    const large = naryCommand(glyph);
    if (large && !commands.has(large)) commands.set(large, glyph);
    if (glyph === '→') commands.set('rightarrow', glyph);
  }
  return commands.size ? commands : undefined;
}

export function mathVariant(source: MappedText, commands: ReadonlyMap<string, string>): MappedText | undefined {
  const { text, map } = source;
  if (source.kind !== 'exact' || source.clipped || !text.includes('$') || !text.includes('\\')) return;
  let open = '', accepted = 0;
  const parts: { start: number; end: number; glyph: string }[] = [];
  for (const match of text.matchAll(/\\(?:[a-zA-Z]+|.)|\${1,2}/gu)) {
    const [value] = match;
    if (value.startsWith('$')) {
      if (!open) open = value;
      else if (open === value) {
        accepted = parts.length;
        open = '';
      }
    } else if (open) {
      const glyph = commands.get(value.slice(1));
      if (glyph) parts.push({ start: match.index!, end: match.index! + value.length, glyph });
    }
  }
  if (!accepted) return;
  let at = 0, out = '';
  const indices: number[] = [];
  const copy = (end: number) => {
    out += text.slice(at, end);
    while (at < end) { indices.push(map?.[at] ?? at); at++; }
  };
  for (let n = 0; n < accepted; n++) {
    const { start, end, glyph } = parts[n]!;
    copy(start);
    for (let u = 0; u < glyph.length; u++) indices.push(map?.[start] ?? start);
    out += glyph;
    at = end;
  }
  copy(text.length);
  indices.push(map?.[text.length] ?? text.length);
  return { ...source, text: out, map: indices, kind: 'math-symbol' };
}
