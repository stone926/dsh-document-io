import { latexSymbolCommand, naryCommand } from '../office/office-math-latex.js';
import { scriptOperator } from '../office/office-scripts.js';
import type { MappedText } from './search-projection.js';

// Expand only glyphs requested by the literal query.
export function mathQuery(pattern: string) {
  const commands = new Map<string, string>();
  for (const glyph of pattern) {
    const name = latexSymbolCommand(glyph);
    if (name) commands.set(name, glyph);
    const large = naryCommand(glyph);
    if (large && !commands.has(large)) commands.set(large, glyph);
    if (glyph === '→') commands.set('rightarrow', glyph);
  }
  const script = /[\p{L}\p{N})\]]([_^])(\{?)[−+-]?[\p{L}\p{N}]/u.exec(pattern);
  return commands.size || script ? { commands, script: !!script, braces: !!script?.[2], hyphen: /[_^]\{?-/u.test(pattern) } : undefined;
}

export type MathQuery = NonNullable<ReturnType<typeof mathQuery>>;

export function mathVariant(source: MappedText, { commands, script, braces, hyphen }: MathQuery,
  context?: { before: string; after: string }): MappedText | undefined {
  const { text, map } = source;
  if (source.kind !== 'exact' || source.clipped) return;
  const full = context ? context.before + text + context.after : text;
  const formulas = commands.size && full.includes('$') && text.includes('\\');
  if (!formulas && !script) return;
  let open = '', accepted = 0;
  const parts: { start: number; end: number; glyph: string }[] = [];
  if (formulas) for (const match of full.matchAll(/\\(?:[a-zA-Z]+|.)|\${1,2}/gu)) {
    const [value] = match;
    if (value.startsWith('$')) {
      if (!open) open = value;
      else if (open === value) {
        accepted = parts.length;
        open = '';
      }
    } else if (open) {
      const glyph = commands.get(value.slice(1));
      const start = match.index! - (context?.before.length ?? 0);
      if (glyph && start >= 0 && start + value.length <= text.length) parts.push({ start, end: start + value.length, glyph });
    }
  }
  parts.length = accepted;
  if (script) {
    for (let i = 0; i < text.length; i++) {
      const operator = scriptOperator(text[i]!);
      if (!operator) continue;
      const start = i;
      while (i + 1 < text.length && scriptOperator(text[i + 1]!) === operator) i++;
      const value = text.slice(start, i + 1).normalize('NFKC');
      const plain = hyphen ? value.replaceAll('−', '-') : value;
      parts.push({ start, end: i + 1, glyph: operator + (braces ? '{' + plain + '}' : plain) });
    }
    if (parts.length > accepted && accepted) parts.sort((a, b) => a.start - b.start);
    accepted = parts.length;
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
