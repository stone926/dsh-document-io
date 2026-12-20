import { highlightHtml } from './office-highlights.js';

const scriptMarkup = /<\/?(?:sub|sup|mark)(?=[\s/>])[^<>]*>/gi;
const escape = (value: string) => value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');

// A bare sub/sup pair is reserved for a measured or declared baseline.
// A literal tag in a text run remains visible as source text.
export function scriptText(value: string, tag?: 'sub' | 'sup') {
  return tag ? '<' + tag + '>' + escape(value) + '</' + tag + '>' : value.replace(scriptMarkup, escape);
}

// Only characters with an exact compatibility decomposition qualify.
// A mixed or extended index keeps the original semantic tags as a unit.
const glyphs = (characters: string) => new Map(Array.from(characters, c => [c.normalize('NFKC'), c]));
const sub = glyphs('₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎ₐₑₕᵢⱼₖₗₘₙₒₚᵣₛₜᵤᵥₓ');
const sup = glyphs('⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁱⁿᵀ');
const scripts = new Map([...sub.values()].map(glyph => [glyph, '_']));
for (const glyph of sup.values()) scripts.set(glyph, '^');
export function scriptOperator(glyph: string) { return scripts.get(glyph); }

export function compactScripts(text: string) {
  if (!text.includes('<su') || text.length > 65536) return text;
  let count = 0, valid = true;
  const short = text.replace(/<(sup|sub)>([^<>\n]*)<\/\1>/gu, (whole, tag, value: string, start: number) => {
    count++;
    const core = value.trim(), table = tag === 'sup' ? sup : sub;
    if (!start || !/[\p{L}\d)）\]]/u.test(text[start - 1]!) || !core || core.length > 8) valid = false;
    const encoded = Array.from(core, c => table.get(c) ?? '').join('');
    if (encoded.normalize('NFKC') !== core) valid = false;
    return valid ? value.replace(core, encoded) : whole;
  });
  return valid && count >= 2 && !short.includes('<su') ? short : text;
}

// Restore validated highlight pairs and bare baseline tags after HTML
// escaping. Keep entity sequences inside each run encoded.
export function scriptHtml(escaped: string) {
  return highlightHtml(escaped)
    .replace(/&lt;(sub|sup)&gt;((?:(?!&lt;|[<>\n]).)*)&lt;\/\1&gt;/gu,
      (_, tag: string, value: string) => '<' + tag + '>' + value.replace(/&amp;(amp|lt|gt);/gu, '&$1;') + '</' + tag + '>')
    .replace(/&amp;lt;(\/?(?:sup|sub|mark))&amp;gt;/gu, '&lt;$1&gt;');
}
