import { colorLabel, textColorRgb } from '../inline-markup.js';

export interface TextHighlight { start: number; end: number; rgb: string }

function highlightName(rgb: string) {
  const label = colorLabel(rgb);
  return label.startsWith('color ') ? rgb : label;
}

export function highlightTag(name: string) {
  return name === 'yellow' ? '<mark>' : `<mark data-highlight="${name}">`;
}

// Values and offsets refer to the same, undecorated reading. Keep tables
// and paragraph evidence usable for matching, CSV and locating text.
export function highlighted(text: string, marks?: readonly TextHighlight[], encode?: (s: string) => string) {
  if (!marks?.length) return encode ? encode(text) : text;
  const chunks: string[] = [];
  const slice = (start: number, end?: number) => encode ? encode(text.slice(start, end)) : text.slice(start, end);
  let at = 0;
  for (const { start, end, rgb } of marks) {
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < at || end <= start || end > text.length
      || !/^#[0-9A-F]{6}$/u.test(rgb)) return slice(0);
    const tag = encode ? `<mark style="background-color:${rgb}">` : highlightTag(highlightName(rgb));
    chunks.push(slice(at, start), tag, slice(start, end), '</mark>');
    at = end;
  }
  return chunks.join('') + slice(at);
}

export const slideInlineTokens = /<\/?(?:sub|sup|mark)>|<mark data-highlight="(?:[a-z]+|#[0-9A-F]{6})">|&(?:amp|lt|gt);/gu;

// Do not pass arbitrary attributes through the HTML renderer.
export function highlightHtml(escaped: string) {
  return escaped.replace(/&lt;mark(?: data-highlight=&quot;([a-z]+|#[0-9A-F]{6})&quot;)?&gt;((?:(?!&lt;mark\b|&lt;\/mark&gt;)[^<>])*)&lt;\/mark&gt;/gu,
    (full, name: string | undefined, value: string) => {
      const rgb = name ? name.startsWith('#') ? name : textColorRgb.get(name) : '#FFFF00';
      return rgb ? `<mark style="background-color:${rgb}">${value}</mark>` : full;
    });
}
