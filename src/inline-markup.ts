// Reading syntax shared by PDF projection, portable Markdown and search.
// Only the generated color declaration is admitted as an inline CSS style.
export const PDF_RED_LINE = '[red] ';
export const CONTINUATION_PREFIX = '[continued] ';

export const PDF_STYLE_TOKENS = {
  underDot: ['<span data-emphasis="underDot">', '</span>'],
  underline: ['<u>', '</u>'],
  bold: ['<strong>', '</strong>'],
  super: ['^{', '}'],
  sub: ['_{', '}'],
  parentheses: ['(', ')'],
  red: ['<span style="color:red">', '</span>'],
  unverified: ['<span data-pdf-encoding="unverified">', '</span>'],
} as const;

const pdfTags = [...new Set(Object.values(PDF_STYLE_TOKENS).flat().filter(token => token.startsWith('<')))].join('|');
export const RESERVED_PDF_INLINE = new RegExp(pdfTags + String.raw`|<span>|\[(?:blank|graphic|red)\]`, 'giu');
const decoration = /<(?:\/?(?:sub|sup|strong|em|i|u|s|mark)|(?:s|u) data-style="[^"<>]+"|mark data-highlight="[^"<>]+"|span data-(?:emphasis|color)="[^"<>]+")>/u;
export const INLINE_TAG_SOURCE = pdfTags + '|' + decoration.source;
