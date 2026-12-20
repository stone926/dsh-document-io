// Reading syntax shared by document projection, portable Markdown and search.
// Only the generated color declaration is admitted as an inline CSS style.
export const CONTINUATION_PREFIX = '[continued] ';
export const CELL_FLOW_LABEL = /^\[cell r\d+c\d+(?::r\d+c\d+)?(?: th(?: [a-z]+)?)?\] /u;

// Only exact RGB primaries get short names. Other shades retain the
// original value, including distinctions used in review and answer keys.
const colors = new Map([['#FF0000', 'red'], ['#0000FF', 'blue'], ['#00FF00', 'lime'],
  ['#008000', 'green'], ['#00FFFF', 'cyan'], ['#FFFF00', 'yellow'], ['#FF00FF', 'magenta']]);
export function colorLabel(value: string, table = false) {
  const name = colors.get(value);
  if (table) return name ? name + ' text' : 'text ' + value;
  return name ?? 'color ' + value;
}
export const textColorRgb = new Map(Array.from(colors, ([rgb, name]) => [name, rgb]));
export const RED_LINE = '[' + colorLabel('#FF0000') + '] ';
export const TEXT_COLOR_SOURCE = String.raw`\[(?:${[...colors.values()].join('|')}|color #[a-f0-9]{6})\]`;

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
