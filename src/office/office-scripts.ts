import { highlightHtml } from './office-highlights.js';

const scriptMarkup = /<\/?(?:sub|sup|mark)(?=[\s/>])[^<>]*>/gi;
const escape = (value: string) => value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');

// A bare sub/sup pair is reserved for a measured or declared baseline.
// A literal tag in a text run remains visible as source text.
export function scriptText(value: string, tag?: 'sub' | 'sup') {
  return tag ? '<' + tag + '>' + escape(value) + '</' + tag + '>' : value.replace(scriptMarkup, escape);
}

// Restore validated highlight pairs and bare baseline tags after HTML
// escaping. Keep entity sequences inside each run encoded.
export function scriptHtml(escaped: string) {
  return highlightHtml(escaped)
    .replace(/&lt;(sub|sup)&gt;((?:(?!&lt;|[<>\n]).)*)&lt;\/\1&gt;/gu,
      (_, tag: string, value: string) => '<' + tag + '>' + value.replace(/&amp;(amp|lt|gt);/gu, '&$1;') + '</' + tag + '>')
    .replace(/&amp;lt;(\/?(?:sup|sub|mark))&amp;gt;/gu, '&lt;$1&gt;');
}
