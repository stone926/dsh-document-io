const scriptMarkup = /<\/?(?:sub|sup)(?=[\s/>])[^<>]*>/gi;
const escape = (value: string) => value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');

// A bare sub/sup pair is reserved for a measured or declared baseline.
// A literal tag in a text run remains visible as source text.
export function scriptText(value: string, tag?: 'sub' | 'sup') {
  return tag ? '<' + tag + '>' + escape(value) + '</' + tag + '>' : value.replace(scriptMarkup, escape);
}

// Applied after HTML escaping. Only the two generated, attribute-free
// tags may be restored. Keep entity sequences inside each run encoded.
export function scriptHtml(escaped: string) {
  return escaped
    .replace(/&lt;(sub|sup)&gt;((?:(?!&lt;|[<>\n]).)*)&lt;\/\1&gt;/gu,
      (_, tag: string, value: string) => '<' + tag + '>' + value.replace(/&amp;(amp|lt|gt);/gu, '&$1;') + '</' + tag + '>')
    .replace(/&amp;lt;(\/?(?:sup|sub))&amp;gt;/gu, '&lt;$1&gt;');
}
