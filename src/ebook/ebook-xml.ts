import { DocumentError } from '../errors.js';

function fail(message: string): never { throw new DocumentError('DOCUMENT_CORRUPT', message, { backend: 'node-ebook' }); }

export function prepareEbookMetadataXml(text: string): string {
  let at = 0, seenRoot = false, seenDoctype = false;
  const removed: { start: number; end: number }[] = [];
  while ((at = text.indexOf('<', at)) >= 0) {
    let terminator: string | undefined;
    if (text.startsWith('<!--', at)) terminator = '-->';
    else if (text.startsWith('<?', at)) terminator = '?>';
    else if (text.startsWith('<![CDATA[', at)) terminator = ']]>';
    if (terminator) {
      const end = text.indexOf(terminator, at + 2);
      if (end < 0) fail('Unterminated EPUB XML comment, processing instruction or CDATA.');
      at = end + terminator.length; continue;
    }
    if (text.startsWith('<!ENTITY', at)) fail('EPUB XML entity declarations are unsupported.');
    if (!text.startsWith('<!DOCTYPE', at)) {
      if (!text.startsWith('<!', at) && !text.startsWith('</', at)) seenRoot = true;
      at++; continue;
    }
    if (seenRoot || seenDoctype) fail('EPUB XML DOCTYPE must occur once in the prolog.');
    let quote = '', end = at + 9;
    for (; end < text.length; end++) {
      const value = text[end]!;
      if (quote) { if (value === quote) quote = ''; continue; }
      if (value === '"' || value === "'") { quote = value; continue; }
      if (value === '[' || value === '<') fail('EPUB XML internal subsets and entity declarations are unsupported.');
      if (value === '>') break;
    }
    if (end === text.length || quote) fail('Unterminated EPUB XML DOCTYPE.');
    const declaration = text.slice(at, end + 1);
    const literal = String.raw`(?:"[^"<>]*"|'[^'<>]*')`;
    const grammar = new RegExp(String.raw`^<!DOCTYPE\s+[A-Za-z_][\w:.-]*(?:\s+(?:SYSTEM\s+${literal}|PUBLIC\s+${literal}\s+${literal}))?\s*>$`);
    if (!grammar.test(declaration)) fail('Malformed or unsupported EPUB XML DOCTYPE.');
    removed.push({ start: at, end: end + 1 }); seenDoctype = true; at = end + 1;
  }
  for (const range of removed.reverse()) text = text.slice(0, range.start) + text.slice(range.start, range.end).replace(/[^\r\n]/g, ' ') + text.slice(range.end);
  return text;
}
