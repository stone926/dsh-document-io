import { DocumentError } from '../errors.js';

function fail(message: string, backend = 'node-ebook'): never {
  throw new DocumentError('DOCUMENT_CORRUPT', message, { backend });
}
function budget(message: string, backend = 'node-ebook'): never {
  throw new DocumentError('DOCUMENT_TOO_LARGE', message, { backend });
}

export interface EbookXmlNode {
  name: string;
  attrs: Record<string, string>;
  children: EbookXmlNode[];
  text: string;
}

export interface EbookXmlLimits {
  xml: number;
  objects: number;
  depth: number;
}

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

export function decodeXmlEntities(text: string, backend = 'node-ebook'): string {
  return text.replace(/&([^;\s]+);/g, (_match, name: string) => {
    const named: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
    if (Object.hasOwn(named, name)) return named[name]!;
    const code = /^#x[\da-f]+$/i.test(name) ? Number.parseInt(name.slice(2), 16) : /^#\d+$/.test(name) ? Number(name.slice(1)) : NaN;
    if (!Number.isInteger(code) || code <= 0 || code > 0x10ffff || code >= 0xd800 && code <= 0xdfff) fail('Unsupported or invalid XML entity.', backend);
    return String.fromCodePoint(code);
  });
}

export function parseEbookXml(text: string, lim: EbookXmlLimits, backend = 'node-ebook'): EbookXmlNode {
  if (Buffer.byteLength(text) > lim.xml) budget('EPUB XML exceeds its byte budget.', backend);
  text = prepareEbookMetadataXml(text);
  const root: EbookXmlNode = { name: '#document', attrs: {}, children: [], text: '' }, stack = [root];
  let cursor = 0, count = 0;
  const token = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[[\s\S]*?\]\]>|<[^>]*>|[^<]+/g;
  for (const match of text.matchAll(token)) {
    if (match.index !== cursor) fail('Malformed EPUB XML.', backend);
    cursor += match[0].length;
    const value = match[0], parent = stack[stack.length - 1]!;
    if (value.startsWith('<!--') || value.startsWith('<?')) continue;
    if (value.startsWith('<![CDATA[')) { parent.text += value.slice(9, -3); continue; }
    if (value.startsWith('<!')) fail('EPUB metadata DTDs and declarations are unsupported.', backend);
    if (value.startsWith('</')) {
      const end = /^<\/\s*([\w:.-]+)\s*>$/.exec(value)?.[1];
      if (stack.length === 1 || parent.name !== end) fail('Mismatched EPUB XML element.', backend);
      stack.pop(); continue;
    }
    if (value.startsWith('<')) {
      const start = /^<([\w:.-]+)([\s\S]*?)(\/?)>$/.exec(value);
      if (!start) fail('Malformed EPUB XML element.', backend);
      const attrs: Record<string, string> = Object.create(null), attrText = start[2]!;
      const attr = /\s+([\w:.-]+)\s*=\s*(?:"([^"<]*)"|'([^'<]*)')/g;
      let consumed = 0;
      for (const a of attrText.matchAll(attr)) {
        if (a.index !== consumed || Object.hasOwn(attrs, a[1]!)) fail('Malformed or duplicate EPUB XML attribute.', backend);
        consumed += a[0].length; attrs[a[1]!] = decodeXmlEntities(a[2] ?? a[3] ?? '', backend);
      }
      if (attrText.slice(consumed).trim()) fail('Malformed EPUB XML attributes.', backend);
      const node: EbookXmlNode = { name: start[1]!, attrs, children: [], text: '' };
      if (++count > lim.objects) budget('EPUB XML object budget exceeded.', backend);
      parent.children.push(node);
      if (!start[3]) { stack.push(node); if (stack.length > lim.depth) budget('EPUB XML nesting budget exceeded.', backend); }
    } else { parent.text += decodeXmlEntities(value, backend); }
  }
  if (cursor !== text.length || stack.length !== 1 || root.children.length !== 1 || root.text.trim()) fail('Incomplete EPUB XML document.', backend);
  return root.children[0]!;
}

export function xmlLocalName(node: EbookXmlNode): string | undefined {
  return node.name.split(':').pop();
}

export function xmlChildren(node: EbookXmlNode, name: string): EbookXmlNode[] {
  return node.children.filter(child => xmlLocalName(child) === name);
}

export function xmlDescendants(node: EbookXmlNode, name: string): EbookXmlNode[] {
  const found: EbookXmlNode[] = [];
  const pending = [node];
  while (pending.length) {
    const next = pending.pop()!;
    if (xmlLocalName(next) === name) found.push(next);
    pending.push(...[...next.children].reverse());
  }
  return found;
}

const HTML_VOID_ELEMENTS = new Set(['area', 'base', 'br', 'col', 'embed', 'hr', 'img', 'input', 'link', 'meta', 'param', 'source', 'track', 'wbr']);

/**
 * Expand XHTML self-closing non-void elements (`<script/>`, `<span/>`, `<div/>`)
 * and inline CDATA sections before passing markup to the HTML5 `parse5` parser.
 * When `strict` is false (lenient mode for HTML export of legacy non-XHTML chapters),
 * unterminated tags/comments/CDATA degrade to end-of-string instead of throwing.
 */
export function xhtmlForHtml(text: string, maxTokens: number, strict = true): string {
  const pieces: string[] = [];
  let at = 0, tokens = 0;
  while (at < text.length) {
    const start = text.indexOf('<', at);
    if (start < 0) { pieces.push(text.slice(at)); break; }
    pieces.push(text.slice(at, start));
    let end: number;
    if (text.startsWith('<!--', start)) {
      const close = text.indexOf('-->', start + 4);
      if (close < 0) { if (strict) fail('Incomplete XHTML comment.'); end = text.length; }
      else end = close + 3;
    } else if (text.startsWith('<![CDATA[', start)) {
      const close = text.indexOf(']]>', start + 9);
      if (close < 0) { if (strict) fail('Incomplete XHTML CDATA.'); end = text.length; }
      else end = close + 3;
      const body = text.slice(start + 9, close < 0 ? text.length : close);
      pieces.push(body.replace(/&/g, '&amp;').replace(/</g, '&lt;'));
      at = end;
      continue;
    } else {
      let quote = ''; end = start + 1;
      for (; end < text.length; end++) {
        const char = text[end]!;
        if (quote) { if (char === quote) quote = ''; }
        else if (char === '"' || char === "'") quote = char;
        else if (char === '>') { end++; break; }
      }
      if (strict && text[end - 1] !== '>') fail('Incomplete XHTML tag.');
    }
    if (++tokens > maxTokens) budget('XHTML token budget exceeded.');
    const token = text.slice(start, end);
    if (strict && (/^<!DOCTYPE/i.test(token) && token.includes('[') || /^<!ENTITY/i.test(token))) {
      fail('XHTML entity declarations are unsupported.');
    }
    const empty = /^<([\w:.-]+)([\s\S]*?)\/\s*>$/.exec(token);
    if (empty && !HTML_VOID_ELEMENTS.has(empty[1]!.toLowerCase())) pieces.push(`<${empty[1]}${empty[2]}></${empty[1]}>`);
    else pieces.push(token);
    at = end;
  }
  return pieces.join('');
}
