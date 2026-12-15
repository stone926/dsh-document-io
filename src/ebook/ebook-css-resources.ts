import { posix } from 'node:path';
import { positiveConfigValue } from '../config.js';
import type { EbookSection } from './ebook-parser.js';
import { DocumentError } from '../errors.js';
import type { DocumentConfig } from '../service-types.js';

export interface EbookCssReference { source: string; href: string; section: number }
interface CssTarget { source: string; kind: 'resource' | 'import'; urlSyntax: boolean }
const MAX_SHEET_BYTES = 16 << 20, MAX_TOTAL_BYTES = 64 << 20, MAX_REFERENCES = Number.MAX_SAFE_INTEGER, MAX_IMPORT_DEPTH = 32;
type CssBudgetConfig = Partial<Pick<DocumentConfig, 'maxUncompressedBytes' | 'maxArtifactBytes' | 'maxNestingDepth'>> & {
  maxXmlBytes?: number;
  maxXmlNodes?: number;
};
const asciiWhitespace = (value: string | undefined) => value !== undefined && /^[\t\n\f\r ]$/.test(value);
const trimAscii = (value: string) => value.replace(/^[\t\n\f\r ]+|[\t\n\f\r ]+$/g, '');
function budget(message: string): never { throw new DocumentError('DOCUMENT_TOO_LARGE', message, { backend: 'node-ebook-css' }); }

function escape(css: string, at: number): { value: string; end: number; newline?: boolean } | undefined {
  if (at + 1 >= css.length) return undefined;
  const next = css[at + 1]!;
  if (/^[\da-f]$/i.test(next)) {
    let end = at + 2;
    while (end < css.length && end < at + 7 && /^[\da-f]$/i.test(css[end]!)) end++;
    const code = Number.parseInt(css.slice(at + 1, end), 16);
    if (asciiWhitespace(css[end])) end += css[end] === '\r' && css[end + 1] === '\n' ? 2 : 1;
    return { value: String.fromCodePoint(code && code <= 0x10ffff && !(code >= 0xd800 && code <= 0xdfff) ? code : 0xfffd), end };
  }
  if (next === '\r' || next === '\n' || next === '\f') return { value: '', end: at + (next === '\r' && css[at + 2] === '\n' ? 3 : 2), newline: true };
  const code = css.codePointAt(at + 1)!;
  return { value: String.fromCodePoint(code), end: at + (code > 0xffff ? 3 : 2) };
}
function name(css: string, at: number) {
  let end = at, segment = at; const chunks: string[] = [];
  while (end < css.length) {
    const char = css[end]!;
    if (/[\w-]/.test(char) || char.charCodeAt(0) >= 0x80) end++;
    else if (char === '\\') {
      const escaped = escape(css, end); if (!escaped || escaped.newline) break;
      if (chunks.length >= MAX_REFERENCES * 2) budget('Electronic book CSS token escape count exceeds its budget.');
      chunks.push(css.slice(segment, end), escaped.value); end = escaped.end; segment = end;
    } else break;
  }
  return end > at ? { value: chunks.length ? chunks.concat(css.slice(segment, end)).join('') : css.slice(at, end), end } : undefined;
}
function quoted(css: string, at: number, capture = true) {
  const quote = css[at]!; let end = at + 1, segment = end; const chunks: string[] = [];
  const value = (stop: number) => !capture ? '' : chunks.length ? chunks.concat(css.slice(segment, stop)).join('') : css.slice(at + 1, stop);
  while (end < css.length) {
    const char = css[end]!;
    if (char === quote) return { value: value(end), end: end + 1, valid: true };
    if (char === '\r' || char === '\n' || char === '\f') return { value: value(end), end: end + 1, valid: false };
    if (char === '\\') {
      const escaped = escape(css, end); if (!escaped) break;
      if (capture) {
        if (chunks.length >= MAX_REFERENCES * 2) budget('Electronic book CSS token escape count exceeds its budget.');
        chunks.push(css.slice(segment, end), escaped.value);
      }
      end = escaped.end; segment = end;
    } else end++;
  }
  return { value: value(css.length), end: css.length, valid: false };
}
function trivia(css: string, start: number) {
  let at = start;
  while (at < css.length) {
    if (asciiWhitespace(css[at])) at++;
    else if (css.startsWith('/*', at)) { const end = css.indexOf('*/', at + 2); at = end < 0 ? css.length : end + 2; }
    else break;
  }
  return at;
}
function url(css: string, open: number): { source: string; end: number; valid: boolean } {
  let at = open + 1; while (asciiWhitespace(css[at])) at++;
  if (css[at] === '"' || css[at] === "'") {
    const string = quoted(css, at), end = trivia(css, string.end);
    return { source: string.value, end: css[end] === ')' ? end + 1 : end, valid: string.valid && css[end] === ')' };
  }
  let valid = true, segment = at; const chunks: string[] = [];
  const source = (end: number) => chunks.length ? chunks.concat(css.slice(segment, end)).join('') : css.slice(segment, end);
  while (at < css.length) {
    const char = css[at]!;
    if (char === ')') return { source: source(at), end: at + 1, valid };
    if (asciiWhitespace(char)) {
      const before = at;
      while (asciiWhitespace(css[at])) at++;
      if (css[at] === ')') return { source: source(before), end: at + 1, valid };
      valid = false; continue;
    }
    if (char === '\\') {
      const escaped = escape(css, at);
      if (!escaped) return { source: source(at), end: css.length, valid: false };
      if (escaped.newline) valid = false;
      if (chunks.length >= MAX_REFERENCES * 2) budget('Electronic book CSS token escape count exceeds its budget.');
      chunks.push(css.slice(segment, at), escaped.value); at = escaped.end; segment = at; continue;
    }
    if (char === '"' || char === "'" || char === '(' || /[\u0000-\u0008\u000b\u000e-\u001f\u007f]/u.test(char)) valid = false;
    at++;
  }
  return { source: source(css.length), end: css.length, valid: false };
}
function importEnd(css: string, start: number) {
  let at = start, depth = 0;
  while (at < css.length) {
    if (css.startsWith('/*', at)) { at = trivia(css, at); continue; }
    const char = css[at]!;
    if (char === '"' || char === "'") { at = quoted(css, at, false).end; continue; }
    if (char === '\\') { at = escape(css, at)?.end ?? css.length; continue; }
    if (char === '(' || char === '[') depth++;
    else if (char === ')' || char === ']') depth = Math.max(0, depth - 1);
    else if (char === ';' && !depth) return at + 1;
    else if (char === '}' && !depth) return at;
    at++;
  }
  return at;
}
function targets(css: string, maxSheetBytes = MAX_SHEET_BYTES, maxReferences = MAX_REFERENCES): CssTarget[] {
  if (Buffer.byteLength(css) > maxSheetBytes) budget('Electronic book CSS exceeds its per-stylesheet byte budget.');
  const result: CssTarget[] = []; let at = 0;
  const push = (target: CssTarget) => { if (result.length >= maxReferences) budget('Electronic book CSS URL count exceeds its budget.'); result.push(target); };
  while (at < css.length) {
    if (css.startsWith('/*', at)) { at = trivia(css, at); continue; }
    if (css[at] === '"' || css[at] === "'") { at = quoted(css, at, false).end; continue; }
    if (css[at] === '@') {
      const rule = name(css, at + 1);
      if (rule?.value.toLowerCase() === 'import') {
        const start = trivia(css, rule.end); let end = start;
        if (css[start] === '"' || css[start] === "'") {
          const string = quoted(css, start); end = string.end;
          if (string.valid) push({ source: string.value, kind: 'import', urlSyntax: false });
        } else {
          const functionName = name(css, start);
          if (functionName?.value.toLowerCase() === 'url' && css[functionName.end] === '(') {
            const value = url(css, functionName.end); end = value.end;
            if (value.valid) push({ source: value.source, kind: 'import', urlSyntax: true });
          }
        }
        at = importEnd(css, end); continue;
      }
    }
    const token = name(css, at);
    if (token) {
      if (token.value.toLowerCase() === 'url' && css[token.end] === '(') {
        const value = url(css, token.end); if (value.valid) push({ source: value.source, kind: 'resource', urlSyntax: true });
        at = value.end; continue;
      }
      at = token.end;
    } else at++;
  }
  return result;
}

export function ebookCssUrls(css: string, config?: CssBudgetConfig): string[] {
  const maxSheetBytes = positiveConfigValue(config?.maxXmlBytes ?? config?.maxUncompressedBytes, MAX_SHEET_BYTES);
  const maxReferences = positiveConfigValue(config?.maxXmlNodes, MAX_REFERENCES);
  return targets(css, maxSheetBytes, maxReferences).filter(value => value.urlSyntax).map(value => value.source);
}

function packagePath(base: string, reference: string): string | undefined {
  const source = trimAscii(reference);
  if (!source || source.startsWith('#') || /[\\\u0000-\u001f\u007f]/u.test(source) || /^[a-z][a-z\d+.-]*:|^\//i.test(source) || /^kindle:/i.test(base)) return undefined;
  let decoded: string;
  try { decoded = decodeURIComponent(source.split('#')[0]!.split('?')[0]!); } catch { return undefined; }
  if (!decoded || /[\\\u0000-\u001f\u007f]/u.test(decoded) || /^[a-z][a-z\d+.-]*:|^\//i.test(decoded)) return undefined;
  const path = posix.normalize(posix.join(posix.dirname(base), decoded));
  return path === '..' || path.startsWith('../') ? undefined : path;
}
function opaque(source: string) { return /^(?:kindle:|data:)/i.test(source) && !/[\\\u0000-\u001f\u007f]/u.test(source); }

type CssSection = Pick<EbookSection, 'order' | 'href' | 'stylesheets'> & {
  styledContent?: { attributes: { style?: string } }[];
};

// Capture only the fields required after package CSS and fonts become available.
// Keep first-occurrence order for attribute styles and document order for posters.
export class EbookAssetInputs {
  readonly sections: CssSection[] = [];
  readonly posters: Record<string, unknown>[] = [];

  add(section: EbookSection) {
    const { order, href, stylesheets } = section;
    let inline: Set<string> | undefined;
    for (const node of section.styledContent ?? []) {
      if (node.attributes.style) (inline ??= new Set()).add(node.attributes.style);
      if (node.tag === 'video' && node.attributes.poster) {
        this.posters.push({ source: node.attributes.poster, href, section: order, kind: 'img', usage: 'poster',
          alt: 'Video poster', ...(node.blockId ? { blockId: node.blockId } : {}) });
      }
    }
    if (stylesheets?.length || inline) this.sections.push({ order, href, stylesheets,
      ...(inline && { styledContent: Array.from(inline, style => ({ attributes: { style } })) }) });
  }
}

export function collectEbookCssReferences(document: { sections: readonly CssSection[] }, packageStyles: Map<string, string> = new Map(), config?: CssBudgetConfig): EbookCssReference[] {
  const maxSheetBytes = positiveConfigValue(config?.maxXmlBytes ?? config?.maxUncompressedBytes, MAX_SHEET_BYTES);
  const maxTotalBytes = positiveConfigValue(config?.maxArtifactBytes, MAX_TOTAL_BYTES);
  const maxReferences = positiveConfigValue(config?.maxXmlNodes, MAX_REFERENCES);
  const maxImportDepth = positiveConfigValue(config?.maxNestingDepth, MAX_IMPORT_DEPTH);
  const found = new Map<string, EbookCssReference>(), parsed = new Map<string, CssTarget[]>(), visited = new Map<string, Set<string>>();
  let totalBytes = 0, visits = 0;
  const add = (value: string, href: string, section: number) => {
    const source = trimAscii(value);
    if (!source || source.startsWith('#') || !opaque(source) && packagePath(href, source) === undefined) return;
    const key = JSON.stringify([href, source]);
    if (!found.has(key)) { if (found.size >= maxReferences) budget('Electronic book CSS resource count exceeds its budget.'); found.set(key, { source, href, section }); }
  };
  const visit = (href: string, css: string, section: number, depth: number, identity = href) => {
    const sources = visited.get(identity);
    if (sources?.has(css)) return;
    if (depth > maxImportDepth) budget('Electronic book CSS import depth exceeds its budget.');
    if (++visits > maxReferences) budget('Electronic book CSS source count exceeds its budget.');
    if (sources) sources.add(css); else visited.set(identity, new Set([css]));
    let values = parsed.get(css);
    if (!values) {
      totalBytes += Buffer.byteLength(css);
      if (totalBytes > maxTotalBytes) budget('Electronic book CSS sources exceed their aggregate byte budget.');
      values = targets(css, maxSheetBytes, maxReferences); parsed.set(css, values);
    }
    for (const target of values) {
      if (target.kind === 'resource') add(target.source, href, section);
      else {
        const source = trimAscii(target.source), imported = /^kindle:/i.test(source) && opaque(source) ? source : packagePath(href, source);
        const content = imported === undefined ? undefined : packageStyles.get(imported);
        if (typeof content === 'string') visit(imported!, content, section, depth + 1);
      }
    }
  };
  for (const section of document.sections) {
    for (const sheet of section.stylesheets ?? []) {
      const source = trimAscii(sheet.href), inline = source.startsWith(`${section.href}#`);
      const href = inline ? section.href : /^kindle:/i.test(source) && opaque(source) ? source : packagePath(section.href, source);
      if (href !== undefined) visit(href, inline ? sheet.source : packageStyles.get(href) ?? sheet.source, section.order, 0, inline ? source : href);
    }
    for (const node of section.styledContent ?? []) if (node.attributes.style) visit(section.href, node.attributes.style, section.order, 0, `${section.href}#attribute-styles`);
  }
  return [...found.values()];
}
