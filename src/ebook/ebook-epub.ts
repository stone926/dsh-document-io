import { parse, type DefaultTreeAdapterMap } from 'parse5';
import { DocumentError } from '../errors.js';
import type { EbookArchive } from './ebook-archive.js';
import { epubFontLookup, type EbookFontLookup } from './ebook-character-recovery.js';
import type { EpubMediaCatalog } from './ebook-media.js';
import { requireEpubArchivePath, tryResolveEpubArchivePath } from './ebook-paths.js';
import { decodeEbookCss, decodeEbookXml } from './ebook-text-encoding.js';
import { parseEbookXml, xhtmlForHtml, xmlChildren, xmlDescendants, xmlLocalName, type EbookXmlNode } from './ebook-xml.js';
import type { EbookNavigationEntry, EbookSection } from './ebook-parser.js';

type Node = DefaultTreeAdapterMap['node'];
type Element = DefaultTreeAdapterMap['element'];

export interface EpubLimits {
  entries: number;
  expanded: number;
  xml: number;
  depth: number;
  objects: number;
  text: number;
}

export type StylesheetLookupResult = string | { css: string; resolvedHref?: string; uncertainFonts?: boolean } | undefined;

export interface EpubSectionOptions {
  fontLookup?: EbookFontLookup;
  stylesheet?: (href: string, baseHref?: string) => StylesheetLookupResult;
  xhtml?: boolean;
  spineOrdinal?: number;
  supplemental?: true;
  nonlinear?: true;
  linkedFrom?: { href: string; reference: string };
}

export interface EpubBuilder {
  readonly lim: EpubLimits;
  media?: EpubMediaCatalog;
  readonly warnings: Set<string>;
  readonly document: {
    metadata: Record<string, unknown>;
    navigation?: EbookNavigationEntry[];
    sections: EbookSection[];
  };
  section(id: string, href: string, html: string, options?: EpubSectionOptions): EbookSection;
}

export type LoadPackage = (archive: EbookArchive, metadata: Record<string, unknown>) => Promise<EpubMediaCatalog>;

function fail(message: string): never {
  throw new DocumentError('DOCUMENT_CORRUPT', message, { backend: 'node-ebook' });
}

function budget(message: string): never {
  throw new DocumentError('DOCUMENT_TOO_LARGE', message, { backend: 'node-ebook' });
}

const UNSAFE_CONTROLS = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069\ufffe\uffff]/u;
const REMOVE_UNSAFE_CONTROLS = new RegExp(UNSAFE_CONTROLS, 'gu');
const normalized = (text: string) => text.replace(REMOVE_UNSAFE_CONTROLS, '').replace(/\r\n?/g, '\n').replace(/\s+/gu, ' ').trim();
const element = (node: Node): node is Element => 'tagName' in node;
const attr = (node: Element, name: string) => node.attrs.find(item => item.name === name)?.value ?? '';
const nodeChildren = (node: Node): Node[] => 'childNodes' in node ? node.childNodes : [];

function xmlText(node: EbookXmlNode): string {
  return normalized(node.text + node.children.map(xmlText).join(' '));
}

function navNodeText(node: Node): string {
  if ('value' in node && node.nodeName === '#text') return node.value;
  if (element(node) && ['head', 'script', 'style', 'template', 'iframe', 'object', 'embed', 'rt', 'rp', 'rtc'].includes(node.tagName)) return '';
  if (element(node) && ['img', 'image'].includes(node.tagName)) return attr(node, 'alt') || attr(node, 'aria-label');
  return nodeChildren(node).map(navNodeText).join('');
}

const archivePath = (base: string, href: string) => requireEpubArchivePath(base, href);

export async function parseEpub(archive: EbookArchive, builder: EpubBuilder, loadPackage?: LoadPackage): Promise<void> {
  const entryMap = archive.byName;
  const readBytes = (name: string): Buffer => {
    const entry = entryMap.get(name);
    if (!entry) fail(`Missing EPUB resource: ${name}.`);
    if (entry.size > builder.lim.xml) budget('EPUB content entry exceeds its byte budget.');
    return archive.read(entry, builder.lim.xml);
  };
  const read = (name: string): string => {
    const text = decodeEbookXml(readBytes(name), name);
    if (UNSAFE_CONTROLS.test(text)) {
      builder.warnings.add('EBOOK_CONTROL_CHARACTERS_REMOVED: Unsafe control and bidirectional formatting characters were removed from the reading text.');
    }
    return text;
  };
  if (entryMap.has('mimetype')) {
    if (read('mimetype').trim() !== 'application/epub+zip') fail('ZIP mimetype is not EPUB.');
  } else {
    builder.warnings.add('EBOOK_MIMETYPE_MISSING: EPUB mimetype entry is absent; the container/package provide format identification.');
  }
  const container = parseEbookXml(read('META-INF/container.xml'), builder.lim);
  if (xmlLocalName(container) !== 'container') fail('Invalid EPUB container root.');
  const rootfiles = xmlDescendants(container, 'rootfile');
  const rootfile = rootfiles.find(node => node.attrs['media-type'] === 'application/oebps-package+xml') ?? rootfiles[0];
  if (!rootfile?.attrs['full-path']) fail('EPUB package path is missing.');
  const opfPath = archivePath('_container', rootfile.attrs['full-path']);
  const opf = parseEbookXml(read(opfPath), builder.lim);
  if (xmlLocalName(opf) !== 'package') fail('EPUB rootfile is not a package document.');
  const metadata = xmlChildren(opf, 'metadata')[0], manifest = xmlChildren(opf, 'manifest')[0], spine = xmlChildren(opf, 'spine')[0];
  if (!manifest || !spine) fail('EPUB package manifest/spine is missing.');
  const bookMetadata: Record<string, unknown> = { packagePath: opfPath, version: opf.attrs.version ?? '' };
  if (metadata) {
    for (const name of ['title', 'creator', 'language', 'identifier', 'publisher', 'date', 'description', 'subject', 'rights', 'contributor']) {
      const values = xmlChildren(metadata, name).map(xmlText).filter(Boolean);
      if (values.length) bookMetadata[name] = values.length === 1 ? values[0] : values;
    }
    const identifiers = xmlChildren(metadata, 'identifier'), uniqueId = opf.attrs['unique-identifier'];
    const selected = uniqueId ? identifiers.filter(node => node.attrs.id === uniqueId) : [];
    if (selected.length === 1 && !selected[0]!.children.length) bookMetadata.uniqueIdentifier = selected[0]!.text;
    const adobe = identifiers.find(node => !node.children.length && /^urn:uuid:/i.test(node.text.trim()));
    if (adobe) bookMetadata.adobeFontIdentifier = adobe.text.trim();
  }
  builder.document.metadata = bookMetadata;
  const items = new Map<string, EbookXmlNode>();
  for (const item of xmlChildren(manifest, 'item')) {
    if (!item.attrs.id || !item.attrs.href) fail('Invalid EPUB manifest item.');
    const previous = items.get(item.attrs.id);
    if (previous) {
      const keys = Object.keys(item.attrs);
      if (keys.length !== Object.keys(previous.attrs).length || keys.some(key => previous.attrs[key] !== item.attrs[key])
          || item.children.length || previous.children.length || item.text.trim() || previous.text.trim()) {
        fail('Conflicting duplicate EPUB manifest item.');
      }
      builder.warnings.add('EBOOK_DUPLICATE_MANIFEST_ITEM_IGNORED: Identical repeated EPUB manifest items were deduplicated.');
      continue;
    }
    items.set(item.attrs.id, item);
  }
  const fonts = new Set<string>();
  for (const item of items.values()) {
    if (/^(?:font\/|application\/(?:vnd\.ms-opentype|font-|x-font-))/.test(item.attrs['media-type'] ?? '')
      && !/^[a-z][a-z\d+.-]*:|^\//i.test(item.attrs.href!)) {
      fonts.add(archivePath(opfPath, item.attrs.href!));
    }
  }
  if (entryMap.has('META-INF/encryption.xml')) {
    const encrypted = parseEbookXml(read('META-INF/encryption.xml'), builder.lim);
    const data = xmlDescendants(encrypted, 'EncryptedData');
    const methods = xmlDescendants(encrypted, 'EncryptionMethod');
    const refs = xmlDescendants(encrypted, 'CipherReference');
    const fontMethods = new Set(['http://www.idpf.org/2008/embedding', 'http://ns.adobe.com/pdf/enc#RC']);
    if (!data.length || methods.length !== data.length || refs.length !== data.length) {
      throw new DocumentError('DOCUMENT_ENCRYPTED', 'EPUB encrypted content is unsupported.');
    }
    bookMetadata.fontObfuscation = data.map(item => {
      const method = xmlDescendants(item, 'EncryptionMethod'), references = xmlDescendants(item, 'CipherReference');
      if (method.length !== 1 || references.length !== 1 || !fontMethods.has(method[0]!.attrs.Algorithm ?? '')) {
        throw new DocumentError('DOCUMENT_ENCRYPTED', 'EPUB encrypted content is unsupported.');
      }
      const href = archivePath('_container', references[0]!.attrs.URI ?? '');
      if (!fonts.has(href)) throw new DocumentError('DOCUMENT_ENCRYPTED', 'EPUB encrypted content is unsupported.');
      return { href, algorithm: method[0]!.attrs.Algorithm! };
    });
  }
  builder.media = await loadPackage?.(archive, bookMetadata);
  const refs = xmlChildren(spine, 'itemref');
  const stylesheetPaths = new Set(
    [...items.values()].filter(item => item.attrs['media-type'] === 'text/css').map(item => archivePath(opfPath, item.attrs.href!)),
  );
  const stylesheetCache = new Map<string, StylesheetLookupResult>();
  builder.document.navigation = [];
  const ncx = items.get(spine.attrs.toc ?? '') ?? [...items.values()].find(item => item.attrs['media-type'] === 'application/x-dtbncx+xml');
  if (ncx) {
    const sourceHref = archivePath(opfPath, ncx.attrs.href!);
    const navigation = parseEbookXml(read(sourceHref), builder.lim);
    const visit = (node: EbookXmlNode, depth: number) => {
      for (const child of node.children) {
        if (xmlLocalName(child) === 'navPoint') {
          const href = xmlChildren(child, 'content')[0]?.attrs.src, label = xmlChildren(child, 'navLabel')[0];
          if (href) builder.document.navigation!.push({ href, text: label ? xmlText(label) : '', depth: depth + 1, sourceHref });
          visit(child, depth + 1);
        } else visit(child, depth);
      }
    };
    visit(navigation, 0);
  } else {
    const nav = [...items.values()].find(item => (item.attrs.properties ?? '').split(/\s+/).includes('nav'));
    if (nav) {
      const sourceHref = archivePath(opfPath, nav.attrs.href!);
      const tree = parse(xhtmlForHtml(read(sourceHref), builder.lim.objects), { scriptingEnabled: false });
      const pending: { node: Node; depth: number; listDepth: number; toc: boolean }[] = [{ node: tree, depth: 0, listDepth: 0, toc: false }];
      let count = 0;
      while (pending.length) {
        const { node, depth, listDepth, toc } = pending.pop()!;
        if (++count > builder.lim.objects || depth > builder.lim.depth) budget('EPUB navigation exceeds its structure budget.');
        const selected = toc || element(node) && node.tagName === 'nav'
          && (/(?:^|\s)toc(?:\s|$)/.test(attr(node, 'epub:type')) || /(?:^|\s)doc-toc(?:\s|$)/.test(attr(node, 'role')));
        if (selected && element(node) && node.tagName === 'a' && attr(node, 'href')) {
          builder.document.navigation.push({ href: attr(node, 'href'), text: normalized(navNodeText(node)), depth: Math.max(1, listDepth), sourceHref });
        }
        const nextDepth = listDepth + (element(node) && node.tagName === 'ol' ? 1 : 0);
        for (const child of [...nodeChildren(node)].reverse()) pending.push({ node: child, depth: depth + 1, listDepth: nextDepth, toc: selected });
      }
    }
  }
  if (!refs.length) fail('EPUB spine is empty.');
  if (refs.length > builder.lim.entries) budget('EPUB spine section budget exceeded.');
  const htmlTypes = new Set(['application/xhtml+xml', 'text/html']);
  const htmlItems = new Map<string, EbookXmlNode>();
  for (const item of items.values()) {
    if (htmlTypes.has(item.attrs['media-type'] ?? '')) {
      const resolved = tryResolveEpubArchivePath(opfPath, item.attrs.href!);
      if (resolved) htmlItems.set(resolved, item);
    }
  }
  const fontLookup = epubFontLookup(archive, fonts, bookMetadata, builder.lim.text);
  const addHtmlSection = (
    id: string, item: EbookXmlNode, href: string,
    options: { spineOrdinal?: number; supplemental?: true; nonlinear?: true; linkedFrom?: { href: string; reference: string } },
  ) => builder.section(id, href, read(href), {
    ...options, fontLookup, xhtml: item.attrs['media-type'] === 'application/xhtml+xml',
    stylesheet: (reference, baseHref = href) => {
      if (!reference || /^[a-z][a-z\d+.-]*:|^\/|^\\/i.test(reference)) return undefined;
      const path = tryResolveEpubArchivePath(baseHref, reference, { rejectControls: true });
      if (!path || !stylesheetPaths.has(path) || !entryMap.has(path)) return undefined;
      if (!stylesheetCache.has(path)) {
        const decoded = decodeEbookCss(readBytes(path));
        if (decoded.encodingInvalid) {
          builder.warnings.add(`EBOOK_EXPORT_STYLESHEET_ENCODING_INVALID: Stylesheet ${path} contains invalid text encoding; rules were parsed with UTF-8 fallback.`);
        }
        stylesheetCache.set(path, { css: decoded.text, resolvedHref: path, ...(decoded.encodingInvalid ? { uncertainFonts: true } : {}) });
      }
      return stylesheetCache.get(path);
    },
  });
  let firstMissingSpine: string | undefined;
  for (const [index, ref] of refs.entries()) {
    let item = items.get(ref.attrs.idref ?? ''), visited = new Set<string>();
    while (item && !htmlTypes.has(item.attrs['media-type'] ?? '')) {
      if (!item.attrs.fallback || visited.has(item.attrs.id!)) fail('EPUB spine content has no supported HTML fallback.');
      visited.add(item.attrs.id!);
      item = items.get(item.attrs.fallback);
    }
    if (!item) fail('EPUB spine references a missing manifest item.');
    const href = archivePath(opfPath, item.attrs.href!);
    if (!entryMap.has(href)) {
      firstMissingSpine ??= href;
      builder.warnings.add(`EBOOK_SPINE_RESOURCE_MISSING: Spine resource ${href} is missing from the EPUB archive and was skipped.`);
      continue;
    }
    const nonlinear = ref.attrs.linear === 'no';
    addHtmlSection(`spine-${index + 1}:${item.attrs.id}`, item, href, { spineOrdinal: index + 1, ...(nonlinear ? { nonlinear: true } : {}) });
    if (nonlinear) builder.warnings.add('EBOOK_NONLINEAR_SPINE_INCLUDED: Nonlinear spine sections are included in package order.');
  }
  if (!builder.document.sections.length && firstMissingSpine) fail(`Missing EPUB resource: ${firstMissingSpine}.`);
  const loaded = new Set(builder.document.sections.map(section => section.href));
  const pending: { href: string; item: EbookXmlNode; linkedFrom: { href: string; reference: string } }[] = [];
  const follow = (from: string, reference: string) => {
    if (!reference || /^[a-z][a-z\d+.-]*:|^\/|^\\/i.test(reference)) return;
    const href = tryResolveEpubArchivePath(from, reference, { allowEmptyPath: true });
    if (!href) return;
    const item = htmlItems.get(href);
    if (!item || !entryMap.has(href) || loaded.has(href)) return;
    if (refs.length + pending.length >= builder.lim.entries) budget('EPUB linked resource section budget exceeded.');
    loaded.add(href);
    pending.push({ href, item, linkedFrom: { href: from, reference } });
  };
  for (const section of builder.document.sections) {
    for (const link of section.links) if (link.position?.kind !== 'omitted') follow(section.href, link.href);
  }
  for (const entry of builder.document.navigation) follow(entry.sourceHref, entry.href);
  for (let index = 0; index < pending.length; index++) {
    const { href, item, linkedFrom } = pending[index]!;
    const section = addHtmlSection(`linked-${index + 1}:${item.attrs.id}`, item, href, { supplemental: true, linkedFrom });
    for (const link of section.links) if (link.position?.kind !== 'omitted') follow(href, link.href);
  }
  if (pending.length) {
    builder.warnings.add(`EBOOK_LINKED_RESOURCE_INCLUDED: ${pending.length} actually linked manifest HTML resource(s) are included after the original spine, with separate source coordinates.`);
  }
  if (rootfiles.length > 1) builder.warnings.add('EBOOK_MULTIPLE_RENDITIONS: Only the selected package rendition is read.');
}
