import { createHash } from 'node:crypto';
import { posix } from 'node:path';
import { parse, parseFragment, serialize, type DefaultTreeAdapterMap } from 'parse5';
import { bindEbookCharacterRecords, projectCharacterSlice } from './ebook-character-recovery.js';
import { xhtmlForHtml, resolveEbookTarget, type EbookDocument, type EbookNavigationEntry, type EbookSection } from './ebook-parser.js';
import type { EbookImageAsset, EbookImageManifest } from './ebook-images.js';
import { ebookImageType, normalizeEbookImage } from './ebook-images.js';
import { DEFAULT_CONFIG, positiveConfigValue } from './config.js';
import { aborted, DocumentError } from './errors.js';
import { setImmediate as nextTurn } from 'node:timers/promises';
import { collectEbookCssReferences } from './ebook-css-resources.js';
import { ebookMediaType } from './ebook-media.js';
import type { DocumentConfig } from './service-types.js';

type Node = DefaultTreeAdapterMap['node'];
type Element = DefaultTreeAdapterMap['element'];
export interface EbookExportIssue { code: string; section: number; sections?: number[]; source: string; message: string }
export interface EbookHtmlExport {
  main: 'index.html';
  files: { name: string; bytes: Buffer }[];
  assetFiles: { name: string; bytes: Buffer }[];
  issues: EbookExportIssue[];
  chaptersEvidence: Record<string, unknown>;
}
interface ContentsItem { entry: EbookNavigationEntry; children: ContentsItem[] }
function contentsTree(entries: readonly EbookNavigationEntry[]): ContentsItem[] {
  const roots: ContentsItem[] = [];
  const ancestors: ContentsItem[] = [];
  for (const entry of entries) {
    while (ancestors.length && ancestors.at(-1)!.entry.depth >= entry.depth) ancestors.pop();
    const item = { entry, children: [] };
    (ancestors.at(-1)?.children ?? roots).push(item);
    ancestors.push(item);
  }
  return roots;
}
type ExportConfig = Pick<DocumentConfig, 'maxArtifactBytes' | 'maxXmlBytes' | 'maxArchiveEntries'> & Partial<Pick<DocumentConfig, 'maxImageBytes' | 'maxImagePixels' | 'maxImageDimension'>>;
const digest = (bytes: Uint8Array | string) => createHash('sha256').update(bytes).digest('hex');
const escape = (value: string) => value.replace(/[&<>"']/g, char => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[char]!);
const attr = (node: Element, name: string) => node.attrs.find(item => item.name === name)?.value ?? '';
const children = (node: Node): Node[] => 'childNodes' in node ? node.childNodes : [];
const browserRaster = new Set(['png', 'jpg', 'gif', 'webp', 'bmp']);
function set(node: Element, name: string, value: string) { const found = node.attrs.find(item => item.name === name); if (found) found.value = value; else node.attrs.push({ name, value }); }
function remove(node: Node) { if ('parentNode' in node && node.parentNode && 'childNodes' in node.parentNode) node.parentNode.childNodes = node.parentNode.childNodes.filter(child => child !== node); }
function limit(message: string): never { throw new DocumentError('DOCUMENT_TOO_LARGE', message, { backend: 'node-ebook-export' }); }
const csp = "default-src 'none'; img-src 'self' data:; style-src 'unsafe-inline'; font-src 'self'; media-src 'self'; script-src 'none'; connect-src 'none'; frame-src 'none'; object-src 'none'; base-uri 'none'; form-action 'none'";
function htmlSource(source: string) {
  const voids = new Set(['area', 'base', 'br', 'col', 'embed', 'hr', 'img', 'input', 'link', 'meta', 'param', 'source', 'track', 'wbr']);
  let output = '', at = 0;
  while (at < source.length) {
    const start = source.indexOf('<', at); if (start < 0) { output += source.slice(at); break; }
    output += source.slice(at, start); let end = start + 1, quote = '';
    if (source.startsWith('<!--', start)) { const close = source.indexOf('-->', start + 4); end = close < 0 ? source.length : close + 3; }
    else if (source.startsWith('<![CDATA[', start)) {
      const close = source.indexOf(']]>', start + 9); end = close < 0 ? source.length : close + 3;
      output += escape(source.slice(start + 9, close < 0 ? source.length : close)); at = end; continue;
    } else for (; end < source.length; end++) { const char = source[end]!; if (quote) { if (char === quote) quote = ''; } else if (char === '"' || char === "'") quote = char; else if (char === '>') { end++; break; } }
    const token = source.slice(start, end), empty = /^<([\w:.-]+)([\s\S]*?)\/\s*>$/.exec(token);
    output += empty && !voids.has(empty[1]!.toLowerCase()) ? `<${empty[1]}${empty[2]}></${empty[1]}>` : token; at = end;
  }
  return output;
}
function sourcePath(base: string, source: string): string | undefined {
  source = source.replace(/^[\t\n\f\r ]+|[\t\n\f\r ]+$/g, '');
  if (/^[a-z][\da-z+.-]*:|^[\/\\]/i.test(source) || source.includes('\\')) return;
  let decoded: string;
  try { decoded = decodeURIComponent(source.split(/[?#]/)[0]!); } catch { return; }
  if (/^[a-z][\da-z+.-]*:|^[\/\\]/i.test(decoded) || /[\0\\]/.test(decoded)) return;
  const value = decoded ? posix.normalize(posix.join(posix.dirname(base.split('#')[0]!), decoded)) : base.split('#')[0]!;
  return value === '..' || value.startsWith('../') ? undefined : value;
}
function resourceKey(base: string, source: string): string | undefined {
  source = source.replace(/^[\t\n\f\r ]+|[\t\n\f\r ]+$/g, '');
  if (/^kindle:(?:embed|flow):[0-9a-v]+(?:\?[^#\s]*)?$/i.test(source)) return source.toLowerCase();
  return sourcePath(base, source);
}
const storedResourceKey = (source: string) => /^kindle:(?:embed|flow):/i.test(source) ? source.toLowerCase() : source;
function cssUnescape(value: string) { return value.replace(/\\([\da-f]{1,6})\s?|\\([^\r\n\f])/gi, (_all, hex: string | undefined, char: string | undefined) => hex ? String.fromCodePoint(Math.min(Number.parseInt(hex, 16) || 0xfffd, 0x10ffff)) : char ?? ''); }
function sectionHtml(section: EbookSection) {
  if (section.characterRecovery?.length) return section.xhtml ? xhtmlForHtml(section.sourceHtml!, 100_000) : section.sourceHtml!;
  return section.sourcePositions ? section.sourceHtml! : htmlSource(section.sourceHtml!);
}

export async function buildEbookHtmlExport(raw: EbookDocument, manifest: EbookImageManifest | undefined, artifacts: Record<string, Buffer>, config: ExportConfig, options: { signal?: AbortSignal; renderImage?: (bytes: Buffer, dependencies: Record<string, Buffer>) => Promise<Buffer> } = {}): Promise<EbookHtmlExport> {
  aborted(options.signal);
  const maxBytes = positiveConfigValue(config.maxArtifactBytes, DEFAULT_CONFIG.maxArtifactBytes);
  const maxXml = positiveConfigValue(config.maxXmlBytes, DEFAULT_CONFIG.maxXmlBytes);
  const maxCount = positiveConfigValue(config.maxArchiveEntries, DEFAULT_CONFIG.maxArchiveEntries);
  if (raw.sections.length > maxCount) limit('Electronic book export section count exceeds its budget.');
  const result: EbookHtmlExport = { main: 'index.html', files: [], assetFiles: [], issues: [], chaptersEvidence: {} };
  const emitted = new Map<string, string>();
  const emittedAssets = new Map<string, string>();
  let total = 0;
  const add = (name: string, bytes: Buffer) => {
    if (emitted.has(name)) return;
    total += bytes.length;
    if (total > maxBytes || result.files.length + result.assetFiles.length >= maxCount) limit('Electronic book export files exceed their byte/count budget.');
    emitted.set(name, digest(bytes)); result.files.push({ name, bytes });
  };
  const addAsset = (name: string, bytes: Buffer) => {
    if (emittedAssets.has(name)) return;
    total += bytes.length;
    if (total > maxBytes || result.files.length + result.assetFiles.length >= maxCount) limit('Electronic book export files exceed their byte/count budget.');
    emittedAssets.set(name, digest(bytes)); result.assetFiles.push({ name, bytes });
  };
  const issueKeys = new Map<string, { issue: EbookExportIssue; sections: Set<number> }>();
  const issue = (section: EbookSection, source: string, code: string, message: string) => {
    const key = JSON.stringify([source, code, message]);
    const known = issueKeys.get(key);
    if (known) {
      if (!known.sections.has(section.order)) { known.sections.add(section.order); (known.issue.sections ??= [known.issue.section]).push(section.order); }
      return;
    }
    if (result.issues.length >= maxCount) limit('Electronic book export distinct issue count exceeds its budget.');
    const value: EbookExportIssue = { code, section: section.order, source, message };
    issueKeys.set(key, { issue: value, sections: new Set([section.order]) }); result.issues.push(value);
  };
  const names = new Map(raw.sections.map((section, i) => [section.order, `chapters/${String(i + 1).padStart(5, '0')}.html`]));
  const sections = new Map(raw.sections.map(section => [section.href, section]));
  type HtmlAnchor = { section: number; attribute: string; value: string; id: string; sourceOffset?: number };
  const kindleAnchors = new Map<string, HtmlAnchor>();
  const emittedAnchors = new Map<number, Set<string>>();
  const selectors = new Map<string, HtmlAnchor>();
  const sourceSelectors = new Map<number, Record<string, string>[]>();
  const offsetSelectors = new Map<number, Map<number, Record<string, string>>>();
  const selectorAttributes = (section: EbookSection) => {
    let attributes = sourceSelectors.get(section.order); if (attributes) return attributes;
    attributes = []; sourceSelectors.set(section.order, attributes); const offsets = new Map<number, Record<string, string>>(); offsetSelectors.set(section.order, offsets);
    if (!section.sourceHtml) return attributes;
    if (Buffer.byteLength(section.sourceHtml) > maxXml) limit('Electronic book export chapter exceeds its byte budget.');
    let tokens = 0;
    for (const _token of section.sourceHtml.matchAll(/</g)) if (++tokens > 100_000) limit('Electronic book export HTML token count exceeds its budget.');
    const pending: Node[] = [parse(sectionHtml(section), { scriptingEnabled: false, sourceCodeLocationInfo: true })]; let count = 0;
    while (pending.length) {
      const node = pending.pop()!; if (++count > 1_000_000) limit('Electronic book export HTML node count exceeds its budget.');
      if ('attrs' in node && node.attrs.some(item => ['id', 'aid', 'name'].includes(item.name))) {
        const values = Object.fromEntries(node.attrs.map(item => [item.name, item.value])); attributes.push(values);
        if (values.id) occupied.get(section.order)!.add(values.id);
      }
      if ('attrs' in node && node.sourceCodeLocation) offsets.set(node.sourceCodeLocation.startOffset, Object.fromEntries(node.attrs.map(item => [item.name, item.value])));
      pending.push(...children(node));
    }
    return attributes;
  };
  const occupied = new Map(raw.sections.map(section => [section.order, new Set([...(section.anchors ?? []).map(anchor => anchor.id), ...(section.styledContent ?? []).map(item => item.attributes.id).filter((id): id is string => id !== undefined)])]));
  for (const [reference, target] of Object.entries(raw.linkTargets ?? {})) {
    if (target.href && target.sourceOffset !== undefined) {
      const section = sections.get(target.href), position = section?.sourcePositions?.find(item => item.offset === target.sourceOffset);
      if (!section || !position || position.position?.kind === 'omitted') continue;
      selectorAttributes(section);
      const key = JSON.stringify([section.order, 'source-offset', target.sourceOffset]), known = selectors.get(key);
      if (known) { kindleAnchors.set(reference, known); continue; }
      let id = offsetSelectors.get(section.order)?.get(target.sourceOffset)?.id;
      if (!id) { const prefix = `ebook-filepos-${digest(key).slice(0, 24)}`, used = occupied.get(section.order)!; id = prefix; for (let suffix = 2; used.has(id); suffix++) id = `${prefix}-${suffix}`; used.add(id); }
      const anchor: HtmlAnchor = { section: section.order, attribute: '', value: '', id, sourceOffset: target.sourceOffset };
      selectors.set(key, anchor); kindleAnchors.set(reference, anchor); continue;
    }
    if (!target.href || !target.attribute || target.value === undefined) continue;
    const section = sections.get(target.href); if (!section) continue;
    const key = JSON.stringify([section.order, target.attribute, target.value]), known = selectors.get(key);
    if (known) { kindleAnchors.set(reference, known); continue; }
    const content = section.styledContent?.find(item => item.attributes[target.attribute!] === target.value)?.attributes
      ?? selectorAttributes(section).find(item => item[target.attribute!] === target.value);
    let id = target.attribute === 'id' ? target.value : content?.id;
    if (!id) {
      const prefix = `ebook-kindle-${digest(key).slice(0, 24)}`, used = occupied.get(section.order)!; id = prefix;
      for (let suffix = 2; used.has(id); suffix++) id = `${prefix}-${suffix}`;
      used.add(id);
    }
    const anchor = { section: section.order, attribute: target.attribute, value: target.value, id };
    selectors.set(key, anchor); kindleAnchors.set(reference, anchor);
  }
  const assets = manifest?.assets ?? [];
  const packageResources = new Map((manifest?.resources ?? []).map(value => [storedResourceKey(value.href), value]));
  const byOccurrence = new Map(assets.map(asset => [JSON.stringify([asset.section, asset.href, asset.source]), asset]));
  const bySource = new Map(assets.flatMap(asset => { const resolved = resourceKey(asset.href, asset.source); return resolved === undefined ? [] : [[resolved, asset] as const]; }));
  const dependencies = new Map(assets.flatMap(asset => (asset.dependencies ?? []).map(dependency => [storedResourceKey(dependency.source), dependency] as const)));
  const artifact = (name: string) => Object.hasOwn(artifacts, name) ? artifacts[name] : undefined;
  const normalized = new Map<string, Buffer>();
  const normalizationKey = (asset: { originalPath: string; dependencies?: EbookImageAsset['dependencies'] }) => asset.originalPath + JSON.stringify(asset.dependencies?.map(dependency => [dependency.reference, dependency.source, dependency.sourceSha256]) ?? []);
  const materialize = async (asset: Pick<EbookImageAsset, 'originalPath' | 'sourceSha256' | 'pngPath' | 'dependencies'>, section: EbookSection, source: string) => {
    aborted(options.signal);
    const original = artifact(asset.originalPath), type = original && ebookImageType(original);
    if (!original || !type || browserRaster.has(type.extension) || asset.pngPath || digest(original) !== asset.sourceSha256 || normalized.has(normalizationKey(asset))) return;
    const dependencyBytes: Record<string, Buffer> = Object.create(null);
    for (const dependency of asset.dependencies ?? []) {
      const bytes = artifact(dependency.originalPath);
      if (bytes && digest(bytes) === dependency.sourceSha256) dependencyBytes[dependency.reference ?? dependency.source] = bytes;
    }
    try {
      const png = options.renderImage ? await options.renderImage(original, dependencyBytes) : (await normalizeEbookImage(original, { maxImageBytes: Math.min(config.maxImageBytes ?? DEFAULT_CONFIG.maxImageBytes, maxBytes), maxImagePixels: config.maxImagePixels ?? DEFAULT_CONFIG.maxImagePixels, maxImageDimension: config.maxImageDimension ?? DEFAULT_CONFIG.maxImageDimension }, { dependencies: dependencyBytes })).bytes;
      aborted(options.signal);
      normalized.set(normalizationKey(asset), png);
      addAsset(`${digest(png)}.png`, png);
    } catch (error) {
      if (options.signal?.aborted || error instanceof DocumentError && ['DOCUMENT_TOO_LARGE', 'FS_ABORTED', 'DOCUMENT_TIMEOUT'].includes(error.code)) throw error;
      issue(section, source, 'EBOOK_EXPORT_IMAGE_UNAVAILABLE',
        'Embedded image could not be rendered for offline display.');
    }
  };
  for (const section of raw.sections) {
    await nextTurn(); aborted(options.signal);
    if (!section.sourceHtml) continue;
    if (Buffer.byteLength(section.sourceHtml) > maxXml) limit('Electronic book export chapter exceeds its byte budget.');
    let tokens = 0;
    for (const _token of section.sourceHtml.matchAll(/</g)) if (++tokens > 100_000) limit('Electronic book export HTML token count exceeds its budget.');
    const pending: Node[] = [parse(sectionHtml(section), { scriptingEnabled: false })]; let count = 0;
    while (pending.length) {
      const node = pending.pop()!; if (++count > 1_000_000) limit('Electronic book export HTML node count exceeds its budget.');
      if ('tagName' in node && ['img', 'image'].includes(node.tagName)) {
        const source = attr(node, 'src') || attr(node, 'href') || attr(node, 'recindex'), key = resourceKey(section.href, source);
        const dependency = dependencies.get(key ?? source);
        const asset = dependency ?? byOccurrence.get(JSON.stringify([section.order, section.href, source])) ?? (key === undefined ? undefined : bySource.get(key));
        if (asset) await materialize(asset, section, source);
      }
      pending.push(...children(node));
    }
  }
  const cssArtifact = (section: EbookSection, href: string): string | undefined => {
    const bytes = artifact(packageResources.get(href)?.path ?? href); if (!bytes) return;
    if (bytes.length > maxXml) limit('Electronic book export stylesheet exceeds its byte budget.');
    try { return new TextDecoder(bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le' : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : 'utf-8', { fatal: true }).decode(bytes); }
    catch { issue(section, href, 'EBOOK_EXPORT_STYLESHEET_ENCODING_INVALID', `Retained CSS resource has invalid text encoding: ${href}.`); return; }
  };
  const packageStyles = new Map<string, string>();
  for (const resource of manifest?.resources ?? []) if (resource.mimeType === 'text/css' && raw.sections[0]) {
    const css = cssArtifact(raw.sections[0], resource.href); if (css !== undefined) packageStyles.set(resource.href, css);
  }
  for (const reference of collectEbookCssReferences(raw, packageStyles, config)) {
    aborted(options.signal);
    const section = raw.sections.find(value => value.order === reference.section); if (!section) continue;
    const key = resourceKey(reference.href, reference.source);
    const asset = byOccurrence.get(JSON.stringify([reference.section, reference.href, reference.source])) ?? (key ? bySource.get(key) : undefined);
    if (asset) await materialize(asset, section, reference.source);
  }
  const copy = (bytes: Buffer, extension: string) => { const fileName = `${digest(bytes)}.${extension}`; addAsset(fileName, bytes); return `../assets/${fileName}`; };
  const image = (asset: EbookImageAsset, section: EbookSection): string | undefined => {
    const original = artifact(asset.originalPath), type = original && ebookImageType(original);
    if (original && type && browserRaster.has(type.extension) && digest(original) === asset.sourceSha256) return copy(original, type.extension);
    if (asset.pngPath) {
      const png = artifact(asset.pngPath);
      if (png && ebookImageType(png)?.extension === 'png' && digest(png) === asset.pngSha256) return copy(png, 'png');
    }
    const raster = normalized.get(normalizationKey(asset)); if (raster) return copy(raster, 'png');
    issue(section, asset.source, 'EBOOK_EXPORT_IMAGE_UNAVAILABLE', 'Image evidence has no verified renderable artifact in this export input.');
    return;
  };
  const resource = (section: EbookSection, base: string, source: string): string | undefined => {
    const originalSource = source; source = source.replace(/^[\t\n\f\r ]+|[\t\n\f\r ]+$/g, '');
    if (source.startsWith('#')) return source;
    const resolved = resourceKey(base, source);
    const dependency = dependencies.get(resolved ?? source);
    if (dependency) {
      const bytes = artifact(dependency.originalPath), type = bytes && ebookImageType(bytes);
      if (bytes && type && browserRaster.has(type.extension) && digest(bytes) === dependency.sourceSha256) return copy(bytes, type.extension);
      const png = dependency.pngPath ? artifact(dependency.pngPath) : normalized.get(normalizationKey(dependency));
      if (png && ebookImageType(png)?.extension === 'png' && (normalized.get(normalizationKey(dependency)) === png || digest(png) === dependency.pngSha256)) return copy(png, 'png');
    }
    const asset = byOccurrence.get(JSON.stringify([section.order, base, originalSource])) ?? byOccurrence.get(JSON.stringify([section.order, base, source])) ?? (resolved === undefined ? undefined : bySource.get(resolved));
    if (asset) return image(asset, section);
    const retained = resolved === undefined ? undefined : packageResources.get(resolved);
    const bytes = resolved === undefined ? undefined : artifact(retained?.path ?? resolved);
    if (bytes) {
      const type = ebookImageType(bytes);
      if (type && browserRaster.has(type.extension)) return copy(bytes, type.extension);
      const magic = bytes.toString('ascii', 0, 4);
      if (['wOFF', 'wOF2', 'OTTO', 'true'].includes(magic) || bytes.length >= 4 && bytes.readUInt32BE(0) === 0x00010000) return copy(bytes, magic === 'wOF2' ? 'woff2' : magic === 'wOFF' ? 'woff' : magic === 'OTTO' ? 'otf' : 'ttf');
      const media = retained && ebookMediaType(bytes, retained.mimeType);
      if (media && retained.sourceSha256 && digest(bytes) === retained.sourceSha256 && retained.sourceBytes === bytes.length) return copy(bytes, media.extension) + (source.includes('#') ? source.slice(source.indexOf('#')) : '');
    }
    issue(section, source, resolved === undefined ? 'EBOOK_EXPORT_EXTERNAL_RESOURCE_DISABLED' : 'EBOOK_EXPORT_RESOURCE_UNAVAILABLE', resolved === undefined ? 'External or unsafe resource loading is disabled.' : 'The referenced package resource is absent from the supplied export artifacts.');
    return;
  };
  const css = (section: EbookSection, base: string, input: string, active = new Set<string>()): string => {
    if (Buffer.byteLength(input) > maxXml) limit('Electronic book export stylesheet exceeds its byte budget.');
    const text = input; let output = '', at = 0;
    const quoted = (start: number) => { const quote = text[start]; let end = start + 1; for (; end < text.length; end++) { if (text[end] === '\\') end++; else if (text[end] === quote) return end + 1; } return text.length; };
    const expressionEnd = (start: number, statement = false) => {
      let depth = 0;
      for (let end = start; end < text.length; end++) {
        const char = text[end];
        if (char === '"' || char === "'") { end = quoted(end) - 1; continue; }
        if (char === '\\') { end++; continue; }
        if (char === '(') depth++;
        else if (char === ')' && --depth === 0 && !statement) return end + 1;
        else if (char === ';' && depth === 0 && statement) return end + 1;
      }
      return text.length;
    };
    while (at < text.length) {
      if (output.length > maxXml) limit('Expanded offline stylesheet exceeds its byte budget.');
      if (text[at] === '"' || text[at] === "'") { const end = quoted(at); output += text.slice(at, end); at = end; continue; }
      if (text.startsWith('/*', at)) { const close = text.indexOf('*/', at + 2), end = close < 0 ? text.length : close + 2; output += text.slice(at, end); at = end; continue; }
      const token = /^@?(?:[\w-]|\\(?:[\da-f]{1,6}\s?|[^\r\n\f]))+/i.exec(text.slice(at))?.[0];
      const word = token ? cssUnescape(token).toLowerCase() : '';
      if (word === '@import') {
        const end = expressionEnd(at, true), declaration = cssUnescape(text.slice(at + token!.length, end));
        const imported = /^\s+(?:url\s*\(\s*(['"]?)(.*?)\1\s*\)|(['"])(.*?)\3)\s*([^;]*);?$/i.exec(declaration);
        if (!imported) { issue(section, base, 'EBOOK_EXPORT_CSS_IMPORT_UNAVAILABLE', 'CSS import syntax requires an explicit retained dependency mapping.'); at = end; continue; }
        const source = (imported[2] ?? imported[4] ?? '').trim(), resolved = resourceKey(base, source);
        const sheet = resolved === undefined ? undefined : section.stylesheets?.find(item => resourceKey(section.href, item.href) === resolved);
        const importedSource = sheet?.source ?? (resolved === undefined ? undefined : cssArtifact(section, resolved));
        if (resolved && importedSource !== undefined && !active.has(resolved) && active.size < 32) {
          const next = new Set(active); next.add(resolved); const content = css(section, resolved, importedSource, next), media = imported[5]!.trim();
          output += media ? `@media ${media}{${content}}` : content;
        } else issue(section, source, 'EBOOK_EXPORT_CSS_IMPORT_UNAVAILABLE', 'CSS import is unavailable, cyclic, external, or beyond the import depth budget.');
        at = end; continue;
      }
      const functionOpen = token ? /^\s*\(/.exec(text.slice(at + token.length)) : undefined;
      if (word === 'url' && functionOpen) {
        const open = at + token!.length + functionOpen[0].length - 1, end = expressionEnd(open);
        const source = cssUnescape(text.slice(open + 1, end - 1).trim().replace(/^(['"])([\s\S]*)\1$/, '$2')), rewritten = resource(section, base, source);
        output += rewritten ? `url("${rewritten.replaceAll('"', '%22')}")` : 'url("")'; at = end; continue;
      }
      if (functionOpen && ['image-set', '-webkit-image-set', 'image', 'cross-fade', '-webkit-cross-fade'].includes(word)) {
        issue(section, base, 'EBOOK_EXPORT_CSS_RESOURCE_FUNCTION_UNAVAILABLE', 'This CSS resource function requires an explicit offline dependency mapping.');
        at = expressionEnd(at + token!.length + functionOpen[0].length - 1); output += 'none'; continue;
      }
      if (['@namespace', '@document', 'expression', '-moz-binding', 'behavior'].includes(word)) {
        issue(section, base, 'EBOOK_EXPORT_ACTIVE_CSS_DISABLED', 'An active or unresolved CSS construct was disabled.');
        const end = text.indexOf(';', at); at = end < 0 ? text.length : end + 1; continue;
      }
      if (token) { output += token; at += token.length; continue; }
      output += text[at++];
    }
    if (Buffer.byteLength(output) > maxXml) limit('Expanded offline stylesheet exceeds its byte budget.');
    return output.replace(/<\/style/gi, '<\\/style');
  };
  const chapterEvidence: { name: string; href: string; sourceSha256?: string; section: number; spineOrdinal?: number; supplemental?: true; linkedFrom?: EbookSection['linkedFrom'] }[] = [];
  const sectionEvidence = (section: EbookSection) => ({ ...(section.spineOrdinal !== undefined ? { spineOrdinal: section.spineOrdinal } : {}), ...(section.supplemental ? { supplemental: section.supplemental, linkedFrom: section.linkedFrom } : {}) });
  for (const section of raw.sections) {
    await nextTurn(); aborted(options.signal);
    const name = names.get(section.order)!;
    if (section.sourceHtml === undefined) {
      issue(section, section.href, 'EBOOK_EXPORT_SOURCE_HTML_UNAVAILABLE', 'Retained chapter source HTML is unavailable; the chapter contains a diagnostic instead of reconstructed reading text.');
      add(name, Buffer.from(`<!doctype html><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="${escape(csp)}"><title>${escape(section.title)}</title><p>Chapter source HTML unavailable.</p>`));
      chapterEvidence.push({ name, href: section.href, section: section.order, ...sectionEvidence(section) }); continue;
    }
    if (Buffer.byteLength(section.sourceHtml) > maxXml) limit('Electronic book export chapter exceeds its byte budget.');
    let tokens = 0;
    for (const _token of section.sourceHtml.matchAll(/</g)) if (++tokens > 100_000) limit('Electronic book export HTML token count exceeds its budget.');
    const chapterAnchors = [...selectors.values()].filter(anchor => anchor.section === section.order), appliedAnchors = new Set<string>();
    const tree = parse(sectionHtml(section), { scriptingEnabled: false, sourceCodeLocationInfo: chapterAnchors.some(anchor => anchor.sourceOffset !== undefined) }), pending: Node[] = [tree], usedSheets = new Set<number>(); let head: Element | undefined, nodes = 0;
    const characters = bindEbookCharacterRecords(tree, section.characterRecovery);
    while (pending.length) {
      const node = pending.pop()!; if (++nodes > 1_000_000) limit('Electronic book export HTML node count exceeds its budget.');
      if ('tagName' in node) {
        const tag = node.tagName.toLowerCase(); if (tag === 'head') head = node;
        if (tag === 'style' || tag === 'link' && /(?:^|\s)stylesheet(?:\s|$)/i.test(attr(node, 'rel'))) {
          const type = attr(node, 'type').toLowerCase();
          if (tag === 'link' && type && type !== 'text/css') {
            const href = attr(node, 'href'), resolved = sourcePath(section.href, href);
            const missing = manifest?.packageEntries && resolved !== undefined && !manifest.packageEntries.includes(resolved);
            issue(section, href, missing ? 'EBOOK_EXPORT_SOURCE_RESOURCE_MISSING' : 'EBOOK_EXPORT_STYLESHEET_TYPE_UNAVAILABLE', missing ? `The source archive has no referenced stylesheet: ${resolved} (type=${type}).` : `Source stylesheet type=${type} resource=${resolved ?? href} has no retained browser CSS representation.`);
            remove(node); continue;
          }
          const source = tag === 'style' ? children(node).map(child => 'value' in child ? child.value : '').join('') : undefined;
          const sheetIndex = section.stylesheets?.findIndex((sheet, index) => !usedSheets.has(index) && (source === undefined ? sheet.href === attr(node, 'href') : sheet.href.startsWith(`${section.href}#`) && sheet.source === source)) ?? -1;
          const sheet = sheetIndex >= 0 ? section.stylesheets![sheetIndex] : undefined;
          if (sheetIndex >= 0) usedSheets.add(sheetIndex);
          const href = sheet?.href ?? (tag === 'link' ? attr(node, 'href') : section.href), resolved = resourceKey(section.href, href);
          const retainedSource = sheet?.source ?? (source === undefined && resolved !== undefined ? cssArtifact(section, resolved) : undefined);
          if (source !== undefined || retainedSource !== undefined) {
            const base = source === undefined ? resolved ?? section.href : section.href;
            const media = attr(node, 'media'); node.tagName = 'style'; node.nodeName = 'style';
            node.attrs = [{ name: 'data-ebook-source-href', value: href }, ...(media ? [{ name: 'media', value: media }] : [])];
            node.childNodes = [{ nodeName: '#text', value: css(section, base, source ?? retainedSource!), parentNode: node }];
            continue;
          }
        }
        if (['script', 'iframe', 'frame', 'frameset', 'object', 'embed', 'applet', 'portal', 'base', 'link', 'template', 'foreignobject', 'animate', 'animatetransform', 'animatemotion', 'set'].includes(tag) || tag === 'meta' && (attr(node, 'http-equiv') || attr(node, 'charset'))) {
          if (!['style', 'link', 'meta'].includes(tag)) issue(section, tag, 'EBOOK_EXPORT_ACTIVE_CONTENT_DISABLED', 'Active or embedded content was removed from offline chapter HTML.');
          if (tag === 'link' && /stylesheet/i.test(attr(node, 'rel')) && !section.stylesheets?.some(sheet => sheet.href === attr(node, 'href'))) issue(section, attr(node, 'href'), 'EBOOK_EXPORT_STYLESHEET_UNAVAILABLE', 'The source stylesheet has no retained CSS.');
          remove(node); continue;
        }
        for (const item of node.attrs) if (['srcset', 'background'].includes(item.name)) issue(section, item.value, 'EBOOK_EXPORT_RESOURCE_ATTRIBUTE_UNAVAILABLE', 'This source resource attribute requires a retained offline resource mapping.');
        node.attrs = node.attrs.filter(item => !/^on/i.test(item.name) && !['srcdoc', 'action', 'formaction', 'ping', 'srcset', 'background', 'autofocus'].includes(item.name));
        if (tag === 'audio' || tag === 'video') { node.attrs = node.attrs.filter(item => item.name !== 'autoplay'); set(node, 'controls', ''); set(node, 'preload', 'none'); }
        for (const anchor of chapterAnchors) if ((anchor.sourceOffset === undefined ? attr(node, anchor.attribute) === anchor.value : node.sourceCodeLocation?.startOffset === anchor.sourceOffset) && !appliedAnchors.has(anchor.id)) {
          set(node, 'id', anchor.id);
          appliedAnchors.add(anchor.id);
        }
        for (const item of node.attrs) if (item.name === 'style') item.value = css(section, section.href, item.value);
        if (tag === 'a' || tag === 'area') {
          const filepos = attr(node, 'filepos'), source = attr(node, 'href').replace(/^[\t\n\f\r ]+|[\t\n\f\r ]+$/g, '') || (filepos ? `filepos:${/^\d+$/.test(filepos) && Number.isSafeInteger(Number(filepos)) ? Number(filepos) : `invalid:${filepos}`}` : '');
          if (source) {
            const parsedTarget = section.links.find(link => link.href === source)?.target;
            if (parsedTarget?.kind === 'internal' && parsedTarget.position?.kind === 'omitted') {
              node.attrs = node.attrs.filter(item => item.name !== 'href'); set(node, 'data-ebook-source-href', source);
              issue(section, source, 'EBOOK_EXPORT_LINK_TARGET_OMITTED', 'The source anchor belongs to omitted content and has no retained offline HTML navigation target.');
            } else if (/^(?:https?|mailto|tel):/i.test(source)) {
              if (attr(node, 'target') === '_blank') set(node, 'rel', [...new Set(`${attr(node, 'rel')} noopener noreferrer`.trim().split(/\s+/))].join(' '));
            } else {
              const target = parsedTarget?.kind === 'internal' ? raw.sections.find(item => item.order === parsedTarget.section)
                : parsedTarget?.kind === 'unresolved' ? undefined : sections.get(sourcePath(section.href, source) ?? '');
              if (target) {
                const kindle = kindleAnchors.get(source);
                const fragment = kindle && kindle.section === target.order ? `#${encodeURIComponent(kindle.id)}` : source.includes('#') ? source.slice(source.indexOf('#')) : '';
                set(node, 'href', `${posix.basename(names.get(target.order)!)}${fragment}`);
              }
              else { node.attrs = node.attrs.filter(item => item.name !== 'href'); set(node, 'data-ebook-source-href', source); issue(section, source, 'EBOOK_EXPORT_LINK_UNRESOLVED', (parsedTarget?.kind === 'unresolved' && parsedTarget.reason) || 'Link has no resolvable offline chapter target.'); }
            }
          }
        } else {
          for (const item of [...node.attrs]) if (['src', 'href', 'poster', 'data'].includes(item.name)) {
            const rewritten = resource(section, section.href, item.value);
            if (rewritten) item.value = rewritten; else node.attrs = node.attrs.filter(value => value !== item);
          }
          const recindex = attr(node, 'recindex'); if (tag === 'img' && recindex && !attr(node, 'src')) { const rewritten = resource(section, section.href, recindex); if (rewritten) set(node, 'src', rewritten); }
        }
        node.attrs = node.attrs.filter(item => item.name !== 'base' || !item.prefix);
      }
      else if (node.nodeName === '#text' && 'value' in node && node.parentNode) {
        const record = characters.get(node);
        const location = node.sourceCodeLocation;
        const anchors = chapterAnchors.filter(anchor => location && anchor.sourceOffset !== undefined && anchor.sourceOffset >= location.startOffset && anchor.sourceOffset < location.endOffset && !appliedAnchors.has(anchor.id)).sort((a, b) => a.sourceOffset! - b.sourceOffset!);
        let content = '', previous = 0;
        for (const anchor of anchors) {
          const prefix = parseFragment(section.sourceHtml.slice(location!.startOffset, anchor.sourceOffset));
          const decoded = prefix.childNodes.map(child => 'value' in child ? child.value : '').join('');
          if (!node.value.startsWith(decoded) || decoded.length < previous) continue;
          content += `${escape(projectCharacterSlice(node.value, record, previous, decoded.length))}<span id="${escape(anchor.id)}"></span>`; previous = decoded.length; appliedAnchors.add(anchor.id);
        }
        if (!content && record) node.value = projectCharacterSlice(node.value, record);
        if (content) {
          content += escape(projectCharacterSlice(node.value, record, previous)); const replacement = parseFragment(content).childNodes, parent = node.parentNode;
          if ('childNodes' in parent) { const index = parent.childNodes.indexOf(node); for (const child of replacement) child.parentNode = parent; parent.childNodes.splice(index, 1, ...replacement); }
        }
      }
      pending.push(...[...children(node)].reverse());
    }
    emittedAnchors.set(section.order, appliedAnchors);
    for (const anchor of chapterAnchors) if (!appliedAnchors.has(anchor.id)) issue(section, anchor.value, 'EBOOK_EXPORT_LINK_TARGET_UNAVAILABLE', 'Verified source navigation selector has no retained offline HTML target.');
    if (!head) throw new DocumentError('DOCUMENT_CORRUPT', 'Offline HTML export has no document head.');
    const styles = (section.stylesheets ?? []).filter((_sheet, index) => !usedSheets.has(index)).map(sheet => {
      const base = sheet.href.startsWith(`${section.href}#`) ? section.href : resourceKey(section.href, sheet.href) ?? section.href;
      return `<style data-ebook-source-href="${escape(sheet.href)}">${css(section, base, sheet.source)}</style>`;
    }).join('\n');
    const sourceSha = digest(section.sourceHtml);
    const additions = parseFragment(`<meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="${escape(csp)}"><meta name="ebook-source-href" content="${escape(section.href)}"><meta name="ebook-source-sha256" content="${sourceSha}">${styles}`);
    for (const node of additions.childNodes) node.parentNode = head;
    head.childNodes.unshift(...additions.childNodes);
    add(name, Buffer.from(serialize(tree))); chapterEvidence.push({ name, href: section.href, sourceSha256: sourceSha, section: section.order, ...sectionEvidence(section) });
  }
  const title = typeof raw.metadata.title === 'string' ? raw.metadata.title : 'Ebook';
  const chapterList = (items: EbookSection[]) => `<ol>${items.map(section => `<li><a href="${names.get(section.order)}">${escape(section.title || section.id)}</a></li>`).join('')}</ol>`;
  const contentsList = (items: ContentsItem[]): string => `<ol>${items.map(({ entry, children }) => {
    const target = entry.target ?? resolveEbookTarget(raw, entry.sourceHref, entry.href);
    let label = escape(entry.text);
    if (target.kind === 'internal' && target.section !== undefined && target.position?.kind !== 'omitted') {
      const name = names.get(target.section);
      const anchor = kindleAnchors.get(entry.href);
      const fragment = anchor
        ? (emittedAnchors.get(target.section)?.has(anchor.id) ? `#${encodeURIComponent(anchor.id)}` : '')
        : entry.href.includes('#') ? entry.href.slice(entry.href.indexOf('#')) : '';
      if (name && emitted.has(name)) label = `<a href="${escape(name + fragment)}">${label}</a>`;
    }
    return `<li>${label}${children.length ? contentsList(children) : ''}</li>`;
  }).join('')}</ol>`;
  const contents = raw.navigation?.length ? contentsList(contentsTree(raw.navigation)) : '';
  const linked = raw.sections.filter(section => section.supplemental);
  add('index.html', Buffer.from(`<!doctype html><html><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="${escape(csp)}"><title>${escape(title)}</title></head><body><h1>${escape(title)}</h1>${contents ? `<nav aria-label="Contents">${contents}</nav><h2>Sections</h2>` : ''}${chapterList(raw.sections.filter(section => !section.supplemental))}${linked.length ? `<h2>Linked resources</h2>${chapterList(linked)}` : ''}</body></html>`));
  result.chaptersEvidence = {
    schema: 'ebook-html-export-v2',
    sourceSha256: raw.metadata.sourceSha256,
    chapters: chapterEvidence,
    issues: result.issues,
    limitations: [
      'The export uses retained source HTML, CSS and supplied local artifacts.',
      'Unavailable resource dependencies are listed in issues; retained source evidence can support subsequent recovery.',
      'External hyperlinks retain their source URLs for user-initiated navigation; export does not fetch them.',
      'Offline chapter rendering uses the browser font and layout implementation.',
    ],
  };
  return result;
}
