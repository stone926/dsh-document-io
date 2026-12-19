import { createHash } from 'node:crypto';
import type { DefaultTreeAdapterMap } from 'parse5';
import { EbookArchive } from './ebook-archive.js';
import { ebookCssUrls } from './ebook-css-resources.js';
import { inspectKindleResourceRecords, decodeKindleFont } from './ebook-kindle-resources.js';
import { decodeEpubFont, epubFontObfuscation } from './ebook-fonts.js';
import type { EbookFontFace, EbookStyles } from './ebook-styles.js';
import { DocumentError } from '../errors.js';
import { createFontPuaResolver, FONT_PUA_MAX_BYTES, type FontPuaResolver } from '../font/font-pua.js';
import type { FontPuaCandidateDescription, MathTokenRole } from '../font/font-pua-policy.js';
import { hasPua, isPuaCode, symbolMarker } from '../font/symbol-maps.js';
import { recoveryAssessment, type RecoveryAssessment } from '../recovery-policy.js';

type Node = DefaultTreeAdapterMap['node'];
type TextNode = DefaultTreeAdapterMap['textNode'];
type Element = DefaultTreeAdapterMap['element'];
type FontBinding = { href: string; sourceSha256: string; programSha256: string; resolve: FontPuaResolver };
export type EbookFontLookup = (href: string) => FontBinding | undefined;
type PackagePath = (base: string, href: string) => string;
interface CharacterChange {
  offset: number; source: string; reading: string;
  recovery: RecoveryAssessment;
  mathToken?: MathTokenRole;
  candidates?: FontPuaCandidateDescription[];
  omittedCandidates?: number;
  font?: { href: string; sourceSha256: string; programSha256: string; glyphId?: number; basis?: string; glyphName?: string };
}
export interface EbookCharacterRecord { node: number; sourceSha256: string; changes: CharacterChange[] }
const digest = (value: Buffer | string) => createHash('sha256').update(value).digest('hex');
const mathTokens = new Map<string, MathTokenRole>([['mo', 'operator'], ['mi', 'identifier'], ['mn', 'number']]);

function indexedFontLookup(budget: number, identify: (href: string) => string | undefined,
  read: (key: string, limit: number) => { bytes: Buffer; program: Buffer } | undefined): EbookFontLookup {
  const cache = new Map<string, FontBinding | undefined>();
  let remaining = budget;
  return href => {
    const key = identify(href);
    if (!key) return;
    if (cache.has(key)) return cache.get(key);
    cache.set(key, undefined);
    if (remaining <= 0) return;
    let face;
    try { face = read(key, Math.min(FONT_PUA_MAX_BYTES, remaining)); }
    catch (error) {
      if (error instanceof DocumentError && ['DOCUMENT_CORRUPT', 'DOCUMENT_TOO_LARGE'].includes(error.code)) return;
      throw error;
    }
    if (!face) return;
    remaining -= face.program.length;
    const resolve = createFontPuaResolver(face.program);
    if (!resolve) return;
    const sourceSha256 = digest(face.bytes);
    const binding = { href: key, sourceSha256, programSha256: face.program === face.bytes ? sourceSha256 : digest(face.program), resolve };
    cache.set(key, binding);
    return binding;
  };
}

export function epubFontLookup(archive: EbookArchive, paths: Set<string>, metadata: Record<string, unknown>, budget: number): EbookFontLookup {
  const encodings = new Map<string, string>();
  for (const { href, algorithm } of epubFontObfuscation(metadata)) {
    const entry = archive.byName.get(href);
    if (!entry) continue;
    if (encodings.has(entry.name) && encodings.get(entry.name) !== algorithm)
      throw new DocumentError('DOCUMENT_ENCRYPTED', 'Conflicting EPUB font obfuscation algorithms.');
    encodings.set(entry.name, algorithm);
  }
  return indexedFontLookup(budget, href => paths.has(href) ? archive.byName.get(href)?.name : undefined, (key, limit) => {
    const entry = archive.byName.get(key)!;
    if (entry.size > limit) return;
    const bytes = archive.read(entry, limit), algorithm = encodings.get(key);
    return { bytes, program: algorithm ? decodeEpubFont(bytes, algorithm, metadata, limit).bytes : bytes };
  });
}

export function kindleFontLookup(container: Buffer, maxEntries: number, budget: number): EbookFontLookup {
  let inventory: ReturnType<typeof inspectKindleResourceRecords> | undefined;
  return indexedFontLookup(budget, href => {
    const id = /^kindle:embed:([0-9a-v]+)(?:\?[^#]*)?$/i.exec(href)?.[1];
    const number = id && parseInt(id, 32);
    return typeof number === 'number' && Number.isSafeInteger(number) && number > 0 ? `kindle:embed:${number.toString(32)}` : undefined;
  }, (key, limit) => {
    inventory ??= inspectKindleResourceRecords(container, maxEntries);
    const range = inventory.locate(parseInt(key.slice('kindle:embed:'.length), 32));
    if (!range || range.length > limit) return;
    const bytes = container.subarray(range.offset, range.offset + range.length);
    return { bytes, program: decodeKindleFont(bytes, limit).bytes };
  });
}

function containsCode(range: string, code: number): boolean | undefined {
  let contains = false;
  for (const item of range.split(',')) {
    const match = /^U\+([0-9A-F]{1,6})(?:-([0-9A-F]{1,6}))?$/i.exec(item.trim());
    const wildcard = /^U\+([0-9A-F]*)(\?+)$/i.exec(item.trim());
    if (match) {
      const first = parseInt(match[1]!, 16), last = parseInt(match[2] ?? match[1]!, 16);
      if (last < first || last > 0x10ffff) return;
      contains ||= first <= code && code <= last;
    } else if (wildcard && wildcard[1]!.length + wildcard[2]!.length <= 6) {
      const start = parseInt(wildcard[1]! + '0'.repeat(wildcard[2]!.length), 16);
      contains ||= start <= code && code < start + 16 ** wildcard[2]!.length;
    } else return;
  }
  return contains;
}

const cssWeight = (value = 'normal') => value.toLowerCase().replace(/^normal$/, '400').replace(/^bold$/, '700');

function activeFont(faces: readonly EbookFontFace[], traits: { weight: string; style: string }, code: number, chapter: string, path: PackagePath): string | undefined {
  const candidates: { href: string; exact: boolean }[] = [];
  for (const { descriptors, href } of faces) {
    const range = containsCode(descriptors.get('unicode-range') ?? 'U+0-10FFFF', code);
    if (range === false) continue;
    if (range === undefined) return;
    // Choose an exact, static style. A competing unsupported source or descriptor prevents binding.
    const weight = cssWeight(descriptors.get('font-weight')), style = (descriptors.get('font-style') ?? 'normal').toLowerCase();
    if (!/^[1-9]00$/.test(weight) || !['normal', 'italic', 'oblique'].includes(style)) return;
    if ([...descriptors.keys()].some(key => !['src', 'font-family', 'font-weight', 'font-style', 'unicode-range', 'font-display'].includes(key))) return;
    const src = descriptors.get('src') ?? '';
    if (!/^url\(\s*(?:"[^"]*"|'[^']*'|[^(),'"]+)\s*\)(?:\s*format\(\s*["']?(?:opentype|truetype)["']?\s*\))?$/i.test(src)) return;
    const urls = ebookCssUrls(src);
    if (urls.length !== 1) return;
    const url = urls[0]!;
    let target: string;
    if (/^(?:kindle|mobi):section:/i.test(chapter)) {
      if (!/^kindle:embed:[0-9a-v]+(?:\?[^#]*)?$/i.test(url)) return;
      target = url;
    } else {
      if (/[#?]/u.test(url)) return;
      try { target = path(href.startsWith(chapter + '#') ? chapter : path(chapter, href), url); }
      catch { return; }
    }
    candidates.push({ href: target, exact: cssWeight(traits.weight) === weight && traits.style === style });
  }
  if (candidates.length === 1) return candidates[0]!.href;
  const exact = candidates.filter(candidate => candidate.exact);
  return exact.length === 1 ? exact[0]!.href : undefined;
}

export function projectEbookCharacters(order: Node[], chapter: string, styles: EbookStyles, lookup: EbookFontLookup | undefined,
  path: PackagePath, onUnresolved: () => void, charge: (bytes: number) => void): EbookCharacterRecord[] {
  const records: EbookCharacterRecord[] = [];
  const ignored = new Set(['head', 'style', 'script', 'template', 'iframe', 'object', 'embed', 'svg', 'audio', 'video', 'annotation', 'annotation-xml']);
  for (const [index, node] of order.entries()) {
    if (node.nodeName !== '#text' || !('value' in node) || !hasPua(node.value) || !node.parentNode || !('tagName' in node.parentNode)) continue;
    const parent = node.parentNode;
    let ancestor: Element | undefined = parent;
    while (ancestor && !ignored.has(ancestor.tagName)
      && !(ancestor.tagName === 'math' && ancestor.attrs.some(item => item.name === 'alttext' && item.value.trim()))) {
      ancestor = ancestor.parentNode && 'tagName' in ancestor.parentNode ? ancestor.parentNode : undefined;
    }
    if (ancestor) continue;
    const record: EbookCharacterRecord = { node: index, sourceSha256: digest(node.value), changes: [] };
    const faces = lookup ? styles.fontFaces(parent) : [];
    const traits = faces.length ? styles.fontTraits(parent) : undefined;
    const mathToken = parent.namespaceURI === 'http://www.w3.org/1998/Math/MathML' ? mathTokens.get(parent.tagName) : undefined;
    for (let offset = 0; offset < node.value.length;) {
      const code = node.value.codePointAt(offset)!, source = String.fromCodePoint(code);
      if (isPuaCode(code)) {
        const target = traits ? activeFont(faces, traits, code, chapter, path) : undefined;
        const font = target && lookup ? lookup(target) : undefined;
        const next = node.value.codePointAt(offset + source.length);
        const variation = next !== undefined && (next >= 0xfe00 && next <= 0xfe0f || next >= 0xe0100 && next <= 0xe01ef);
        const resolved = !variation && font ? font.resolve.decide(code, mathToken) : undefined;
        const mapping = resolved?.mapping;
        if (!mapping) onUnresolved();
        const unresolved = resolved && !resolved.mapping ? resolved : undefined;
        const change: CharacterChange = { offset, source, reading: mapping?.text ?? symbolMarker(code), ...(mathToken && { mathToken }),
          recovery: mapping?.recovery ?? unresolved?.recovery ?? recoveryAssessment({ sourceLayer: 'original', derivation: 'unresolved',
            decision: 'retain-unresolved', evidenceStatus: 'unresolved' }),
          ...(unresolved?.candidates?.length ? { candidates: unresolved.candidates } : {}),
          ...(unresolved?.omittedCandidates ? { omittedCandidates: unresolved.omittedCandidates } : {}) };
        if (font) change.font = { href: font.href, sourceSha256: font.sourceSha256, programSha256: font.programSha256,
          ...(mapping && { glyphId: mapping.glyphId, basis: mapping.basis, glyphName: mapping.glyphName }) };
        charge(Buffer.byteLength(JSON.stringify(change)));
        record.changes.push(change);
      }
      offset += source.length;
    }
    node.value = projectCharacterSlice(node.value, record);
    records.push(record);
  }
  return records;
}

export function projectCharacterSlice(text: string, record?: EbookCharacterRecord, start = 0, end = text.length): string {
  if (!record) return text.slice(start, end);
  const parts: string[] = [];
  let previous = start;
  for (const change of record.changes) {
    if (change.offset < start) continue;
    if (change.offset + change.source.length > end) break;
    parts.push(text.slice(previous, change.offset), change.reading);
    previous = change.offset + change.source.length;
  }
  parts.push(text.slice(previous, end));
  return parts.join('');
}

// Match the frozen parser's source ordinals before export rewrites or removes any DOM nodes.
export function bindEbookCharacterRecords(tree: Node, records: readonly EbookCharacterRecord[] | undefined): WeakMap<TextNode, EbookCharacterRecord> {
  const bound = new WeakMap<TextNode, EbookCharacterRecord>();
  if (!records?.length) return bound;
  const pending = [tree];
  let index = 0, at = 0;
  while (pending.length && at < records.length) {
    const node = pending.pop()!, record = records[at]!;
    if (index++ === record.node) {
      if (node.nodeName !== '#text' || !('value' in node) || digest(node.value) !== record.sourceSha256)
        throw new DocumentError('DOCUMENT_CORRUPT', 'Electronic book character recovery no longer matches its source text.');
      bound.set(node, record); at++;
    }
    if ('childNodes' in node) for (let i = node.childNodes.length - 1; i >= 0; i--) pending.push(node.childNodes[i]!);
  }
  if (at !== records.length) throw new DocumentError('DOCUMENT_CORRUPT', 'Electronic book character source is missing.');
  return bound;
}
