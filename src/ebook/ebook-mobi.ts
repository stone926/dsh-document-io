import { initMobiFile, initKf8File } from '@lingo-reader/mobi-parser';
import { parseFragment } from 'parse5';
import { DocumentError } from '../errors.js';
import type { EbookFontLookup } from './ebook-character-recovery.js';
import { ebookEncodingFailure } from './ebook-text-encoding.js';
import { Kf8Text, type Kf8LinkFragment } from './ebook-kf8-text.js';
import type { EbookNavigationEntry } from './ebook-parser.js';
interface Limits { entries: number; expanded: number; depth: number; objects: number; xml: number }
export interface MobiSectionOptions {
  fontLookup?: EbookFontLookup;
  stylesheet?: (href: string) => string | undefined;
  sourceOffsets?: number[];
  afterLastPageBreak?: boolean;
}

export interface MobiBuilder {
  lim: Limits;
  document: { metadata: Record<string, unknown>; pictures?: Record<string, unknown>[]; navigation?: EbookNavigationEntry[]; linkTargets?: Record<string, { href?: string; attribute?: string; value?: string; sourceOffset?: number; reason?: string }> };
  section(id: string, href: string, html: string, options?: MobiSectionOptions): { links: { href: string }[] };
}
function fail(message: string): never { throw new DocumentError('DOCUMENT_CORRUPT', message, { backend: 'node-ebook' }); }
function budget(message: string): never { throw new DocumentError('DOCUMENT_TOO_LARGE', message, { backend: 'node-ebook' }); }
interface MobiNavigationItem { label: string; href: string; children?: MobiNavigationItem[] }
function mobiNavigation(builder: MobiBuilder, items: readonly MobiNavigationItem[], sourceHref: string): Set<string> {
  const navigation: EbookNavigationEntry[] = [];
  const positions = new Set<string>();
  let count = 0;
  const visit = (entries: readonly MobiNavigationItem[], depth: number) => {
    if (depth > builder.lim.depth) budget('MOBI navigation depth exceeds its budget.');
    for (const item of entries) {
      if (++count > builder.lim.objects) budget('MOBI navigation item count exceeds its budget.');
      const text = String(item.label ?? '').replace(/\s+/gu, ' ').trim();
      const href = typeof item.href === 'string' ? item.href : '';
      if (text) navigation.push({ href, text, depth, sourceHref });
      if (href) positions.add(href);
      if (item.children?.length) visit(item.children, depth + Number(Boolean(text)));
    }
  };
  visit(items, 1);
  if (navigation.length) builder.document.navigation = navigation;
  return positions;
}
function positionSelector(source: string): { attribute: string; value: string } | undefined {
  const start = /^\s*<[a-z][\w:-]*\b/i.exec(source); if (!start) return;
  let quote = '', end = start[0].length;
  for (; end < source.length; end++) {
    const char = source[end]!;
    if (quote) { if (char === quote) quote = ''; }
    else if (char === '"' || char === "'") quote = char;
    else if (char === '>') break;
  }
  if (end === source.length) return;
  const node = parseFragment(`<span${source.slice(start[0].length, end).replace(/\/\s*$/, '')}></span>`).childNodes[0];
  if (!node || !('attrs' in node)) return;
  for (const attribute of ['aid', 'id', 'name']) { const value = node.attrs.find(item => item.name === attribute)?.value; if (value) return { attribute, value }; }
  return undefined;
}
export function kf8PositionSelector(fragment: Uint8Array, offset: number, decode: (value: Uint8Array) => string) {
  if (!Number.isSafeInteger(offset) || offset < 0 || offset >= fragment.byteLength) return undefined;
  return positionSelector(decode(fragment.subarray(offset)));
}

interface MobiHeader { offsets: number[]; start: number; version: number; compression: number; textLength: number; textRecords: number; encoding: number; headerLength: number; exth: boolean }
function mobiHeader(bytes: Buffer, lim: Limits): MobiHeader {
  if (bytes.length < 86 || bytes.subarray(60, 68).toString('ascii') !== 'BOOKMOBI') fail('Input is not a MOBI Palm database.');
  const count = bytes.readUInt16BE(76);
  if (!count || count > lim.entries || 78 + count * 8 > bytes.length) fail('Invalid MOBI record count.');
  const offsets = Array.from({ length: count }, (_, index) => bytes.readUInt32BE(78 + index * 8));
  let previous = 78 + count * 8 - 1;
  for (const offset of offsets) { if (offset <= previous || offset >= bytes.length) fail('Invalid MOBI record offsets.'); previous = offset; }
  const readHeader = (index: number) => {
    const offset = offsets[index]!; const end = offsets[index + 1] ?? bytes.length;
    if (offset + 148 > end || bytes.subarray(offset + 16, offset + 20).toString('ascii') !== 'MOBI') fail('Truncated MOBI header record.');
    const length = bytes.readUInt32BE(offset + 20), version = bytes.readUInt32BE(offset + 36), compression = bytes.readUInt16BE(offset), textLength = bytes.readUInt32BE(offset + 4), textRecords = bytes.readUInt16BE(offset + 8), encoding = bytes.readUInt32BE(offset + 28);
    if (bytes.readUInt16BE(offset + 12) !== 0) throw new DocumentError('DOCUMENT_ENCRYPTED', 'DRM/encrypted MOBI text is unsupported.');
    if (![1, 2, 17480].includes(compression)) fail('Unsupported MOBI text compression.');
    if (![1252, 65001].includes(encoding)) fail('Unsupported MOBI text encoding.');
    if (length < 132 || offset + 16 + length > end || !textRecords || index + textRecords >= count || !textLength) fail('Invalid MOBI text/header bounds.');
    if (textLength > lim.expanded) budget('MOBI declared expanded text exceeds its byte budget.');
    const exth = !!(bytes.readUInt32BE(offset + 128) & 64);
    return { offsets, start: index, version, compression, textLength, textRecords, encoding, headerLength: length, exth };
  };
  const scanExth = (header: MobiHeader): number | undefined => {
    if (!header.exth) return undefined;
    const ext = offsets[header.start]! + 16 + header.headerLength, end = offsets[header.start + 1] ?? bytes.length;
    if (ext + 12 > end || bytes.subarray(ext, ext + 4).toString('ascii') !== 'EXTH') fail('Missing MOBI EXTH header.');
    const length = bytes.readUInt32BE(ext + 4), countExth = bytes.readUInt32BE(ext + 8);
    if (length < 12 || ext + length > end || countExth > lim.objects) fail('Invalid MOBI EXTH bounds.');
    let cursor = ext + 12, boundary: number | undefined;
    for (let i = 0; i < countExth; i++) {
      if (cursor + 8 > ext + length) fail('Truncated MOBI EXTH record.');
      const kind = bytes.readUInt32BE(cursor), size = bytes.readUInt32BE(cursor + 4);
      if (size < 8 || cursor + size > ext + length) fail('Invalid MOBI EXTH record.');
      if (kind === 121) {
        if (size !== 12 || boundary !== undefined) fail('Invalid or duplicate MOBI KF8 boundary.');
        boundary = bytes.readUInt32BE(cursor + 8);
      }
      cursor += size;
    }
    return boundary;
  };
  let header = readHeader(0);
  const boundary = scanExth(header);
  if (header.version < 8 && boundary !== undefined && boundary !== 0xffffffff) {
    if (boundary >= offsets.length) fail('Invalid MOBI KF8 boundary record.');
    header = readHeader(boundary); if (header.version < 8) fail('Invalid MOBI KF8 boundary header.'); scanExth(header);
  }
  return header;
}

/** HUFF/CDIC bit-table format also used by foliate-js and @lingo-reader/mobi-parser (MIT). */
function huffDecoder(bytes: Buffer, header: MobiHeader, lim: Limits, recordSize: number) {
  const first = header.offsets[header.start]!, index = bytes.readUInt32BE(first + 112), count = bytes.readUInt32BE(first + 116);
  const load = (relative: number) => {
    const at = header.start + relative;
    if (!Number.isSafeInteger(at) || at < 0 || at >= header.offsets.length) fail('HUFF/CDIC references a missing record.');
    return bytes.subarray(header.offsets[at]!, header.offsets[at + 1] ?? bytes.length);
  };
  if (count < 2 || count > lim.entries || index + count > header.offsets.length - header.start) fail('Invalid HUFF/CDIC record bounds.');
  const huff = load(index);
  if (huff.length < 24 || huff.toString('ascii', 0, 4) !== 'HUFF') fail('Missing HUFF dictionary header.');
  const table1At = huff.readUInt32BE(8), table2At = huff.readUInt32BE(12);
  if (table1At + 1024 > huff.length || table2At + 256 > huff.length) fail('Truncated HUFF lookup tables.');
  const table1 = Array.from({ length: 256 }, (_, i) => { const code = huff.readUInt32BE(table1At + i * 4); return { found: !!(code & 128), length: code & 31, max: code >>> 8 }; });
  const table2 = Array.from({ length: 33 }, (_, length) => length ? { min: huff.readUInt32BE(table2At + (length - 1) * 8), max: huff.readUInt32BE(table2At + (length - 1) * 8 + 4) } : { min: 0, max: 0 });
  const dictionary: { raw: Buffer; literal: boolean; cached?: Buffer }[] = [];
  let expected = -1;
  for (let r = 1; r < count; r++) {
    const cdic = load(index + r);
    if (cdic.length < 16 || cdic.toString('ascii', 0, 4) !== 'CDIC') fail('Missing CDIC dictionary record.');
    const start = cdic.readUInt32BE(4), total = cdic.readUInt32BE(8), bits = cdic.readUInt32BE(12);
    if (start < 16 || start > cdic.length || total > lim.objects || bits > 16 || expected !== -1 && expected !== total) fail('Invalid CDIC dictionary bounds.');
    expected = total;
    const entries = Math.min(2 ** bits, total - dictionary.length);
    if (entries < 0 || start + entries * 2 > cdic.length) fail('Truncated CDIC dictionary offset table.');
    for (let d = 0; d < entries; d++) {
      const at = start + cdic.readUInt16BE(start + d * 2);
      if (at < start + entries * 2 || at + 2 > cdic.length) fail('Invalid CDIC dictionary phrase offset.');
      const flags = cdic.readUInt16BE(at), length = flags & 0x7fff;
      if (at + 2 + length > cdic.length) fail('Truncated CDIC dictionary phrase.');
      dictionary.push({ raw: cdic.subarray(at + 2, at + 2 + length), literal: !!(flags & 0x8000) });
    }
  }
  if (dictionary.length !== expected) fail('CDIC dictionary entry count is inconsistent.');
  let cacheBytes = 0;
  const active = new Set<number>();
  const decode = (input: Buffer, depth = 0): Buffer => {
    if (depth > lim.depth) budget('HUFF/CDIC dictionary nesting exceeds its budget.');
    const output = Buffer.alloc(recordSize); let used = 0, bit = 0;
    while (bit < input.length * 8) {
      const at = bit >>> 3, shift = bit & 7;
      const word = ((input[at] ?? 0) * 0x1000000 + ((input[at + 1] ?? 0) << 16) + ((input[at + 2] ?? 0) << 8) + (input[at + 3] ?? 0)) >>> 0;
      const look = shift ? (word << shift | (input[at + 4] ?? 0) >>> 8 - shift) >>> 0 : word;
      const initial = table1[look >>> 24]!;
      let length = initial.length, max = initial.max;
      if (length < 1) fail('HUFF code length is zero.');
      if (!initial.found) {
        while (length <= 32 && (look >>> 32 - length) < table2[length]!.min) length++;
        if (length > 32) fail('Invalid HUFF code length.'); max = table2[length]!.max;
      }
      if (bit + length > input.length * 8) break;
      bit += length;
      const code = max - (look >>> 32 - length), entry = dictionary[code];
      if (!entry || !Number.isSafeInteger(code) || code < 0) fail('HUFF code references a missing dictionary phrase.');
      let phrase: Buffer;
      if (entry.literal) phrase = entry.raw;
      else if (entry.cached) phrase = entry.cached;
      else {
        if (active.has(code)) fail('HUFF/CDIC dictionary contains a recursive cycle.');
        active.add(code); phrase = decode(entry.raw, depth + 1); active.delete(code);
        cacheBytes += phrase.length; if (cacheBytes > lim.expanded) budget('HUFF/CDIC expanded dictionary exceeds its byte budget.'); entry.cached = phrase;
      }
      if (phrase.length > output.length - used) fail('HUFF/CDIC text record expands past its declared record size.');
      phrase.copy(output, used); used += phrase.length;
    }
    return Buffer.from(output.subarray(0, used));
  };
  return decode;
}
function kf8Flows(bytes: Buffer, header: MobiHeader, lim: Limits) {
  const record0 = header.offsets[header.start]!;
  if (header.headerLength < 184) fail('KF8 flow header is truncated.');
  const relative = bytes.readUInt32BE(record0 + 192), declaredCount = bytes.readUInt32BE(record0 + 196);
  const record = header.start + relative;
  if (relative <= header.textRecords || record >= header.offsets.length) fail('KF8 FDST references a missing or text record.');
  const fdst = bytes.subarray(header.offsets[record]!, header.offsets[record + 1] ?? bytes.length);
  if (fdst.length < 12 || fdst.toString('ascii', 0, 4) !== 'FDST' || fdst.readUInt32BE(4) !== 12) fail('Invalid KF8 FDST header.');
  const count = fdst.readUInt32BE(8);
  if (!count || count !== declaredCount || count > lim.entries || 12 + count * 8 > fdst.length) fail('Invalid KF8 FDST flow count.');
  const flows: [start: number, end: number][] = [];
  let end = 0;
  for (let i = 0; i < count; i++) {
    const start = fdst.readUInt32BE(12 + i * 8), next = fdst.readUInt32BE(16 + i * 8);
    if (start !== end || next <= start) fail('KF8 FDST flows contain a gap, overlap or empty range.');
    if (next > lim.expanded) budget('KF8 flow ranges exceed their expanded byte budget.');
    flows.push([start, next]);
    end = next;
  }
  if (header.textLength !== flows[0]![1] && header.textLength !== end) fail('KF8 declared text length does not match its flow ranges.');
  return flows;
}
function plainMobiText(bytes: Buffer, header: MobiHeader, lim: Limits) {
  const record0 = header.offsets[header.start]!, recordSize = bytes.readUInt16BE(record0 + 10);
  if (!recordSize) fail('MOBI text record size is zero.');
  const trailingFlags = header.headerLength >= 228 ? bytes.readUInt32BE(record0 + 240) : 0;
  const flows = header.version >= 8 ? kf8Flows(bytes, header, lim) : undefined;
  const expectedLength = flows?.at(-1)?.[1] ?? header.textLength;
  const decodeHuff = header.compression === 17480 ? huffDecoder(bytes, header, lim, recordSize) : undefined;
  const decoded: Buffer[] = []; let total = 0;
  for (let index = 0; index < header.textRecords; index++) {
    const record = header.start + index + 1, start = header.offsets[record]!, end = header.offsets[record + 1] ?? bytes.length;
    let input = bytes.subarray(start, end);
    for (let flags = trailingFlags >>> 1; flags; flags >>>= 1) if (flags & 1) {
      let length = 0, shift = 0, cursor = input.length;
      while (cursor && shift <= 21) { const byte = input[--cursor]!; length |= (byte & 127) << shift; shift += 7; if (byte & 128) break; }
      if (!length || length > input.length || shift > 28) fail('Invalid MOBI trailing record data.');
      input = input.subarray(0, input.length - length);
    }
    if (trailingFlags & 1) {
      if (!input.length) fail('MOBI multibyte trailer is missing.');
      const length = (input[input.length - 1]! & 3) + 1;
      if (length > input.length) fail('Invalid MOBI multibyte trailer.');
      input = input.subarray(0, input.length - length);
    }
    let output: Buffer;
    if (header.compression === 1) output = input;
    else if (decodeHuff) output = decodeHuff(input);
    else {
      output = Buffer.alloc(recordSize); let position = 0;
      const put = (byte: number) => { if (position >= output.length) fail('MOBI text record expands past its declared record size.'); output[position++] = byte; };
      for (let cursor = 0; cursor < input.length; cursor++) {
        const byte = input[cursor]!;
        if (byte === 0 || byte >= 9 && byte <= 127) put(byte);
        else if (byte <= 8) {
          if (cursor + byte >= input.length) fail('Truncated MOBI PalmDOC literal run.');
          for (let count = 0; count < byte; count++) put(input[++cursor]!);
        } else if (byte <= 191) {
          if (++cursor >= input.length) fail('Truncated MOBI PalmDOC back-reference.');
          const code = byte << 8 | input[cursor]!, distance = (code & 0x3fff) >>> 3, length = (code & 7) + 3;
          if (!distance || distance > position) fail('Invalid MOBI PalmDOC back-reference distance.');
          for (let count = 0; count < length; count++) put(output[position - distance]!);
        } else { put(32); put(byte ^ 128); }
      }
      output = Buffer.from(output.subarray(0, position));
    }
    if (!output.length || output.length > recordSize) fail('Invalid MOBI expanded text record size.');
    total += output.length; if (total > lim.expanded) budget('MOBI expanded text exceeds its byte budget.'); decoded.push(output);
  }
  if (total !== expectedLength) fail('MOBI decoded text length does not match its declared length or KF8 flow ranges.');
  return { records: decoded, total, flows };
}
function recordsAreUtf8(records: readonly Buffer[]): boolean {
  const decoder = new TextDecoder('utf-8', { fatal: true });
  try {
    for (const record of records) decoder.decode(record, { stream: true });
    decoder.decode();
    return true;
  } catch {
    return false;
  }
}
export function decodeMobiText(bytes: Buffer, lim: Limits) {
  const header = mobiHeader(bytes, lim);
  return { header, ...plainMobiText(bytes, header, lim) };
}
function mobiSections(builder: MobiBuilder, html: string, raw: Buffer, encoding: number, navigation: ReadonlySet<string>, fontLookup?: EbookFontLookup) {
  const breaks = [...html.matchAll(/<\s*(?:mbp:)?pagebreak\b[^>]*>/gi)], starts = [0, ...breaks.map(item => item.index! + item[0].length)];
  const sections = starts.map((start, index) => html.slice(start, breaks[index]?.index ?? html.length));
  if (sections.length > builder.lim.entries) budget('MOBI section budget exceeded.');
  const positions = new Set<number>();
  for (const href of navigation) {
    const value = /^filepos:(\d+)$/u.exec(href)?.[1];
    if (value && Number.isSafeInteger(Number(value))) positions.add(Number(value));
  }
  for (const match of html.matchAll(/<a\b(?:[^>"']|"[^"]*"|'[^']*')*>/gi)) {
    const node = parseFragment(`${match[0]}</a>`).childNodes[0];
    if (!node || !('attrs' in node) || node.attrs.some(item => item.name === 'href')) continue;
    const value = node.attrs.find(item => item.name === 'filepos')?.value;
    if (value && /^\d+$/.test(value) && Number.isSafeInteger(Number(value))) positions.add(Number(value));
    if (positions.size > builder.lim.objects) budget('MOBI file position target count exceeds its budget.');
  }
  const byteStarts: number[] = []; let byteStart = 0, previous = 0;
  for (const start of starts) { byteStart += encoding === 65001 ? Buffer.byteLength(html.slice(previous, start), 'utf8') : start - previous; byteStarts.push(byteStart); previous = start; }
  const offsets = sections.map(() => [] as number[]), targets = builder.document.linkTargets ??= Object.create(null) as NonNullable<MobiBuilder['document']['linkTargets']>;
  for (const position of positions) {
    const reference = `filepos:${position}`; let low = 0, high = byteStarts.length;
    while (low < high) { const middle = low + high >>> 1; if (byteStarts[middle]! <= position) low = middle + 1; else high = middle; }
    const index = low - 1, start = byteStarts[index], section = sections[index];
    if (start === undefined || section === undefined || position >= raw.length || position >= start + (encoding === 65001 ? Buffer.byteLength(section, 'utf8') : section.length)) { targets[reference] = { reason: 'MOBI file position is outside retained source section bytes.' }; continue; }
    let offset: number;
    try { offset = encoding === 65001 ? new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(raw.subarray(start, position)).length : position - start; }
    catch { targets[reference] = { reason: 'MOBI file position splits a source character encoding sequence.' }; continue; }
    targets[reference] = { href: `mobi:section:${index + 1}`, sourceOffset: offset }; offsets[index]!.push(offset);
  }
  for (const [index, section] of sections.entries()) {
    builder.section(`mobi-${index + 1}`, `mobi:section:${index + 1}`, section, {
      sourceOffsets: offsets[index], fontLookup, afterLastPageBreak: index > 0 && index === sections.length - 1,
    });
  }
}
export async function parseMobi(bytes: Buffer, format: string, builder: MobiBuilder, resourceDir: string, fontLookup?: EbookFontLookup) {
  const header = mobiHeader(bytes, builder.lim);
  if (format === 'azw3' && header.version < 8) fail('AZW3 requires a KF8 MOBI header.');
  const { records, total, flows } = plainMobiText(bytes, header, builder.lim);
  if (header.encoding === 65001 && !recordsAreUtf8(records)) ebookEncodingFailure('decompressed MOBI text', records);
  const encoding = header.encoding === 65001 ? 'utf-8' : 'windows-1252';
  const decoder = new TextDecoder(encoding, { fatal: true, ignoreBOM: true });
  if (!flows) {
    let navigation: ReadonlySet<string> = new Set();
    if (header.exth) {
      const book = await initMobiFile(bytes, resourceDir);
      builder.document.metadata = { ...book.getMetadata() };
      navigation = mobiNavigation(builder, book.getToc(), 'mobi:guide');
    } else {
      const record0 = header.offsets[header.start]!, firstEnd = header.offsets[header.start + 1] ?? bytes.length;
      const titleOffset = bytes.readUInt32BE(record0 + 84), titleLength = bytes.readUInt32BE(record0 + 88);
      if (record0 + titleOffset + titleLength > firstEnd) fail('MOBI title metadata exceeds its header record.');
      const title = new TextDecoder(encoding, { fatal: true }).decode(bytes.subarray(record0 + titleOffset, record0 + titleOffset + titleLength));
      builder.document.metadata = { title, encoding: header.encoding };
    }
    const text = Buffer.concat(records, total);
    mobiSections(builder, decoder.decode(text), text, header.encoding, navigation, fontLookup);
    return;
  }
  const book = await initKf8File(bytes, resourceDir);
  builder.document.metadata = { ...book.getMetadata() };
  const spine = book.getSpine();
  if (!spine.length || spine.length > builder.lim.entries) fail('Invalid KF8 chapter count.');
  const text = new Kf8Text(records), fragments = new Map<number, Kf8LinkFragment | null>();
  const positions = mobiNavigation(builder, book.getToc(), 'kindle:ncx'), flowCache = new Map<number, string>();
  const decodeRange = (range: Buffer) => {
    try { return decoder.decode(range); }
    catch { fail('KF8 text range splits a source character encoding sequence.'); }
  };
  const flowText = (reference: string, mime: 'text/css' | 'image/svg+xml') => {
    const match = /^kindle:flow:([0-9a-v]+)\?mime=(text\/css|image\/svg\+xml)$/i.exec(reference);
    if (!match || match[2]!.toLowerCase() !== mime) return undefined;
    const index = Number.parseInt(match[1]!, 32);
    const flow = flows[index];
    if (!Number.isSafeInteger(index) || index < 1 || !flow) fail('Invalid KF8 text flow index.');
    if (flowCache.has(index)) return flowCache.get(index);
    if (flow[1] - flow[0] > builder.lim.xml) budget('KF8 text flow exceeds its byte budget.');
    const value = decodeRange(text.range(...flow));
    flowCache.set(index, value);
    return value;
  };
  const stylesheet = (reference: string) => flowText(reference, 'text/css');
  for (const chapter of spine) {
    const html = decodeRange(text.chapter(chapter, flows[0]![1], builder.lim.xml, builder.lim.objects, fragments));
    const section = builder.section(`kf8-${chapter.id}`, `kindle:section:${chapter.id}`, html, { stylesheet, fontLookup });
    for (const link of section.links) if (/^kindle:/i.test(link.href)) {
      positions.add(link.href);
      if (positions.size > builder.lim.objects) budget('KF8 position target count exceeds its budget.');
    }
  }
  for (const picture of builder.document.pictures ?? []) {
    if (typeof picture.source !== 'string') continue;
    const svg = flowText(picture.source, 'image/svg+xml');
    if (svg !== undefined) { picture.inlineSvg = svg; picture.inlineSvgBase = picture.source; }
  }
  const targets = builder.document.linkTargets = Object.create(null) as NonNullable<MobiBuilder['document']['linkTargets']>;
  for (const reference of positions) {
    const position = /^kindle:pos:fid:([0-9a-v]+):off:([0-9a-v]+)$/i.exec(reference);
    if (!position) { targets[reference] = { reason: 'Unrecognized source-internal Kindle URI.' }; continue; }
    const fid = Number.parseInt(position[1]!, 32), offset = Number.parseInt(position[2]!, 32);
    const fragment = fragments.get(fid);
    if (!Number.isSafeInteger(fid) || !Number.isSafeInteger(offset) || !fragment || offset >= fragment.length) {
      targets[reference] = { reason: fragment === null ? 'KF8 navigation fragment identity is ambiguous.' : 'KF8 navigation position exceeds the verified fragment bounds.' };
      continue;
    }
    try {
      const bytes = text.range(fragment.start, fragment.start + fragment.length);
      const selector = kf8PositionSelector(bytes, offset, value => decoder.decode(value));
      targets[reference] = selector
        ? { href: `kindle:section:${fragment.section}`, ...selector }
        : { reason: 'KF8 position has no identifiable source start-tag target.' };
    } catch { targets[reference] = { reason: 'KF8 navigation resolver could not map the source position.' }; }
  }
}
