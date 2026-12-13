import { deflateRawSync, inflateRawSync } from 'node:zlib';
import type { EbookBlock, EbookDocument, EbookLocation, EbookParseResult, EbookSection } from './ebook-parser.js';
import { EbookAssetInputs } from './ebook-css-resources.js';
import { Interner } from './value-interner.js';
import type { EbookStyle, EbookStylesheet } from './ebook-styles.js';
import type { DocumentConfig } from './service-types.js';
import { DocumentError, memoryFailure } from './errors.js';

export const EBOOK_SOURCES = 'ebook-sections.bin';
const codec = 'ebook-blocks-v1';
const sourceKeys = ['sourceHtml', 'styledContent', 'styles', 'stylesheets', 'ruby', 'characterRecovery'] as const;
type Sources = Pick<EbookSection, typeof sourceKeys[number]>;
type SourceSpan = [bytes: number, expanded: number];
type Row = [label: string, endLine: number, original?: string];
type Index = EbookParseResult['index'];

function invalid(): never {
  throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid packed electronic book source or block index.');
}

type Style = EbookStyle | EbookStylesheet;
function decode(bytes: Buffer, size: number, styles: Style[]): Sources {
  try {
    const source = inflateRawSync(bytes, { maxOutputLength: size });
    if (source.length !== size) invalid();
    const value = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(source));
    if (typeof value?.sourceHtml !== 'string' || !Array.isArray(value.styledContent)) invalid();
    for (const key of ['stylesheets', 'styles']) {
      if (!Array.isArray(value[key])) invalid();
      value[key] = value[key].map((item: number | Style) => {
        if (item && typeof item === 'object') return item;
        if (typeof item !== 'number' || !Number.isSafeInteger(item) || !styles[item]) invalid();
        return styles[item];
      });
    }
    return value;
  } catch (error) {
    const oom = memoryFailure(error);
    if (oom) throw oom;
    invalid();
  }
}

// One chapter stays hot while resolving selectors or serializing its evidence.
// Replacing fields in place also preserves their original JSON key order.
class ChapterCache {
  constructor(private readonly styles: Style[]) {}
  private last?: { section: EbookSection; source: Sources };

  bind(section: EbookSection, bytes: Buffer, size: number) {
    for (const key of sourceKeys) {
      if (!Object.hasOwn(section, key)) continue;
      Object.defineProperty(section, key, { enumerable: true, configurable: true, get: () => {
        if (this.last?.section !== section) this.last = { section, source: decode(bytes, size, this.styles) };
        return this.last.source[key];
      } });
    }
  }
}

// Chapter slices live until publication. Allocate their storage separately
// from the Node buffer pool shared with transient ZIP, UTF-8 and zlib buffers.
class ChapterBytes implements Iterable<Buffer> {
  private readonly complete: Buffer[] = [];
  private block = Buffer.alloc(0);
  private used = 0;
  size = 0;

  append(input: string | Buffer) {
    const length = typeof input === 'string' ? Buffer.byteLength(input) : input.length;
    if (this.used + length > this.block.length) {
      if (this.used) this.complete.push(this.block.subarray(0, this.used));
      const capacity = Math.min(512 * 1024, Math.max(16 * 1024, this.block.length * 2));
      this.block = Buffer.allocUnsafeSlow(Math.max(length, capacity));
      this.used = 0;
    }
    const part = this.block.subarray(this.used, this.used + length);
    if (typeof input === 'string') {
      if (part.write(input) !== length) invalid();
    } else part.set(input);
    this.size += length;
    this.used += length;
    return part;
  }

  *[Symbol.iterator]() {
    yield* this.complete;
    if (this.used) yield this.block.subarray(0, this.used);
  }
}

export class EbookPacking {
  private readonly cache: ChapterCache;
  private readonly styles: Interner<Style>;
  private readonly spans: SourceSpan[] = [];
  private readonly rows: Row[] = [];
  readonly views = new ChapterBytes();
  readonly sources = new ChapterBytes();
  readonly assets = new EbookAssetInputs();
  private expanded = 0;
  lines = 0;

  constructor(private readonly config: DocumentConfig) {
    this.styles = new Interner(config.maxXmlNodes, config.maxXmlTextChars, config.maxXmlTextChars);
    this.cache = new ChapterCache(this.styles.values);
  }

  get blocks() { return this.rows.length; }
  get sourceBytes() { return this.sources.size; }

  finishSection(section: EbookSection, lines: string[], blocks: Index['blocks'], texts: EbookBlock[]) {
    this.assets.add(section);
    const data = Buffer.from(JSON.stringify(Object.fromEntries(sourceKeys.map(key => {
      if (key !== 'styles' && key !== 'stylesheets') return [key, section[key]];
      return [key, section[key]?.map(style => {
        const id = this.styles.index(style);
        return id < 0 ? style : id;
      })];
    }))));
    this.expanded += data.length;
    if (this.expanded > this.config.maxUncompressedBytes) {
      throw new DocumentError('DOCUMENT_TOO_LARGE', 'Electronic book source evidence exceeds its expanded byte budget.');
    }
    const encoded = deflateRawSync(data, { level: 1 });
    if (encoded.length > this.config.maxArtifactBytes - this.sourceBytes) {
      throw new DocumentError('DOCUMENT_TOO_LARGE', 'Electronic book artifact set exceeds its byte budget.');
    }
    const compressed = this.sources.append(encoded);
    this.spans.push([compressed.length, data.length]);
    this.cache.bind(section, compressed, data.length);
    for (const [i, block] of blocks.entries()) {
      const { label, text } = texts[i]!;
      const row: Row = [label, block.endLine];
      if (block.startLine !== block.endLine || text !== lines[block.startLine - this.lines - 1]) row.push(text);
      this.rows.push(row);
    }
    if (lines.length) this.views.append(lines.join('\n') + '\n');
    this.lines += lines.length;
    lines.length = blocks.length = texts.length = 0;
  }

  index(index: Index) {
    return { ...index, codec, sources: this.spans, stylePool: this.styles.values, blocks: this.rows };
  }

  document(book: EbookDocument) {
    // Null slots reserve the correct property positions for the source columns.
    const sections = book.sections.map(section => Object.fromEntries(Object.keys(section).map(key =>
      [key, sourceKeys.some(name => name === key) ? null : section[key as keyof EbookSection]])));
    return { ...book, sections };
  }
}

export function unpackEbook(book: EbookDocument, value: unknown, lines: string[], bytes: Buffer, config: DocumentConfig): void {
  const index = value as Index & { codec?: string; sources?: SourceSpan[]; stylePool?: Style[] };
  if (!Buffer.isBuffer(bytes) || index?.codec !== codec || !Array.isArray(index.sources) || index.sources.length !== book.sections.length
    || !Array.isArray(book.texts) || book.texts.length || !Array.isArray(index.blocks)) invalid();
  if (!Array.isArray(index.stylePool) || index.stylePool.length > config.maxXmlNodes) invalid();
  const cache = new ChapterCache(index.stylePool);
  const rows = index.blocks as unknown as Row[];
  const blocks: Index['blocks'] = [];
  let offset = 0, expanded = 0, startLine = 1;
  for (const [i, section] of book.sections.entries()) {
    const span = index.sources[i];
    if (!Array.isArray(span) || span.length !== 2 || !Array.isArray(section.blocks)
      || section.sourceHtml !== null || section.styledContent !== null) invalid();
    const [length, size] = span;
    if (!Number.isSafeInteger(length) || length < 1 || length > bytes.length - offset
      || !Number.isSafeInteger(size) || size < 1 || size > config.maxUncompressedBytes - expanded) invalid();
    cache.bind(section, bytes.subarray(offset, offset + length), size);
    offset += length;
    expanded += size;
    const locations: EbookLocation[] = [{ section: section.order, href: section.href,
      coordinateSpace: section.supplemental ? 'ebook-linked-resource' : 'ebook-spine' }];
    for (const blockId of section.blocks) {
      const row = rows[blocks.length];
      if (typeof blockId !== 'string' || !Array.isArray(row) || row.length < 2 || row.length > 3) invalid();
      const [label, endLine, original] = row;
      if (typeof label !== 'string' || !Number.isSafeInteger(endLine) || endLine < startLine || endLine > lines.length
        || (row.length === 2 ? startLine !== endLine : typeof original !== 'string')) invalid();
      blocks.push({ blockId, label, startLine, endLine, locations });
      book.texts.push({ blockId, label, text: original ?? lines[startLine - 1]!, locations });
      startLine = endLine + 1;
    }
  }
  if (startLine !== lines.length + 1 || blocks.length !== rows.length || offset !== bytes.length) invalid();
  index.blocks = blocks;
  delete index.codec;
  delete index.sources;
  delete index.stylePool;
}
