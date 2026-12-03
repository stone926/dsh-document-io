import type { SaxesAttributeNS, SaxesTagNS } from 'saxes';
import { aborted } from './errors.js';
import { xlsxCorrupt, xlsxTooLarge } from './xlsx-budget.js';
import type { WorkbookBudget } from './xlsx-budget.js';
import { createNamespaceXmlParser, pendingTokenLimit, XmlFeed } from './xml-feed.js';

export type XlsxXmlAttribute = SaxesAttributeNS;
export type XlsxXmlTag = SaxesTagNS;
export interface XlsxXmlHandlers {
  open?(tag: XlsxXmlTag, end: number): void;
  close?(tag: XlsxXmlTag, end: number): void;
  text?(value: string): void;
}

export function isSpreadsheetNamespace(uri: string): boolean {
  return uri === 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    || uri === 'http://purl.oclc.org/ooxml/spreadsheetml/main';
}

export function attr(tag: XlsxXmlTag, name: string, uri?: string): string | undefined {
  if (uri === undefined) return tag.attributes[name]?.value;
  return Object.values(tag.attributes).find(item => item.local === name && item.uri === uri)?.value;
}

export function attributeRecord(tag: XlsxXmlTag): Record<string, string> {
  return Object.fromEntries(Object.values(tag.attributes).filter(item => item.uri !== 'http://www.w3.org/2000/xmlns/')
    .map(item => [item.uri ? `{${item.uri}}${item.local}` : item.local, item.value]));
}

export async function parseXlsxXml(source: AsyncIterable<Uint8Array>, budget: WorkbookBudget, handlers: XlsxXmlHandlers, signal?: AbortSignal): Promise<void> {
  const parser = createNamespaceXmlParser();
  const feed = new XmlFeed(parser, {
    failures: { corrupt: xlsxCorrupt, tooLarge: xlsxTooLarge },
    maxPendingChars: pendingTokenLimit(budget.maxTextChars),
    onBytes(count) {
      budget.check();
      aborted(signal);
      budget.add('xmlBytes', count);
    },
  });
  let depth = 0, attributeCount = 0, attributeChars = 0, adjacentTextChars = 0;
  const text = (value: string) => {
    feed.pending = 0;
    adjacentTextChars += value.length;
    if (adjacentTextChars > budget.maxTextChars) xlsxTooLarge('Office XML text exceeds its character budget.');
    handlers.text?.(value);
  };
  parser.on('opentagstart', () => {
    feed.pending = 0;
    adjacentTextChars = attributeCount = attributeChars = 0;
  });
  parser.on('attribute', item => {
    feed.pending = 0;
    attributeChars += item.name.length + item.value.length;
    if (++attributeCount > 1024 || attributeChars > budget.maxTextChars) xlsxTooLarge('Office XML attributes exceed their processing budget.');
  });
  parser.on('opentag', tag => {
    feed.pending = 0;
    if (++depth > budget.maxDepth) xlsxTooLarge('Office XML nesting exceeds its depth budget.');
    budget.add('xmlNodes');
    handlers.open?.(tag, parser.position);
  });
  parser.on('closetag', tag => {
    feed.pending = 0;
    handlers.close?.(tag, parser.position);
    adjacentTextChars = 0;
    depth--;
  });
  parser.on('text', text);
  parser.on('cdata', text);
  await feed.run(source);
  budget.check();
}

const escapedText = /_x([\da-fA-F]{4})_|_(?:x[\da-fA-F]{0,4})?$/g;

export function decodeSpreadsheetText(value: string): string {
  return decodeTextChunk(value);
}

function decodeTextChunk(value: string, partial?: (suffix: string) => void): string {
  return value.replace(escapedText, (encoded, code: string | undefined) => {
    if (code !== undefined) return String.fromCharCode(Number.parseInt(code, 16));
    if (!partial) return encoded;
    partial(encoded);
    return '';
  });
}

export interface SpreadsheetTextRun {
  text: string;
  font?: string;
}

export class SpreadsheetRichText {
  private readonly path: string[] = [];
  private readonly parts: string[] = [];
  private readonly runs: SpreadsheetTextRun[] = [];
  private runParts: string[] = [];
  private runFont?: string;
  private hasRunFonts = false;
  private textDepth?: number;
  private escapeTail = '';
  private trailingHighSurrogate = false;
  private chars = 0;
  private bytes = 0;

  constructor(private readonly maxChars: number, private readonly maxBytes: number, private readonly sizeMessage: string) {}

  open(tag: XlsxXmlTag): void {
    const name = isSpreadsheetNamespace(tag.uri) ? tag.local : '';
    this.path.push(name);
    if (this.path.length === 1 && name === 'r') {
      this.runParts = [];
      this.runFont = undefined;
    } else if (this.path.length === 3 && this.path[0] === 'r' && this.path[1] === 'rPr' && name === 'rFont') {
      const val = attr(tag, 'val');
      if (val) {
        this.runFont = decodeSpreadsheetText(val);
        this.hasRunFonts = true;
      }
    } else if (name === 't' && (this.path.length === 1 || this.path.length === 2 && this.path[0] === 'r')) {
      this.textDepth = this.path.length;
    }
  }

  close(_tag: XlsxXmlTag): void {
    if (this.path.length === this.textDepth) {
      this.append(this.escapeTail);
      this.escapeTail = '';
      this.textDepth = undefined;
    }
    if (this.path.length === 1 && this.path[0] === 'r') {
      if (this.runParts.length) {
        this.runs.push({ text: this.runParts.join(''), ...(this.runFont ? { font: this.runFont } : {}) });
        this.runParts = [];
      }
      this.runFont = undefined;
    }
    this.path.pop();
  }

  text(value: string): void {
    if (this.path.length !== this.textDepth) return;
    const chunk = this.escapeTail + value;
    this.escapeTail = '';
    this.append(decodeTextChunk(chunk, suffix => { this.escapeTail = suffix; }));
  }

  private append(value: string): void {
    if (!value) return;
    this.chars += value.length;
    if (this.chars > this.maxChars) xlsxTooLarge('Workbook rich text exceeds its character budget.');
    const first = value.charCodeAt(0), last = value.charCodeAt(value.length - 1);
    const completesPair = this.trailingHighSurrogate && first >= 0xdc00 && first <= 0xdfff;
    if (this.trailingHighSurrogate) this.bytes += completesPair ? 4 : 3;
    this.trailingHighSurrogate = last >= 0xd800 && last <= 0xdbff;
    const start = completesPair ? 1 : 0, end = this.trailingHighSurrogate ? value.length - 1 : value.length;
    this.bytes += Buffer.byteLength(start === 0 && end === value.length ? value : value.slice(start, end));
    if (this.byteLength() > this.maxBytes) xlsxTooLarge(this.sizeMessage);
    this.parts.push(value);
    if (this.path[0] === 'r') this.runParts.push(value);
  }

  private byteLength(): number {
    return this.bytes + (this.trailingHighSurrogate ? 3 : 0);
  }

  finish(): { value: string; bytes: number; runs?: SpreadsheetTextRun[] } {
    const value = this.parts.join('');
    const bytes = this.byteLength();
    return this.hasRunFonts && this.runs.length ? { value, bytes, runs: this.runs } : { value, bytes };
  }
}
