import { SaxesParser } from 'saxes';

export interface XmlFailures {
  corrupt(message: string): never;
  tooLarge(message: string): never;
}

interface HandlerSlots {
  xmldeclHandler?: undefined; textHandler?: undefined; piHandler?: undefined; doctypeHandler?: undefined;
  commentHandler?: undefined; openTagStartHandler?: undefined; attributeHandler?: undefined; openTagHandler?: undefined;
  closeTagHandler?: undefined; cdataHandler?: undefined; errorHandler?: undefined;
}

function declareHandlerSlots(parser: unknown): void {
  const slots = parser as HandlerSlots;
  slots.xmldeclHandler = undefined;
  slots.textHandler = undefined;
  slots.piHandler = undefined;
  slots.doctypeHandler = undefined;
  slots.commentHandler = undefined;
  slots.openTagStartHandler = undefined;
  slots.attributeHandler = undefined;
  slots.openTagHandler = undefined;
  slots.closeTagHandler = undefined;
  slots.cdataHandler = undefined;
  slots.errorHandler = undefined;
}

export function createNamespaceXmlParser() {
  const parser = new SaxesParser({ xmlns: true, forceXMLVersion: true, defaultXMLVersion: '1.0' });
  declareHandlerSlots(parser);
  return parser;
}

export function createPlainXmlParser() {
  const parser = new SaxesParser({ forceXMLVersion: true, defaultXMLVersion: '1.0' });
  declareHandlerSlots(parser);
  return parser;
}

type FeedParser = ReturnType<typeof createNamespaceXmlParser> | ReturnType<typeof createPlainXmlParser>;

export interface XmlFeedOptions {
  failures: XmlFailures;
  maxPendingChars: number;
  onBytes?(count: number): void;
  afterChunk?(): Promise<void> | undefined;
  writeDecoded?(text: string): void;
}

export function xmlEncoding(prefix: Uint8Array, failures: XmlFailures): 'utf-8' | 'utf-16le' | 'utf-16be' {
  const [a, b, c, d] = prefix;
  if (a === 0xff && b === 0xfe && c === 0 && d === 0 || a === 0 && b === 0 && c === 0xfe && d === 0xff) {
    return failures.corrupt('Office XML uses an unsupported Unicode encoding.');
  }
  if (a === 0xff && b === 0xfe || a === 0x3c && b === 0 && d === 0) return 'utf-16le';
  if (a === 0xfe && b === 0xff || a === 0 && b === 0x3c && c === 0) return 'utf-16be';
  return 'utf-8';
}

export class XmlFeed {
  pending = 0;
  private decoder?: TextDecoder;

  constructor(private readonly parser: FeedParser, private readonly options: XmlFeedOptions) {
    const { failures } = options;
    const events = parser as ReturnType<typeof createPlainXmlParser>;
    events.on('error', () => failures.corrupt('Office package contains malformed XML.'));
    events.on('doctype', () => failures.corrupt('Office package XML cannot declare a DTD.'));
    events.on('xmldecl', declaration => {
      this.pending = 0;
      const claimed = declaration.encoding?.toLowerCase(), actual = this.decoder?.encoding;
      if (declaration.version !== '1.0' || (claimed && claimed !== actual
        && !(claimed === 'utf-16' && actual?.startsWith('utf-16'))
        && !(claimed === 'us-ascii' && actual === 'utf-8'))) {
        failures.corrupt('Office XML declaration uses an unsupported version or disagrees with its byte encoding.');
      }
    });
    events.on('comment', () => { this.pending = 0; });
    events.on('processinginstruction', () => { this.pending = 0; });
  }

  private write(bytes?: Uint8Array): void {
    let decoded: string;
    try { decoded = this.decoder!.decode(bytes, { stream: bytes !== undefined }); }
    catch { return this.options.failures.corrupt('Office package contains invalid XML character encoding.'); }
    if (this.options.writeDecoded) this.options.writeDecoded(decoded);
    else this.parser.write(decoded);
    this.pending += decoded.length;
    if (this.pending > this.options.maxPendingChars) {
      this.options.failures.tooLarge('An unfinished Office XML token exceeds its character budget.');
    }
  }

  async run(source: AsyncIterable<Uint8Array>): Promise<void> {
    const { failures, onBytes, afterChunk } = this.options;
    const prefix = Buffer.alloc(4);
    let prefixBytes = 0;
    for await (const bytes of source) {
      onBytes?.(bytes.byteLength);
      if (this.decoder) {
        this.write(bytes);
        const pending = afterChunk?.();
        if (pending) await pending;
        continue;
      }
      const consumed = Math.min(4 - prefixBytes, bytes.byteLength);
      prefix.set(bytes.subarray(0, consumed), prefixBytes);
      prefixBytes += consumed;
      if (prefixBytes < 4) continue;
      this.decoder = new TextDecoder(xmlEncoding(prefix, failures), { fatal: true });
      this.write(prefix);
      this.write(bytes.subarray(consumed));
      const pending = afterChunk?.();
      if (pending) await pending;
    }
    if (!this.decoder) {
      this.decoder = new TextDecoder(xmlEncoding(prefix.subarray(0, prefixBytes), failures), { fatal: true });
      this.write(prefix.subarray(0, prefixBytes));
    }
    this.write();
    this.parser.close();
  }
}

export function pendingTokenLimit(maxTextChars: number): number {
  return Math.min(maxTextChars + 2 * 65536, 16 * 1024 * 1024);
}
