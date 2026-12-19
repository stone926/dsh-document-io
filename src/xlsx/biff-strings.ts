import { requireBytes } from './biff-records.js';
import { corruptLegacy } from '../office/legacy-office-errors.js';
import { decodeBiffBytes } from './legacy-xls.js';
import { WorkbookBudget, xlsxTooLarge } from './xlsx-budget.js';
import type { SharedStringEntry } from './xlsx-cell.js';

// BIFF8 CONTINUE restarts character data with a width byte. A continuation
// inside a length, rich-text run or phonetic payload has no such byte.
class Segments {
  private index = 0;
  private offset = 0;
  constructor(private readonly chunks: Buffer[], readonly budget: WorkbookBudget) {}
  private get block() { return this.chunks[this.index]!; }
  private get left() { return this.block.length - this.offset; }

  private advance() {
    if (++this.index >= this.chunks.length || !this.block.length) corruptLegacy('Truncated continued BIFF string.');
    this.offset = 0;
  }

  number(width: number) {
    let value = 0;
    for (let i = 0; i < width; i++) {
      if (!this.left) this.advance();
      value += this.block[this.offset++]! * 256 ** i;
    }
    return value;
  }

  skip(size: number) {
    while (size > 0) {
      if (!this.left) this.advance();
      const part = Math.min(size, this.left);
      this.offset += part;
      size -= part;
    }
  }

  unicode(fonts: readonly (string | undefined)[]): SharedStringEntry {
    const count = this.number(2);
    const flags = this.number(1);
    if (flags & ~13) corruptLegacy('Invalid BIFF Unicode string flags.');
    const runs = flags & 8 ? this.number(2) : 0;
    const extra = flags & 4 ? this.number(4) : 0;
    if (count > 32767 || count > this.budget.maxTextChars) xlsxTooLarge('BIFF string exceeds the cell text budget.');
    const value = this.characters(count, flags & 1);
    return this.formatted(value, runs, extra, fonts);
  }

  characters(count: number, wide: number) {
    let value = '';
    while (count > 0) {
      if (!this.left) {
        this.advance();
        wide = this.number(1);
        if (wide > 1) corruptLegacy('Invalid BIFF continuation width.');
      }
      const width = 1 + wide;
      const amount = Math.min(count, Math.floor(this.left / width));
      if (!amount) corruptLegacy('Truncated BIFF string characters.');
      const end = this.offset + amount * width;
      value += this.block.toString(wide ? 'utf16le' : 'latin1', this.offset, end);
      this.offset = end;
      count -= amount;
    }
    if (/[\ud800-\udfff]/u.test(value)) corruptLegacy('Unpaired UTF-16 unit in BIFF text.');
    this.budget.add('sharedStringBytes', Buffer.byteLength(value));
    return value;
  }

  private formatted(value: string, runs: number, extra: number, fonts: readonly (string | undefined)[]): SharedStringEntry {
    if (!runs) { this.skip(extra); return value; }
    const parts: { text: string; font?: string }[] = [];
    let at = 0, font: string | undefined;
    for (let i = 0; i < runs; i++) {
      const start = this.number(2), index = this.number(2);
      if (start < at || start > value.length) corruptLegacy('Invalid BIFF rich-text run.');
      if (at < start) parts.push({ text: value.slice(at, start), font });
      at = start;
      font = fonts[index];
    }
    if (at < value.length) parts.push({ text: value.slice(at), font });
    this.skip(extra);
    return { value, runs: parts };
  }
}

export function sharedTable(chunks: Buffer[], fonts: readonly (string | undefined)[], budget: WorkbookBudget) {
  const cursor = new Segments(chunks, budget);
  const total = cursor.number(4), unique = cursor.number(4);
  if (unique > total) corruptLegacy('Invalid BIFF shared-string counts.');
  budget.add('sharedStrings', unique);
  const strings: SharedStringEntry[] = [];
  for (let i = 0; i < unique; i++) {
    if (!(i % 256)) budget.check();
    strings.push(cursor.unicode(fonts));
  }
  return strings;
}

// In a TxO, the text starts on the first CONTINUE record after the
// header. The formatting runs have their own continuation records.
export function textObjectString(data: Buffer, chunks: Buffer[], budget: WorkbookBudget) {
  requireBytes(data, 14);
  const count = data.readUInt16LE(10);
  if (count > 32767 || count > budget.maxTextChars) xlsxTooLarge('BIFF drawing text exceeds its text budget.');
  return new Segments([Buffer.alloc(0), ...chunks], budget).characters(count, 0);
}

export function continuedString(chunks: Buffer[], budget: WorkbookBudget): string {
  const result = new Segments(chunks, budget).unicode([]);
  return typeof result === 'string' ? result : result.value;
}

export function biffString(data: Buffer, start: number, length: number, version: number, codepage?: number): string {
  if (version < 0x600) {
    if (start + length > data.length) corruptLegacy('Truncated BIFF byte string.');
    return decodeBiffBytes(data.subarray(start, start + length), codepage);
  }
  if (!length) return '';
  const flags = data[start++];
  if (flags !== 0 && flags !== 1 || start + length * (1 + flags) > data.length) corruptLegacy('Invalid BIFF string.');
  return data.toString(flags ? 'utf16le' : 'latin1', start, start + length * (1 + flags));
}
