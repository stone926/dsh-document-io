import type { Rectangle } from '../grid-types.js';
import type { CfbStream } from '../cfb/cfb-file.js';
import { corruptLegacy, encryptedLegacy } from '../office/legacy-office-errors.js';
import { MAX_RECORDS } from './legacy-xls.js';
import { WorkbookBudget, xlsxTooLarge } from './xlsx-budget.js';

export interface BiffRecord {
  type: number;
  offset: number;
  data: Buffer;
}

export const BOF = 0x0809, EOF = 0x000a, CONTINUE = 0x003c;

export function requireBytes(data: Buffer, length: number) {
  if (data.length < length) corruptLegacy('Truncated BIFF record.');
}

export class BiffReader {
  private scanned = 0;
  constructor(readonly stream: CfbStream, readonly budget: WorkbookBudget) {}

  header(at: number, end = this.stream.size): { type: number; next: number } {
    if (at < 0 || at + 4 > end || end > this.stream.size) corruptLegacy('Invalid BIFF substream boundary.');
    const bytes = this.stream.read(at, 4);
    const type = bytes.readUInt16LE(0), size = bytes.readUInt16LE(2);
    if (size > 8224 || at + 4 + size > end) corruptLegacy('BIFF record crosses its substream boundary.');
    if (type === 0x002f) encryptedLegacy('Encrypted BIFF workbooks are unsupported.');
    if (++this.scanned > MAX_RECORDS) xlsxTooLarge('BIFF record count exceeds the workbook limit.');
    if (!(this.scanned % 256)) this.budget.check();
    return { type, next: at + 4 + size };
  }

  // A worksheet can contain chart substreams. Consume them to their own EOF
  // without attributing the chart's cells to the parent grid.
  *records(start: number, end = this.stream.size, nested?: (child: BiffRecord) => void): Generator<BiffRecord> {
    let depth = 0;
    for (let offset = start; offset < end;) {
      const { type, next } = this.header(offset, end);
      if (!depth && type !== BOF) corruptLegacy('Missing BIFF substream BOF.');
      if (type === BOF && ++depth > this.budget.maxDepth) xlsxTooLarge('Nested BIFF substreams exceed the depth budget.');
      if (depth === 1 || depth === 2 && nested) {
        const record = { type, offset, data: this.stream.read(offset + 4, next - offset - 4) };
        if (depth === 1) yield record;
        else nested!(record);
      }
      if (type === EOF && --depth === 0) return;
      offset = next;
    }
    corruptLegacy('Missing BIFF substream EOF.');
  }
}

export function continued(first: BiffRecord, iterator: Iterator<BiffRecord>) {
  const chunks = [first.data];
  let item = iterator.next();
  while (!item.done && item.value.type === CONTINUE) {
    chunks.push(item.value.data);
    item = iterator.next();
  }
  return { chunks, next: item };
}

export function biffRectangle(data: Buffer, pos: number, short = false): Rectangle {
  requireBytes(data, pos + (short ? 6 : 8));
  const firstRow = data.readUInt16LE(pos) + 1, lastRow = data.readUInt16LE(pos + 2) + 1;
  const firstCol = (short ? data[pos + 4]! : data.readUInt16LE(pos + 4)) + 1;
  const lastCol = (short ? data[pos + 5]! : data.readUInt16LE(pos + 6)) + 1;
  if (lastCol > 256 || firstRow > lastRow || firstCol > lastCol) corruptLegacy('Invalid BIFF record range.');
  return { firstRow, lastRow, firstCol, lastCol };
}
