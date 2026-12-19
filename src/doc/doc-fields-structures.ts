import type { DocFieldPair, DocFieldSource } from './doc-fields-types.js';

export class DocFieldError extends Error {
  constructor(readonly code: string, message: string, readonly details: Record<string, unknown> = {}) { super(message); }
}

export type DocErrorFactory = (code: string, message: string, details?: Record<string, unknown>) => DocFieldError;

export const fieldError: DocErrorFactory = (code, message, details) => new DocFieldError('DOC_FIELD_' + code, message, details);
export const visibilityError: DocErrorFactory = (code, message, details) => new DocFieldError('DOC_FIELD_VISIBILITY_' + code, message, details);
export const eqError: DocErrorFactory = (code, message, details) => new DocFieldError('DOC_EQ_' + code, message, details);

export function needDocRange(data: Buffer, offset: number, byteLength: number, fail: DocErrorFactory, stream = 'WordDocument'): void {
  if (offset < 0 || byteLength < 0 || offset + byteLength > data.length) {
    if (fail === visibilityError) throw fail('RANGE_INVALID', 'Visibility structure exceeds its stream.', { offset, byteLength });
    throw fail('RANGE_INVALID', 'Structure extends outside its stream.', { stream, offset, byteLength });
  }
}

export function docU16(data: Buffer, offset: number, fail: DocErrorFactory, stream?: string): number {
  needDocRange(data, offset, 2, fail, stream);
  return data.readUInt16LE(offset);
}

export function docUpperBound(values: readonly number[], value: number): number {
  let lo = 0, hi = values.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (values[mid]! <= value) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

export function docCoordinates(data: Buffer, count: number): number[] {
  return Array.from({ length: count }, (_, index) => data.readUInt32LE(index * 4));
}

export function docIncreasing(values: readonly number[]): boolean {
  return values.every((value, index) => !index || values[index - 1]! < value);
}

export function readDocPlc(data: Buffer, stride: number, limit: number, fail: DocErrorFactory, name?: string): [number[], Buffer[]] {
  const vis = fail === visibilityError;
  const details = name ? { structure: name } : undefined;
  if (data.length < 4 || (data.length - 4) % (4 + stride)) {
    throw fail('PLC_INVALID', vis ? 'Visibility PLC length is invalid.' : 'PLC byte length is invalid.', details);
  }
  const count = (data.length - 4) / (4 + stride), base = 4 * (count + 1);
  if (count > limit) throw fail('BUDGET_EXCEEDED', vis ? 'Visibility PLC count exceeds its budget.' : 'PLC count exceeds its budget.',
    details ? { ...details, count } : undefined);
  const coordinates = docCoordinates(data, count + 1);
  if (!docIncreasing(coordinates)) {
    throw fail('PLC_INVALID', vis ? 'Visibility PLC coordinates are not increasing.' : 'PLC coordinates are not strictly increasing.', details);
  }
  return [coordinates, Array.from({ length: count }, (_, index) => data.subarray(base + index * stride, base + (index + 1) * stride))];
}

export function docFibFlags(document: Buffer, fail: DocErrorFactory): number {
  return docU16(document, 10, fail);
}

export class DocFieldStructures {
  readonly tableName: string;
  private readonly pairCount: number;
  private readonly pairBase: number;
  private readonly starts: number[];

  constructor(readonly document: Buffer, private readonly table: Buffer, readonly source: DocFieldSource,
    readonly fail: DocErrorFactory, flags: number) {
    this.tableName = flags & 0x0200 ? '1Table' : '0Table';
    let base = 34 + docU16(document, 32, fail) * 2;
    base += 2 + docU16(document, base, fail) * 4;
    this.pairCount = docU16(document, base, fail);
    this.pairBase = base + 2;
    needDocRange(document, this.pairBase, this.pairCount * 8, fail);
    this.starts = source.pieces.map(piece => piece.cpStart);
  }

  pair(index: number): [Buffer, DocFieldPair] {
    const vis = this.fail === visibilityError;
    if (index >= this.pairCount) throw this.fail('FIB_INVALID', vis ? 'Required formatting FIB pair is absent.' : 'Required FIB pair is absent.', { pairIndex: index });
    const base = this.pairBase + 8 * index, offset = this.document.readUInt32LE(base), byteLength = this.document.readUInt32LE(base + 4);
    needDocRange(this.table, offset, byteLength, this.fail, this.tableName);
    return [this.table.subarray(offset, offset + byteLength), { stream: this.tableName, offset, byteLength, pairIndex: index }];
  }

  pieceProperties(visitPrc: (data: Buffer, offset: number) => void): { prms: number[]; pcdFlags: number[]; prmOffset: number } {
    const vis = this.fail === visibilityError;
    const [clx, meta] = this.pair(33);
    if (this.source.clx.offset !== meta.offset || this.source.clx.byteLength !== clx.length) {
      throw this.fail('CLX_INVALID', vis ? 'Live piece metadata disagrees with CLX.' : 'Piece metadata and FIB CLX disagree.');
    }
    let cursor = 0;
    while (cursor < clx.length && clx[cursor] === 1) {
      const size = docU16(clx, cursor + 1, this.fail, this.tableName);
      needDocRange(clx, cursor + 3, size, this.fail, this.tableName);
      visitPrc(clx.subarray(cursor + 3, cursor + 3 + size), meta.offset + cursor + 3);
      cursor += 3 + size;
    }
    needDocRange(clx, cursor, 5, this.fail, this.tableName);
    if (clx[cursor] !== 2) throw this.fail('CLX_INVALID', vis ? 'CLX PCD table is inconsistent.' : 'CLX PCDT is absent.');
    const count = this.source.pieces.length, length = clx.readUInt32LE(cursor + 1);
    cursor += 5;
    if (length !== 4 + 12 * count || cursor + length !== clx.length) {
      throw this.fail('CLX_INVALID', vis ? 'CLX PCD table is inconsistent.' : 'CLX descriptor count disagrees with verified pieces.');
    }
    const base = cursor + 4 * (count + 1);
    return { prms: Array.from({ length: count }, (_, index) => clx.readUInt16LE(base + index * 8 + 6)),
      pcdFlags: Array.from({ length: count }, (_, index) => clx.readUInt16LE(base + index * 8)),
      prmOffset: meta.offset + base + 6 };
  }

  piece(cp: number) {
    const index = docUpperBound(this.starts, cp) - 1, piece = this.source.pieces[index];
    if (cp < 0 || cp >= this.source.mainChars || !piece || cp >= piece.cpEnd) {
      throw this.fail('CP_INVALID', this.fail === visibilityError
        ? 'Visibility CP is outside the live main story.' : 'Field CP is outside a live main-story text piece.', { cp });
    }
    return { index, piece, fc: piece.offset + (cp - piece.cpStart) * piece.width };
  }

  code(cp: number): number {
    const { piece, fc } = this.piece(cp);
    needDocRange(this.document, fc, piece.width, this.fail);
    return this.document.readUIntLE(fc, piece.width);
  }
}

export interface DocPrl {
  opcode: string;
  value: number;
  operandHex: string;
  streamOffset: number;
  lineSpacing?: Record<string, unknown>;
}

export const docSprmSize: readonly (number | undefined)[] = [1, 1, 2, 4, 2, 2, undefined, 3];
export const docHexOpcode = (opcode: number) => '0x' + opcode.toString(16).toUpperCase().padStart(4, '0');

// MS-DOC SHDOperand. Its length byte is part of the operand, and
// the ten bytes of shading data have no effect on object identity.
export function docShading(raw: Buffer, start: number, offset: number, fail: DocErrorFactory): DocPrl {
  needDocRange(raw, start, 11, fail);
  if (raw[start] !== 10) throw fail('SPRM_INVALID', 'Invalid character shading length.', { offset });
  return { opcode: docHexOpcode(0xCA71), value: 10, operandHex: raw.toString('hex', start, start + 11), streamOffset: offset };
}

export function docPrl(opcode: number, operand: Buffer, streamOffset: number, signed = false): DocPrl {
  return { opcode: docHexOpcode(opcode), operandHex: operand.toString('hex'),
    value: signed ? operand.readIntLE(0, operand.length) : operand.readUIntLE(0, operand.length), streamOffset };
}

export function docEvidenceBytes(value: unknown): number {
  const json = JSON.stringify(value);
  let string = false, spaces = 0;
  for (let index = 0; index < json.length; index++) {
    const char = json.charCodeAt(index);
    if (string && char === 92) index++;
    else if (char === 34) string = !string;
    else if (!string && (char === 44 || char === 58)) spaces++;
  }
  return Buffer.byteLength(json) + spaces;
}
