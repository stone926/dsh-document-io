import { createHash } from 'node:crypto';

export type EquationFacts = Record<string, unknown>;
export interface EquationDiagnostic extends EquationFacts { code: string; message: string; offset: number }
export interface EquationRange extends EquationFacts {
  offset: number; byteLength: number; sha256: string; previewHex: string; previewTruncated: boolean;
}
export interface DecodedEquation {
  text: string;
  diagnostics: EquationDiagnostic[];
  sourceCoverage: 'partial' | 'accounted';
  provenance: EquationFacts & {
    uninterpretedRanges: EquationRange[];
    ignoredZeroTailRange?: EquationRange | null;
    ignoredDwordSlackRange?: EquationRange;
  };
}

export class EquationError extends Error {
  streamOffset?: number;
  constructor(readonly code: string, message: string, readonly offset = 0) { super(message); }
}
export const equationHash = (data: Uint8Array) => createHash('sha256').update(data).digest('hex');
export function equationRange(data: Buffer, offset: number, length = data.length - offset): EquationRange {
  const bytes = data.subarray(offset, offset + length);
  return { offset, byteLength: bytes.length, sha256: equationHash(bytes), previewHex: bytes.subarray(0, 32).toString('hex'),
    previewTruncated: bytes.length > 32 };
}

export class EquationReader {
  pos = 0;
  readonly diagnostics: EquationDiagnostic[] = [];
  readonly records: Record<number, number> = {};
  failureStart?: number;

  constructor(readonly data: Buffer, private readonly format: string, private readonly invalid: string) {}
  take(count: number): Buffer {
    if (count < 0 || count > this.data.length - this.pos) {
      throw new EquationError(this.invalid, `Truncated ${this.format}: need ${count} byte(s)`, this.pos);
    }
    const start = this.pos;
    this.pos += count;
    return this.data.subarray(start, this.pos);
  }
  u8() { return this.take(1)[0]!; }
  u16() { return this.take(2).readUInt16LE(); }
  u32() { return this.take(4).readUInt32LE(); }
  warn(code: string, message: string, offset: number, details?: EquationFacts) {
    this.diagnostics.push({ code, message, offset, ...details });
  }
  counted(tag: number) { this.records[tag] = (this.records[tag] ?? 0) + 1; }
  failure(error: unknown, start: number) {
    if (!(error instanceof EquationError)) throw error;
    this.warn(error.code, error.message, error.offset);
    this.failureStart = start;
    return `${error.code} at byte ${error.offset}`;
  }
}
