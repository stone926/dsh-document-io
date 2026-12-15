import type { Kf8Chapter } from '@lingo-reader/mobi-parser';
import { DocumentError } from '../errors.js';

export interface Kf8LinkFragment {
  section: string;
  start: number;
  length: number;
}

export class Kf8Text {
  private readonly starts: number[] = [0];

  constructor(private readonly records: readonly Buffer[]) {
    for (const record of records) this.starts.push(this.starts.at(-1)! + record.length);
  }

  range(start: number, end: number): Buffer {
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start || end > this.starts.at(-1)!) {
      throw new DocumentError('DOCUMENT_CORRUPT', 'KF8 text range exceeds verified records.', { backend: 'node-ebook' });
    }
    if (start === end) return Buffer.alloc(0);
    let low = 0, high = this.records.length;
    while (high - low > 1) {
      const middle = low + high >>> 1;
      if (this.starts[middle]! <= start) low = middle;
      else high = middle;
    }
    const parts: Buffer[] = [];
    for (let index = low; this.starts[index]! < end; index++) {
      const recordStart = this.starts[index]!;
      parts.push(this.records[index]!.subarray(Math.max(0, start - recordStart), end - recordStart));
    }
    return parts.length === 1 ? parts[0]! : Buffer.concat(parts, end - start);
  }

  chapter(chapter: Kf8Chapter, bodyEnd: number, maxBytes: number, maxFragments: number,
    fragments: Map<number, Kf8LinkFragment | null>): Buffer {
    const { skel, frags, length } = chapter;
    const valid = [skel.offset, skel.length, length].every(Number.isSafeInteger) && skel.offset >= 0 && skel.length >= 0
      && length > 0 && skel.length <= length && skel.offset + length <= bodyEnd && skel.numFrag === frags.length;
    if (!valid) throw new DocumentError('DOCUMENT_CORRUPT', 'KF8 chapter bounds are invalid.', { backend: 'node-ebook' });
    if (length > maxBytes || frags.length > maxFragments) {
      throw new DocumentError('DOCUMENT_TOO_LARGE', 'KF8 chapter exceeds its byte or fragment budget.', { backend: 'node-ebook' });
    }
    let assembled = skel.length, previousEnd = 0, inOrder = true;
    for (const fragment of frags) {
      const start = skel.length + fragment.offset, insertion = fragment.insertOffset - skel.offset;
      if (![fragment.index, fragment.offset, fragment.length, fragment.insertOffset].every(Number.isSafeInteger)
        || fragment.index < 0 || fragment.offset < 0 || fragment.length < 0 || start + fragment.length > length
        || insertion < 0 || insertion > assembled || assembled + fragment.length > length) {
        throw new DocumentError('DOCUMENT_CORRUPT', 'KF8 fragment bounds are invalid.', { backend: 'node-ebook' });
      }
      if (insertion < previousEnd) inOrder = false;
      previousEnd = insertion + fragment.length;
      assembled += fragment.length;
      fragments.set(fragment.index, fragments.has(fragment.index) ? null : {
        section: chapter.id, start: skel.offset + start, length: fragment.length,
      });
    }
    if (assembled !== length) throw new DocumentError('DOCUMENT_CORRUPT', 'KF8 chapter size does not match its fragments.', { backend: 'node-ebook' });
    const raw = this.range(skel.offset, skel.offset + length);
    if (!frags.length) return raw;
    const result = Buffer.allocUnsafe(length);
    if (inOrder) {
      let copiedSkeleton = 0, written = 0;
      for (const fragment of frags) {
        const insertion = fragment.insertOffset - skel.offset;
        const through = copiedSkeleton + insertion - written;
        raw.copy(result, written, copiedSkeleton, through);
        const start = skel.length + fragment.offset;
        raw.copy(result, insertion, start, start + fragment.length);
        copiedSkeleton = through;
        written = insertion + fragment.length;
      }
      raw.copy(result, written, copiedSkeleton, skel.length);
    } else {
      raw.copy(result, 0, 0, skel.length);
      let written = skel.length;
      for (const fragment of frags) {
        const insertion = fragment.insertOffset - skel.offset, start = skel.length + fragment.offset;
        result.copyWithin(insertion + fragment.length, insertion, written);
        raw.copy(result, insertion, start, start + fragment.length);
        written += fragment.length;
      }
    }
    return result;
  }
}
