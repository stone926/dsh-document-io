import { docCoordinates, docIncreasing, docUpperBound, fieldError, needDocRange, visibilityError } from './doc-fields-structures.js';
import type { DocFieldConfig } from './doc-fields-types.js';

export type DocFkpKind = 'chpx' | 'papx';
type FkpPage = { ends: number[]; pointers: number[]; chunks: Map<number, { offset: number; data: Buffer }> };

export class DocFkp {
  private readonly pages = new Map<string, FkpPage>();

  constructor(private readonly document: Buffer, private readonly config: DocFieldConfig, private readonly mode: 'field' | 'visibility' | 'reading') {}

  private load(kind: DocFkpKind, pageNumber: number): FkpPage {
    const vis = this.mode !== 'field', fail = vis ? visibilityError : fieldError;
    const maxPages = (vis ? this.config.maxWordFieldVisibilityPages : this.config.maxWordFieldChpxPages) ?? 20_000;
    if (this.pages.size >= maxPages) throw fail('BUDGET_EXCEEDED', vis ? 'Formatting page cache exceeds its budget.' : 'CHPX page budget exceeded.', { maxPages });
    const pageOffset = pageNumber * 512;
    needDocRange(this.document, pageOffset, 512, fail);
    const page = this.document.subarray(pageOffset, pageOffset + 512), count = page[511]!;
    const code = vis ? 'FKP_INVALID' : 'CHPX_INVALID';
    if (!count || count > (kind === 'chpx' ? 0x65 : 0x1d)) {
      throw fail(code, vis ? 'Formatting page run count is invalid.' : 'CHPX FKP run count is invalid.', vis ? { pageNumber, kind } : { pageNumber });
    }
    const ends = docCoordinates(page, count + 1);
    if (!docIncreasing(ends) || ends[ends.length - 1]! > this.document.length) {
      throw fail(code, vis ? 'Formatting page text ranges are invalid.' : 'CHPX FKP text ranges are invalid.', { pageNumber });
    }
    const start = 4 * (count + 1), stride = kind === 'chpx' ? 1 : 13;
    const pointers = Array.from({ length: count }, (_, index) => page[start + index * stride]! * 2);
    const chunks = new Map<number, { offset: number; data: Buffer }>();
    let end = start + count * stride;
    for (const pointer of [...new Set(pointers)].filter(value => value > 0).sort((left, right) => left - right)) {
      const size = page[pointer]!;
      if (!vis && (pointer < end || pointer + 1 + size > 511)) {
        throw fail(code, 'CHPX property ranges overlap or exceed their FKP.', { pageNumber, offset: pointer });
      }
      if (pointer < end) throw fail(code, 'Formatting property chunks overlap their index or another chunk.');
      let offset = pointer + 1, length = size;
      if (kind === 'papx') {
        if (!size) {
          needDocRange(page.subarray(0, 511), pointer, 2, fail);
          if (!page[pointer + 1]) throw fail(code, 'Extended PAPX size must be nonzero.');
          offset = pointer + 2;
          length = 2 * page[pointer + 1]!;
        } else {
          length = 2 * size - 1;
        }
      }
      needDocRange(page.subarray(0, 511), offset, length, fail);
      end = offset + length;
      chunks.set(pointer, { data: page.subarray(offset, end), offset: pageOffset + offset });
    }
    return { ends, pointers, chunks };
  }

  private page(kind: DocFkpKind, pageNumber: number): FkpPage {
    const key = kind + ':' + pageNumber;
    let page = this.pages.get(key);
    if (!page) {
      page = this.load(kind, pageNumber);
      this.pages.set(key, page);
    }
    return page;
  }

  *characterRuns(pageNumber: number) {
    const { ends, pointers, chunks } = this.load('chpx', pageNumber);
    for (const [index, pointer] of pointers.entries()) {
      const chunk = chunks.get(pointer);
      if (chunk) yield { start: ends[index]!, end: ends[index + 1]!, ...chunk };
    }
  }

  format(kind: DocFkpKind, pageNumber: number, cp: number, fc: number, width: number) {
    const vis = this.mode !== 'field', fail = vis ? visibilityError : fieldError;
    const { ends, pointers, chunks } = this.page(kind, pageNumber), runIndex = docUpperBound(ends, fc) - 1;
    if (runIndex < 0 || runIndex >= pointers.length || fc + width > ends[runIndex + 1]!) {
      if (vis) throw fail('FKP_INVALID', 'Character does not fit a formatting run.', { cp });
      throw fail('CHPX_INVALID', 'Character does not fit one CHPX run.', { cp, fc });
    }
    const pointer = pointers[runIndex]!, fcRange = [ends[runIndex]!, ends[runIndex + 1]!] as [number, number];
    if (kind === 'papx' && ((!pointer && this.mode !== 'reading') || fcRange[1] !== fc + width)) {
      throw fail('PARAGRAPH_UNSUPPORTED', 'PAPX does not end exactly after its paragraph mark.', { cp });
    }
    if (!vis && !pointer) throw fail('CHPX_INVALID', 'CHPX property range is missing or overlaps its index.', { pageNumber, runIndex });
    const pageOffset = pageNumber * 512;
    const { data, offset } = chunks.get(pointer) ?? { data: EMPTY, offset: pageOffset };
    return { runIndex, fcRange, data, offset, pageOffset };
  }
}

const EMPTY = Buffer.alloc(0);
