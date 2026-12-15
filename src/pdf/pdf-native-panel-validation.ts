import { DocumentError } from '../errors.js';
import type { InlineSourceRanges } from './pdf-native-inline-order.js';
import { projectPdfLineText } from './pdf-native-line-text.js';
import { renderPdfInlineStyles, validPdfInlineStyles } from './pdf-native-inline-styles.js';
import type { PdfProjectionPolicy } from './pdf-native-policy.js';
import { decodePdfPuaFragment } from './pdf-native-pua.js';
import { pdfSourceLines, pdfWhitespaceOnly, type PdfOffsetRange } from './pdf-native-source.js';

function requirePanel(condition: unknown): asserts condition {
  if (!condition) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'PDF panel source evidence is inconsistent.');
}

function bounds(mapping: Record<string, unknown>) {
  const box = mapping.bbox;
  requirePanel(Array.isArray(box) && box.length === 4 && box.every(value => typeof value === 'number' && Number.isFinite(value))
    && box[0] <= box[2] && box[1] <= box[3] && mapping.coordinateOrigin === 'TOPLEFT' && mapping.unit === 'pdf-point');
  return box;
}

export class PdfPanelValidation {
  private readonly source: string[];
  private readonly sourceLineOffsets: number[];
  private readonly coverage = new Map<number, PdfOffsetRange[]>();
  private previous?: { line: number; start: number; end: number; reordered: boolean };
  private projected?: ReturnType<typeof projectPdfLineText>;
  private frames = 0;
  private current?: { box: number[]; hasContent: boolean };

  constructor(text: string, private readonly count: number, private readonly policy: PdfProjectionPolicy,
    private readonly decoded: ReadonlyMap<number, string>) {
    requirePanel(Number.isSafeInteger(count) && count >= 3 && count <= 128);
    this.source = pdfSourceLines(text);
    this.sourceLineOffsets = [0, ...Array.from(text.matchAll(/\r\n?|\n/g), match => match.index + match[0].length)];
  }

  private finishFragment() {
    requirePanel(!this.projected || this.projected.next().done);
    this.projected = undefined;
  }

  marker(mapping: Record<string, unknown>, reading: string) {
    this.finishFragment();
    requirePanel(!this.current || this.current.hasContent);
    const panel = ++this.frames;
    requirePanel(mapping.panel === panel && reading === `[panel ${panel}]`);
    const box = bounds(mapping);
    requirePanel(box[0] < box[2] && box[1] < box[3]);
    this.current = { box, hasContent: false };
    this.previous = undefined;
  }

  fragment(mapping: Record<string, unknown>, sourceLine: number | undefined, continued: boolean, reading: string) {
    const range = mapping.sourceRangeUtf16;
    requirePanel(sourceLine !== undefined && Number.isSafeInteger(sourceLine) && sourceLine >= 1 && sourceLine <= this.source.length
      && Array.isArray(range) && range.length === 2 && range.every(Number.isSafeInteger) && range[0] >= 0
      && range[0] < range[1] && range[1] <= this.source[sourceLine - 1]!.length
      && mapping.bboxScope === 'source-native-line-fragment' && mapping.contentLayer === (mapping.panel === undefined ? 'page-margin' : 'body'));
    const [start, end] = range;
    const raw = this.source[sourceLine - 1]!;
    const inline = mapping.inlineSourceRangesUtf16 as InlineSourceRanges | undefined;
    const reordered = Array.isArray(mapping.rules) && mapping.rules.includes('horizontal-glyph-order');
    requirePanel(inline === undefined || !continued && start === 0 && end === raw.length);
    const crossedPair = /[\ud800-\udbff][\udc00-\udfff]/;
    requirePanel((start === 0 || !crossedPair.test(raw.slice(start - 1, start + 1))) && !crossedPair.test(raw.slice(end - 1, end + 1)));
    const box = bounds(mapping);
    if (mapping.panel !== undefined) {
      const frame = this.current?.box;
      requirePanel(frame && mapping.panel === this.frames && box[0] >= frame[0]! && box[1] >= frame[1]!
        && box[2] <= frame[2]! && box[3] <= frame[3]!);
      this.current!.hasContent = true;
    } else requirePanel(!this.current || this.current.hasContent && this.frames === this.count);
    if (continued) requirePanel(this.previous?.line === sourceLine && this.previous.start === start && this.previous.end === end
      && this.previous.reordered === reordered);
    else {
      this.finishFragment();
      const decode = (from: number, to: number) => decodePdfPuaFragment(raw.slice(from, to),
        this.sourceLineOffsets[sourceLine - 1]! + from, this.decoded);
      const input = inline?.map(([from, to]) => decode(from, to)).join('') ?? decode(start, end);
      const styles = mapping.inlineStyles;
      requirePanel(styles === undefined || validPdfInlineStyles(styles, input));
      this.projected = projectPdfLineText(renderPdfInlineStyles(input, styles ?? []).text, this.policy, true);
      const covered = this.coverage.get(sourceLine);
      if (covered) covered.push([start, end]);
      else this.coverage.set(sourceLine, [[start, end]]);
    }
    const projected = this.projected?.next();
    requirePanel(projected && !projected.done && projected.value.value === reading && projected.value.continued === continued);
    this.previous = { line: sourceLine, start, end, reordered };
  }

  finish() {
    this.finishFragment();
    requirePanel(this.frames === this.count && this.current?.hasContent);
    for (const [i, line] of this.source.entries()) {
      let offset = 0;
      const ranges = this.coverage.get(i + 1) ?? [];
      for (const [start, end] of ranges.sort((first, second) => first[0] - second[0])) {
        requirePanel(start >= offset && pdfWhitespaceOnly(line.slice(offset, start)));
        offset = end;
      }
      requirePanel(pdfWhitespaceOnly(line.slice(offset)));
    }
  }
}
