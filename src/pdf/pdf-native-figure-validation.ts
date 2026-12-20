import { fractionBounds } from './pdf-native-fraction-layout.js';
import { rowTokens, validShapeRow, type ShapeRowLayout } from './pdf-native-shape-rows.js';
import { hasInvalidUtf16 } from './pdf-native-diagnostics.js';
import { DocumentError } from '../errors.js';
import { PDF_FIGURE_GAP, figureJoiners, validFractionParts, type PdfFigureLabel } from './pdf-native-figure-labels.js';
import { pdfWhitespaceOnly, type PdfOffsetRange } from './pdf-native-source.js';

function check(condition: unknown): asserts condition {
  if (!condition) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'PDF figure label evidence is inconsistent.');
}

function inside(box: unknown, bounds: readonly number[]) {
  return Array.isArray(box) && box.length === 4 && box.every(Number.isFinite)
    && box[0] >= bounds[0]! && box[1] >= bounds[1]! && box[2] <= bounds[2]! && box[3] <= bounds[3]!
    && box[0] < box[2] && box[1] < box[3];
}

export class PdfFigureValidation {
  private readonly coverage = new Map<number, PdfOffsetRange[]>();
  private last?: { sources: number[]; text: string };

  private readonly range: PdfOffsetRange;
  private readonly diagrams: boolean;

  constructor(private readonly lines: string[], range?: unknown) {
    this.diagrams = range === undefined;
    if (this.diagrams) { this.range = [1, lines.length + 1]; return; }
    check(Array.isArray(range) && range.length === 2 && range.every(Number.isSafeInteger)
      && range[0] >= 1 && range[1] > range[0] && range[1] <= lines.length + 1);
    this.range = [range[0], range[1]];
  }

  row(mapping: Record<string, unknown>, continued: boolean) {
    check(mapping.bboxScope === 'source-figure-labels' && Array.isArray(mapping.bbox)
      && mapping.transformationScope === 'source-line-before-wrap' && mapping.inlineSourceRangesUtf16 === undefined
      && mapping.puaMappings === undefined && mapping.unmappedPuaMarkers === undefined && mapping.glyphReadings === undefined);
    if (continued) {
      check(this.last && mapping.figureLabels === undefined && mapping.sourceLine === this.last.sources[0]);
      return this.last;
    }
    const labels = mapping.figureLabels;
    check(Array.isArray(labels) && labels.length);
    const layout = mapping.diagram as ShapeRowLayout | undefined;
    if (this.diagrams) check(layout && validShapeRow(layout, labels.length));
    else check(layout === undefined);
    const sources = new Set<number>();
    let previous = -Infinity;
    const content: string[] = [];
    for (const item of labels as PdfFigureLabel[]) {
      check(item && inside(item.bbox, mapping.bbox) && (layout || item.bbox[0] >= previous) && Array.isArray(item.spans));
      previous = item.bbox[2];
      const fraction = item.fractionBar !== undefined;
      if (layout) check(!fraction && item.spans.length === 1);
      check(fraction ? item.spans.length === 4 && inside(item.fractionBar, item.bbox)
        : item.spans.length === 1 || item.spans.length === 2);
      const parts = [];
      for (const span of item.spans) {
        check(Array.isArray(span) && span.length === 3 && span.every(Number.isSafeInteger));
        const [line, start, end] = span;
        const raw = this.lines[line - 1];
        check(line >= this.range[0] && line < this.range[1] && raw && start >= 0 && start < end && end <= raw.length);
        const fragment = raw.slice(start, end);
        check(fragment.trim() === fragment && !hasInvalidUtf16(fragment));
        const ranges = this.coverage.get(line) ?? [];
        ranges.push([start, end]);
        this.coverage.set(line, ranges);
        sources.add(line);
        parts.push(fragment);
      }
      if (fraction) check(validFractionParts(parts));
      else if (parts.length === 2) check(item.spans[0]![0] === item.spans[1]![0]
        && /^\p{L}$/u.test(parts[0]!) && /^[\p{L}\p{N}]$/u.test(parts[1]!));
      const separators = figureJoiners(parts.length, fraction);
      content.push(parts.map((part, index) => separators[index]! + part).join(''));
    }
    if (layout?.fractions) check(fractionBounds(layout.fractions, labels));
    const tokens = layout && rowTokens(layout, content);
    check(!layout || tokens);
    const data = { sources: [...sources], text: tokens
      ? tokens.map(({ i, before, after }) => before + content[i]! + after).join('') : content.join(PDF_FIGURE_GAP) };
    check(mapping.sourceLine === data.sources[0]);
    this.last = data;
    return data;
  }

  finish() {
    const lines = [...this.coverage.keys()].sort((a, b) => a - b);
    check(this.diagrams || lines.length === this.range[1] - this.range[0]);
    for (const line of lines) {
      const text = this.lines[line - 1]!;
      let previous = 0;
      for (const [start, end] of this.coverage.get(line)!.sort((a, b) => a[0] - b[0])) {
        check(start >= previous && pdfWhitespaceOnly(text.slice(previous, start)));
        previous = end;
      }
      check(pdfWhitespaceOnly(text.slice(previous)));
    }
    return lines;
  }
}
