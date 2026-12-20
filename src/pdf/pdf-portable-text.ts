import { CONTINUATION_PREFIX } from '../inline-markup.js';
import { escapeHtml } from '../resource-projection-utils.js';
import { escapePortableMarkdown, preformattedHtml } from '../portable-text.js';
import { renderPdfInlineStyles, validPdfInlineStyles } from './pdf-native-inline-styles.js';
import { pdfSourceLineOffsets } from './pdf-native-projected-glyphs.js';
import { pdfSourceLines } from './pdf-native-source.js';
import { PdfFigureValidation } from './pdf-native-figure-validation.js';
import { portablePdfTable } from './pdf-portable-table.js';

interface Mapping {
  page: number;
  origin?: string;
  rules?: string[];
  sourceLine?: unknown;
  inlineStyles?: unknown;
  [key: string]: unknown;
}

function logicalLines(lines: readonly string[], mappings: readonly Mapping[]) {
  const entries: { text: string; map: Mapping }[] = [];
  for (const [i, value] of lines.entries()) {
    const map = mappings[i]!, previous = entries.at(-1);
    if (map.rules?.includes('generated-continuation-prefix') && value.startsWith(CONTINUATION_PREFIX)
      && previous?.map.page === map.page && previous.map.sourceLine === map.sourceLine && previous.map.rules?.includes('line-wrap')) {
      let text = value.slice(CONTINUATION_PREFIX.length);
      if (map.rules.some(rule => ['reserved-continuation-marker', 'reserved-page-marker', 'reserved-figure-marker', 'reserved-panel-marker'].includes(rule))) text = text.replace('\\[', '[');
      previous.text += text;
    } else entries.push({ text: map.rules?.includes('reserved-continuation-marker') && value.startsWith('\\' + CONTINUATION_PREFIX)
      ? value.slice(1) : value, map });
  }
  return entries;
}

function sourceInput(mapping: Mapping, lines: string[]) {
  if (typeof mapping.sourceLine !== 'number') return;
  if (mapping.figureLabels !== undefined) {
    const validator = new PdfFigureValidation(lines, mapping.diagram === undefined ? [1, lines.length + 1] : undefined);
    return validator.row(mapping, false).text;
  }
  if (Array.isArray(mapping.mergedSourceLines) && Array.isArray(mapping.mergedJoiners)) {
    const join = mapping.mergedJoiners;
    return mapping.mergedSourceLines.map((n, i) => (join[i - 1] ?? '') + lines[n - 1]).join('');
  }
  const text = lines[mapping.sourceLine - 1];
  if (text && Array.isArray(mapping.inlineSourceRangesUtf16)) {
    return mapping.inlineSourceRangesUtf16.map(([a, b]) => text.slice(a, b)).join('');
  }
  if (text && Array.isArray(mapping.sourceRangeUtf16)) return text.slice(mapping.sourceRangeUtf16[0], mapping.sourceRangeUtf16[1]);
  return text;
}

export function pdfPortableText(format: 'html' | 'markdown', title: string, lines: readonly string[],
  mappings: readonly Mapping[], pages: readonly { page: number; text: string }[]): string {
  const raw = new Map(pages.map(p => [p.page, p.text]));
  let previous: number | undefined, source: string[] = [], offsets: number[] = [];
  const entries = logicalLines(lines, mappings);
  const output: string[] = [];
  for (let i = 0; i < entries.length; i++) {
    const { text: line, map } = entries[i]!;
    const { inlineStyles, page, rules } = map;
    if (previous !== page) {
      previous = page;
      source = pdfSourceLines(raw.get(page) ?? '');
      offsets = pdfSourceLineOffsets(raw.get(page) ?? '');
    }
    if (rules?.includes('ruled-table-row')) {
      let end = i + 1;
      while (entries[end]?.map.page === page && entries[end]!.map.rules?.includes('ruled-table-row')) end++;
      const group = entries.slice(i, end);
      const result = portablePdfTable(group, raw.get(page) ?? '', source, offsets);
      if (result) {
        output.push(format === 'html' ? '</pre>\n' + result.table + '<pre>' : '\n' + result.table, ...result.notes);
      } else {
        for (const item of group) output.push(format === 'html' ? escapeHtml(item.text) : escapePortableMarkdown(item.text));
      }
      i = end - 1;
      continue;
    }
    if (map.origin === 'source' && (rules?.includes('inline-style-annotation') || rules?.includes('reserved-inline-style-marker'))) {
      const input = sourceInput(map, source);
      const styles = inlineStyles ?? [];
      // Authored tags are text. Recreate only styles which round-trip
      // through their recorded source spans to the actual reading.
      if (input && (validPdfInlineStyles(styles, input) || Array.isArray(styles) && !styles.length)
        && (format === 'html' || styles.some(s => s.kind === 'underDot' || s.kind === 'red') || rules.includes('reserved-inline-style-marker'))
        && renderPdfInlineStyles(input, styles).text === line) {
        output.push(renderPdfInlineStyles(input, styles, [], escapeHtml).text);
        continue;
      }
    }
    output.push(format === 'html' ? escapeHtml(line) : escapePortableMarkdown(line));
  }
  const body = output.join('\n') + (output.length ? '\n' : '');
  return format === 'html' ? preformattedHtml(body, title) : body;
}
