import type { PdfPageIndexEntry, PdfTextSelection, TextResource } from '../resource-types.js';
import type { ContentMode } from '../resource-uri.js';
import type { PdfStructure } from './pdf-structure.js';

export function pdfHiddenSummary(
  hiddenLineCount: number,
  structure: PdfStructure | undefined,
  page?: number,
): { count: number; summary?: string } {
  const hiddenLayers = page === undefined ? (structure?.hiddenLayers?.length ?? 0) : 0;
  let hiddenForms = 0, hiddenAnnots = 0;
  for (const item of structure?.annotations ?? []) {
    if (!item.hidden) continue;
    if (page !== undefined && item.page !== page) continue;
    if (item.type === 'Widget') hiddenForms++;
    else hiddenAnnots++;
  }
  const count = hiddenLineCount + hiddenLayers + hiddenForms + hiddenAnnots;
  if (!count) return { count: 0 };
  const parts: string[] = [];
  if (hiddenLineCount) parts.push(`${hiddenLineCount} invisible text line${hiddenLineCount === 1 ? '' : 's'}`);
  if (hiddenLayers) parts.push(`${hiddenLayers} hidden layer${hiddenLayers === 1 ? '' : 's'}`);
  if (hiddenForms) parts.push(`${hiddenForms} hidden form field${hiddenForms === 1 ? '' : 's'}`);
  if (hiddenAnnots) parts.push(`${hiddenAnnots} hidden annotation${hiddenAnnots === 1 ? '' : 's'}`);
  return { count, summary: parts.join(', ') };
}

export function buildPdfContentLines(
  allLines: readonly string[],
  pages: readonly PdfPageIndexEntry[],
  hiddenLineSet: ReadonlySet<number>,
  structure: PdfStructure | undefined,
  mode: ContentMode,
  singlePage?: number,
): { lines: string[]; pageSpans: { page: number; startLine: number; endLine: number }[] } {
  const targetPages = singlePage !== undefined
    ? pages.filter(p => p.page === singlePage)
    : pages;
  const lines: string[] = [];
  const pageSpans: { page: number; startLine: number; endLine: number }[] = [];

  if (mode === 'visible') {
    for (const entry of targetPages) {
      const startLine = lines.length + 1;
      for (let n = entry.startLine; n <= entry.endLine; n++) {
        if (hiddenLineSet.has(n)) continue;
        lines.push(allLines[n - 1]!);
      }
      if (lines.length >= startLine) {
        pageSpans.push({ page: entry.page, startLine, endLine: lines.length });
      }
    }
    return { lines, pageSpans };
  }

  if (mode === 'all') {
    for (const entry of targetPages) {
      const startLine = lines.length + 1;
      for (let n = entry.startLine; n <= entry.endLine; n++) {
        const text = allLines[n - 1]!;
        lines.push(hiddenLineSet.has(n) ? `[hidden text] ${text}` : text);
      }
      pageSpans.push({ page: entry.page, startLine, endLine: lines.length });
    }
    if (singlePage === undefined && structure?.hiddenLayers?.length) {
      lines.push(`[Hidden PDF layers (OCG): ${structure.hiddenLayers.join(', ')}]`);
    }
    return { lines, pageSpans };
  }

  // mode === 'hidden'
  for (const entry of targetPages) {
    const pageHidden: string[] = [];
    for (let n = entry.startLine; n <= entry.endLine; n++) {
      if (hiddenLineSet.has(n)) pageHidden.push(`[hidden text] ${allLines[n - 1]!}`);
    }
    for (const item of structure?.annotations ?? []) {
      if (!item.hidden || item.page !== entry.page) continue;
      if (item.type === 'Widget') {
        pageHidden.push(`[hidden form] ${item.name} = ${item.displayValue ?? item.value ?? '[unset]'}`);
      } else if (item.type === 'Link') {
        pageHidden.push(`[hidden link] ${item.uri ?? `pages/${item.destination}/reading.txt`}${item.contents ? ` · ${item.contents}` : ''}`);
      } else {
        pageHidden.push(`[hidden ${item.type}] ${[item.author, item.contents].filter(Boolean).join(' · ')}`);
      }
    }
    if (!pageHidden.length) continue;
    const startLine = lines.length + 1;
    lines.push(`[page ${entry.page}]`, ...pageHidden);
    pageSpans.push({ page: entry.page, startLine, endLine: lines.length });
  }
  if (singlePage === undefined) {
    for (const item of structure?.annotations ?? []) {
      if (!item.hidden || item.page !== undefined) continue;
      if (item.type === 'Widget') {
        lines.push(`[hidden form] ${item.name} = ${item.displayValue ?? item.value ?? '[unset]'}`);
      }
    }
    if (structure?.hiddenLayers?.length) {
      lines.push(`[Hidden PDF layers (OCG): ${structure.hiddenLayers.join(', ')}]`);
    }
  }
  if (!lines.length) {
    lines.push(singlePage !== undefined ? '(No hidden content on this page)' : '(No hidden content in this document)');
  }
  return { lines, pageSpans };
}

export function pdfHiddenLinesInRange(selection: PdfTextSelection, startLine: number, endLine: number): number[] {
  if (!selection.hiddenLines?.length) return [];
  return selection.hiddenLines.filter(line => line >= startLine && line <= endLine);
}

export function buildPdfTextView(
  base: TextResource,
  lines: string[],
  pageSpans: { page: number; startLine: number; endLine: number }[],
  mode: ContentMode,
): TextResource {
  const exactCoverage = pageSpans.length > 0
    && pageSpans[0]!.startLine === 1
    && pageSpans.at(-1)!.endLine === lines.length
    && pageSpans.every((span, i) => i === 0 || span.startLine === pageSpans[i - 1]!.endLine + 1);
  const total = base.pageSpans?.length ?? base.units?.total ?? pageSpans.length;
  return {
    ...base,
    lines,
    pdfSlice: undefined,
    pageSpans: exactCoverage ? pageSpans : undefined,
    units: !exactCoverage && pageSpans.length
      ? { kind: 'page', total, spans: pageSpans.map(s => ({ unit: s.page, startLine: s.startLine, endLine: s.endLine })) }
      : undefined,
    selection: `${base.selection ?? 'PDF'} (${mode})`,
  };
}
