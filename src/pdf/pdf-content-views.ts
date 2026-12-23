import { pdfFormReading } from './pdf-annotation-reading.js';
import type { LineBlock } from '../grid-types.js';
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

function rebasePdfBlocks(sourceBlocks: readonly LineBlock[] | undefined, oldToNew: ReadonlyMap<number, number>): LineBlock[] {
  if (!sourceBlocks?.length || !oldToNew.size) return [];
  const blocks: LineBlock[] = [];
  for (const block of sourceBlocks) {
    if (block.startLine === block.endLine) {
      const mapped = oldToNew.get(block.startLine);
      if (mapped !== undefined) blocks.push({ ...block, startLine: mapped, endLine: mapped });
      continue;
    }
    let startLine = 0;
    let endLine = 0;
    for (let n = block.startLine; n <= block.endLine; n++) {
      const mapped = oldToNew.get(n);
      if (mapped === undefined) continue;
      if (!startLine) startLine = mapped;
      endLine = mapped;
    }
    if (!startLine) continue;
    const { marker, ...rest } = block;
    blocks.push({
      ...rest,
      startLine,
      endLine,
      ...(marker && oldToNew.has(block.startLine) ? { marker } : {}),
    });
  }
  return blocks;
}

export function buildPdfContentLines(
  allLines: readonly string[],
  pages: readonly PdfPageIndexEntry[],
  hiddenLineSet: ReadonlySet<number>,
  structure: PdfStructure | undefined,
  mode: ContentMode,
  singlePage?: number,
  sourceBlocks?: readonly LineBlock[],
): { lines: string[]; pageSpans: { page: number; startLine: number; endLine: number }[]; blocks: LineBlock[] } {
  const targetPages = singlePage !== undefined
    ? pages.filter(p => p.page === singlePage)
    : pages;
  const lines: string[] = [];
  const pageSpans: { page: number; startLine: number; endLine: number }[] = [];

  if (mode === 'visible') {
    const oldToNew = new Map<number, number>();
    for (const entry of targetPages) {
      const startLine = lines.length + 1;
      for (let n = entry.startLine; n <= entry.endLine; n++) {
        if (hiddenLineSet.has(n)) continue;
        lines.push(allLines[n - 1]!);
        oldToNew.set(n, lines.length);
      }
      if (lines.length >= startLine) {
        pageSpans.push({ page: entry.page, startLine, endLine: lines.length });
      }
    }
    return { lines, pageSpans, blocks: rebasePdfBlocks(sourceBlocks, oldToNew) };
  }

  if (mode === 'all') {
    const oldToNew = new Map<number, number>();
    for (const entry of targetPages) {
      const startLine = lines.length + 1;
      for (let n = entry.startLine; n <= entry.endLine; n++) {
        const text = allLines[n - 1]!;
        lines.push(hiddenLineSet.has(n) ? `[hidden text] ${text}` : text);
        oldToNew.set(n, lines.length);
      }
      pageSpans.push({ page: entry.page, startLine, endLine: lines.length });
    }
    if (singlePage === undefined && structure?.hiddenLayers?.length) {
      lines.push(`[Hidden PDF layers (OCG): ${structure.hiddenLayers.join(', ')}]`);
    }
    return { lines, pageSpans, blocks: rebasePdfBlocks(sourceBlocks, oldToNew) };
  }

  // mode === 'hidden'
  const blocks: LineBlock[] = [];
  for (const entry of targetPages) {
    const pageHidden: string[] = [];
    for (let n = entry.startLine; n <= entry.endLine; n++) {
      if (hiddenLineSet.has(n)) pageHidden.push(`[hidden text] ${allLines[n - 1]!}`);
    }
    for (const item of structure?.annotations ?? []) {
      if (!item.hidden || item.page !== entry.page) continue;
      if (item.type === 'Widget') {
        pageHidden.push(`[hidden form] ${pdfFormReading(item)}`);
      } else if (item.type === 'Link') {
        pageHidden.push(`[hidden link] ${item.uri ?? `pages/${item.destination}`}${item.contents ? ` · ${item.contents}` : ''}`);
      } else {
        pageHidden.push(`[hidden ${item.type}] ${[item.author, item.contents].filter(Boolean).join(' · ')}`);
      }
    }
    if (!pageHidden.length) continue;
    const startLine = lines.length + 1;
    lines.push(`[page ${entry.page}]`, ...pageHidden);
    blocks.push({ startLine, endLine: startLine, generated: true, marker: 'page' });
    pageSpans.push({ page: entry.page, startLine, endLine: lines.length });
  }
  if (singlePage === undefined) {
    for (const item of structure?.annotations ?? []) {
      if (!item.hidden || item.page !== undefined) continue;
      if (item.type === 'Widget') {
        lines.push(`[hidden form] ${pdfFormReading(item)}`);
      }
    }
    if (structure?.hiddenLayers?.length) {
      lines.push(`[Hidden PDF layers (OCG): ${structure.hiddenLayers.join(', ')}]`);
    }
  }
  if (!lines.length) {
    lines.push(singlePage !== undefined ? '(No hidden content on this page)' : '(No hidden content in this document)');
  }
  return { lines, pageSpans, blocks };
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
  blocks?: LineBlock[],
): TextResource {
  const exactCoverage = pageSpans.length > 0
    && pageSpans[0]!.startLine === 1
    && pageSpans.at(-1)!.endLine === lines.length
    && pageSpans.every((span, i) => i === 0 || span.startLine === pageSpans[i - 1]!.endLine + 1);
  const total = base.pageSpans?.length ?? base.units?.total ?? pageSpans.length;
  return {
    ...base,
    lines,
    ...(blocks?.length ? { blocks } : {}),
    pdfSlice: undefined,
    pageSpans: exactCoverage ? pageSpans : undefined,
    units: !exactCoverage && pageSpans.length
      ? { kind: 'page', total, spans: pageSpans.map(s => ({ unit: s.page, startLine: s.startLine, endLine: s.endLine })) }
      : undefined,
    selection: `${base.selection ?? 'PDF'} (${mode})`,
  };
}
