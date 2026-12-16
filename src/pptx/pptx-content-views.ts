import type { LineBlock } from '../grid-types.js';
import type { ExtractedStructure, PublishedResource, ResourceAlert, ResourceReference, TextResource, UnitSpan } from '../resource-types.js';
import { lineRange, rebaseOverParts, type CopiedLines } from '../reading-facts.js';
import type { PptxPage } from './pptx-types.js';

interface ProjectedSlice {
  lines: string[];
  blocks: LineBlock[];
  copied: CopiedLines[];
  spans: UnitSpan[];
}

function hiddenSlideSet(raw: ExtractedStructure): Set<number> {
  const hidden = new Set<number>();
  for (const [key, page] of Object.entries(raw.pages ?? {})) {
    const index = Number(key);
    if (Number.isSafeInteger(index) && index > 0 && (page as PptxPage | undefined)?.hidden) {
      hidden.add(index);
    }
  }
  return hidden;
}

function slicePresentation(
  view: TextResource,
  hiddenSlides: ReadonlySet<number>,
  mode: 'visible' | 'hidden' | 'all',
  singleSlide?: number,
): ProjectedSlice {
  const lines: string[] = [];
  const blocks: LineBlock[] = [];
  const copied: CopiedLines[] = [];
  const spansBySlide = new Map<number, { startLine: number; endLine: number }>();

  const emitBlock = (block: LineBlock, page: number, overrideMarker?: string) => {
    const startLine = lines.length + 1;
    if (overrideMarker !== undefined && block.startLine === block.endLine) {
      lines.push(overrideMarker);
    } else {
      for (let line = block.startLine; line <= block.endLine; line++) {
        lines.push(view.lines[line - 1]!);
      }
    }
    const endLine = lines.length;
    blocks.push({ ...block, startLine, endLine });
    copied.push({ parentStart: block.startLine, parentEnd: block.endLine, childStart: startLine });
    const existing = spansBySlide.get(page);
    if (!existing) spansBySlide.set(page, { startLine, endLine });
    else existing.endLine = endLine;
  };

  const blocksBySlide = new Map<number, LineBlock[]>();
  const slideOrder: number[] = [];
  for (const block of view.blocks ?? []) {
    const page = block.locations?.[0]?.page ?? singleSlide ?? 1;
    let list = blocksBySlide.get(page);
    if (!list) {
      list = [];
      blocksBySlide.set(page, list);
      slideOrder.push(page);
    }
    list.push(block);
  }

  for (const page of slideOrder) {
    const slideBlocks = blocksBySlide.get(page)!;
    const isHiddenSlide = hiddenSlides.has(page);
    const marker = slideBlocks.find(b => b.label === 'slide_marker');
    const hiddenMarkerText = `[Slide ${page} (hidden)]`;

    if (mode === 'all') {
      for (const block of slideBlocks) {
        emitBlock(block, page, isHiddenSlide && block === marker ? hiddenMarkerText : undefined);
      }
      continue;
    }

    if (mode === 'visible') {
      // Whole-deck visible reading excludes hidden slides; explicit single-slide reading includes the slide with a [hidden] marker.
      if (isHiddenSlide && singleSlide === undefined) continue;
      for (const block of slideBlocks) {
        if (block.contentLayer === 'hidden') continue;
        emitBlock(block, page, isHiddenSlide && block === marker ? hiddenMarkerText : undefined);
      }
      continue;
    }

    // mode === 'hidden'
    if (isHiddenSlide) {
      for (const block of slideBlocks) {
        emitBlock(block, page, block === marker ? hiddenMarkerText : undefined);
      }
      continue;
    }
    const hiddenBlocks = slideBlocks.filter(block => block.contentLayer === 'hidden');
    if (!hiddenBlocks.length) continue;
    if (marker) emitBlock(marker, page);
    for (const block of hiddenBlocks) emitBlock(block, page);
  }

  const spans: UnitSpan[] = [...spansBySlide.entries()]
    .sort(([a], [b]) => a - b)
    .map(([unit, span]) => ({ unit, startLine: span.startLine, endLine: span.endLine }));
  return { lines, blocks, copied, spans };
}

function rebaseReferences(references: readonly ResourceReference[], copied: readonly CopiedLines[]): ResourceReference[] {
  return references.flatMap((reference): ResourceReference[] => {
    if (!reference.lines) return reference.scope ? [{ ...reference }] : [{ ...reference }];
    const rebased = rebaseOverParts(reference.lines, copied);
    return rebased.length ? [{ ...reference, lines: rebased }] : [];
  });
}

function rebaseAlerts(alerts: readonly ResourceAlert[], copied: readonly CopiedLines[], keptSlides: ReadonlySet<number>): ResourceAlert[] {
  return alerts.flatMap((alert): ResourceAlert[] => {
    if (alert.unit?.kind === 'slide' && !keptSlides.has(alert.unit.index)) return [];
    if (!alert.lines?.length) return [{ ...alert }];
    const rebased = rebaseOverParts(alert.lines, copied);
    return rebased.length ? [{ ...alert, lines: rebased }] : [];
  });
}

export function presentationHiddenStats(raw: ExtractedStructure, view: TextResource, singleSlide?: number): {
  hiddenSlideCount: number;
  hiddenShapeCount: number;
  count: number;
  summary?: string;
} {
  const hiddenSlides = hiddenSlideSet(raw);
  const hiddenSlideCount = singleSlide !== undefined
    ? Number(hiddenSlides.has(singleSlide))
    : hiddenSlides.size;
  let hiddenShapeCount = 0;
  for (const block of view.blocks ?? []) {
    if (block.contentLayer !== 'hidden') continue;
    const page = block.locations?.[0]?.page;
    if (singleSlide !== undefined && page !== singleSlide) continue;
    if (page !== undefined && hiddenSlides.has(page)) continue;
    hiddenShapeCount++;
  }
  const count = hiddenSlideCount + hiddenShapeCount;
  if (!count) return { hiddenSlideCount: 0, hiddenShapeCount: 0, count: 0 };
  const parts: string[] = [];
  if (hiddenSlideCount) parts.push(`${hiddenSlideCount} hidden slide${hiddenSlideCount === 1 ? '' : 's'}`);
  if (hiddenShapeCount) parts.push(`${hiddenShapeCount} hidden shape${hiddenShapeCount === 1 ? '' : 's'}`);
  return { hiddenSlideCount, hiddenShapeCount, count, summary: parts.join(', ') };
}

export function applyPresentationContentViews(
  raw: ExtractedStructure,
  view: TextResource,
  resources: [string, PublishedResource][],
  singleSlide?: number,
): void {
  const hiddenSlides = hiddenSlideSet(raw);
  const stats = presentationHiddenStats(raw, view, singleSlide);
  const routeSuffix = singleSlide !== undefined ? `slides/${singleSlide}/reading.txt` : 'reading.txt';
  const totalUnits = view.units?.total ?? Object.keys(raw.pages ?? {}).length;

  const buildVariant = (mode: 'hidden' | 'all'): TextResource => {
    const sliced = slicePresentation(view, hiddenSlides, mode, singleSlide);
    const keptSlides = new Set(sliced.spans.map(s => s.unit));
    const emptyLine = singleSlide !== undefined
      ? '(No hidden content on this slide)'
      : '(No hidden content in this document)';
    const lines = sliced.lines.length ? sliced.lines : [emptyLine];
    return {
      type: 'text',
      lines,
      blocks: sliced.blocks,
      selection: `${view.selection ?? 'presentation'} (${mode})`,
      representation: view.representation,
      references: rebaseReferences(view.references, sliced.copied),
      alerts: rebaseAlerts(view.alerts, sliced.copied, keptSlides),
      ...(sliced.spans.length ? { units: { kind: 'slide' as const, total: totalUnits, spans: sliced.spans } } : {}),
      processedUnits: sliced.spans.length || 1,
      totalUnits: singleSlide !== undefined ? 1 : totalUnits,
      raw: view.raw,
    };
  };

  if (stats.count === 0) return;

  resources.push([`all/${routeSuffix}`, buildVariant('all')]);
  resources.push([`hidden/${routeSuffix}`, buildVariant('hidden')]);

  const visible = slicePresentation(view, hiddenSlides, 'visible', singleSlide);
  const keptSlides = new Set(visible.spans.map(s => s.unit));
  view.lines = visible.lines.length
    ? visible.lines
    : ['(All slides are hidden — pass content="hidden" or content="all")'];
  view.blocks = visible.blocks;
  view.references = rebaseReferences(view.references, visible.copied);
  view.alerts = rebaseAlerts(view.alerts, visible.copied, keptSlides);
  if (view.units) {
    view.units = {
      ...view.units,
      spans: visible.spans.length ? visible.spans : (singleSlide !== undefined ? [{ unit: singleSlide, startLine: 1, endLine: view.lines.length }] : []),
    };
  }
  if (view.sourceAccounting) {
    view.sourceAccounting.hiddenCount = stats.count;
    view.sourceAccounting.hiddenSummary = stats.summary;
  }
}

export function slideHiddenNote(route: string, hiddenCount: number): { route: string; label: string; lines: { start: number; end: number }[] } {
  return { route, label: `Hidden content (${hiddenCount})`, lines: [lineRange(1)] };
}
