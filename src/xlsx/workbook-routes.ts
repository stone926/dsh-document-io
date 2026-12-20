import { worksheetRangeSegment } from '../selection.js';
import type { ContentBasis } from '../resource-uri.js';

export const RECALCULATED_WORKBOOK = 'recalculated/';
const BASIS = '(?<sourcePrefix>recalculated/)?(?<contentPrefix>(?:hidden|all)/)?';
const SHEET = 'sheets/(?<selector>[^/]+)/';
const CELL = String.raw`[A-Z]+[1-9]\d*`;
const RANGE = `(?:ranges/(?<start>${CELL}):(?<end>${CELL})/)?`;
const FIGURE = String.raw`figures/(?<figure>[1-9]\d*)/`;
const READING = new RegExp(String.raw`^${BASIS}${SHEET}(?:${RANGE}(?:(?<reading>reading)\.txt|image\.png|charts/(?<chart>[1-9]\d*)/reading\.txt)|${FIGURE}image\.png)$`, 'u');
const META = new RegExp(String.raw`^${BASIS}meta/${SHEET}(?:${RANGE}(?:(?<sidecar>source-map|ir)|report)\.json|cells/(?<address>${CELL})\.json|${FIGURE}record\.json)$`, 'u');

type WorksheetKind = 'reading' | 'sidecar' | 'detail' | 'figure' | 'image';

// Selectors stay encoded until the document binding resolves a name against its frozen inventory.
export function parseWorksheetRoute(route: string) {
  const match = (READING.exec(route) ?? META.exec(route))?.groups;
  if (!match) return;
  const { sourcePrefix = '', contentPrefix = '', selector, start, end, address, chart, figure, reading, sidecar } = match;
  const kind: WorksheetKind = figure ? 'figure' : reading ? 'reading' : sidecar ? 'sidecar'
    : chart || address || route.endsWith('/report.json') ? 'detail' : 'image';
  const contentBasis = contentPrefix ? (contentPrefix.slice(0, -1) as ContentBasis) : undefined;
  return {
    kind,
    prefix: sourcePrefix + contentPrefix,
    sourcePrefix,
    ...(contentBasis ? { contentBasis } : {}),
    selector: selector!,
    leaf: route.slice(route.lastIndexOf('/') + 1),
    range: start && end ? (start === end ? start : `${start}:${end}`) : undefined,
    address,
    chart: chart ? Number(chart) : undefined,
  };
}

export function isWorksheetSelection(route: string) {
  const kind = parseWorksheetRoute(route)?.kind;
  return kind === 'reading' || kind === 'sidecar';
}

export const workbookAuditRoute = /^(?:recalculated\/)?(?:(?:hidden|all)\/)?meta\/report\.json$/u;

export function worksheetReadingRoute(index: number, range?: string, prefix = ''): string {
  return worksheetDirectory(index, range, prefix) + 'reading.txt';
}

export function worksheetDataRoute(index: number, range?: string, prefix = ''): string {
  return worksheetDirectory(index, range, prefix + 'meta/') + 'ir.json';
}

export function worksheetAuditRoute(index: number, range?: string, prefix = ''): string {
  return worksheetDirectory(index, range, prefix + 'meta/') + 'report.json';
}

export function worksheetCellRoute(index: number, address: string, prefix = ''): string {
  return `${prefix}meta/sheets/${index}/cells/${address}.json`;
}

export function worksheetChartRoute(index: number, chart: number, range?: string, prefix = ''): string {
  return worksheetDirectory(index, range, prefix) + 'charts/' + chart;
}

export function worksheetDirectory(index: number | string, range?: string, prefix = ''): string {
  return `${prefix}sheets/${index}/${range ? `ranges/${worksheetRangeSegment(range)}/` : ''}`;
}

export function workbookRoute(route: string): boolean {
  return /^(?:recalculated\/)?(?:(?:hidden|all)\/)?(?:reading\.txt|meta\/(?:source-map|ir)\.json)$/u.test(route)
    || route === `${RECALCULATED_WORKBOOK}index.txt`
    || route === `${RECALCULATED_WORKBOOK}issues.txt`
    || workbookAuditRoute.test(route)
    || isWorksheetSelection(route)
    || parseWorksheetRoute(route)?.kind === 'detail';
}
