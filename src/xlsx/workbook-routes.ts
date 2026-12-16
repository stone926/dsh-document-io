import { worksheetRangeSegment } from '../selection.js';

export const RECALCULATED_WORKBOOK = 'recalculated/';
const BASIS = '(?<prefix>recalculated/)?';
const SHEET = 'sheets/(?<selector>[^/]+)/';
const CELL = String.raw`[A-Z]+[1-9]\d*`;
const RANGE = `(?:ranges/(?<start>${CELL}):(?<end>${CELL})/)?`;
const FIGURE = String.raw`figures/(?<figure>[1-9]\d*)/`;
const READING = new RegExp(String.raw`^${BASIS}${SHEET}(?:${RANGE}(?:(?<reading>reading|grid)\.txt|image\.png|charts/(?<chart>[1-9]\d*)/grid\.txt)|${FIGURE}image\.png)$`, 'u');
const META = new RegExp(String.raw`^${BASIS}meta/${SHEET}(?:${RANGE}(?:(?<sidecar>source-map|ir)|report)\.json|cells/(?<address>${CELL})\.json|${FIGURE}record\.json)$`, 'u');

type WorksheetKind = 'reading' | 'sidecar' | 'detail' | 'figure' | 'image';

// Selectors stay encoded until the document binding resolves a name against its frozen inventory.
export function parseWorksheetRoute(route: string) {
  const match = (READING.exec(route) ?? META.exec(route))?.groups;
  if (!match) return;
  const { prefix = '', selector, start, end, address, chart, figure, reading, sidecar } = match;
  const kind: WorksheetKind = figure ? 'figure' : reading ? 'reading' : sidecar ? 'sidecar'
    : chart || address || route.endsWith('/report.json') ? 'detail' : 'image';
  return {
    kind, prefix, selector: selector!, leaf: route.slice(route.lastIndexOf('/') + 1),
    range: start && end ? (start === end ? start : `${start}:${end}`) : undefined,
    address, chart: chart ? Number(chart) : undefined,
  };
}

export function isWorksheetSelection(route: string) {
  const kind = parseWorksheetRoute(route)?.kind;
  return kind === 'reading' || kind === 'sidecar';
}

export const workbookAuditRoute = /^(recalculated\/)?meta\/report\.json$/u;

export function worksheetReadingRoute(index: number, range?: string, prefix = ''): string {
  return worksheetDirectory(index, range, prefix) + 'reading.txt';
}

export function worksheetDataRoute(index: number, range?: string, prefix = ''): string {
  return worksheetDirectory(index, range, prefix + 'meta/') + 'ir.json';
}

export function worksheetAuditRoute(index: number, range?: string, prefix = ''): string {
  return worksheetDirectory(index, range, prefix + 'meta/') + 'report.json';
}

export function worksheetChartRoute(index: number, chart: number, range?: string, prefix = ''): string {
  return worksheetDirectory(index, range, prefix) + 'charts/' + chart + '/grid.txt';
}

export function worksheetDirectory(index: number | string, range?: string, prefix = ''): string {
  return `${prefix}sheets/${index}/${range ? `ranges/${worksheetRangeSegment(range)}/` : ''}`;
}

export function workbookRoute(route: string): boolean {
  return route === 'reading.txt'
    || route === `${RECALCULATED_WORKBOOK}reading.txt`
    || route === `${RECALCULATED_WORKBOOK}index.txt`
    || route === `${RECALCULATED_WORKBOOK}issues.txt`
    || route === `${RECALCULATED_WORKBOOK}meta/source-map.json`
    || route === `${RECALCULATED_WORKBOOK}meta/ir.json`
    || workbookAuditRoute.test(route)
    || isWorksheetSelection(route)
    || parseWorksheetRoute(route)?.kind === 'detail';
}
