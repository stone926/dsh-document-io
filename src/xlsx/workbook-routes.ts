import { worksheetRangeSegment } from '../selection.js';

export const RECALCULATED_WORKBOOK = 'recalculated/';
export const workbookReadingRoute = /^(recalculated\/)?sheets\/([1-9]\d*)\/(?:ranges\/([A-Z]+[1-9]\d*)-([A-Z]+[1-9]\d*)\/)?(reading|grid)\.txt$/u;
export const workbookSelectionSidecarRoute = /^(recalculated\/)?sheets\/([1-9]\d*)\/(?:ranges\/([A-Z]+[1-9]\d*)-([A-Z]+[1-9]\d*)\/)?(diagnostics\.json|source-map\.json|data\.json)$/u;
export const workbookDetailRoute = /^(recalculated\/)?sheets\/([1-9]\d*)\/(?:cells\/([A-Z]+[1-9]\d*)\.json|(?:ranges\/([A-Z]+[1-9]\d*)-([A-Z]+[1-9]\d*)\/)?(?:audit\.json|charts\/([1-9]\d*)\/grid\.txt))$/u;
export const workbookAuditRoute = /^(recalculated\/)?audit\.json$/u;

export function worksheetReadingRoute(index: number, range?: string, prefix = ''): string {
  return worksheetDirectory(index, range, prefix) + 'reading.txt';
}

export function worksheetDataRoute(index: number, range?: string, prefix = ''): string {
  return worksheetDirectory(index, range, prefix) + 'data.json';
}

export function worksheetAuditRoute(index: number, range?: string, prefix = ''): string {
  return worksheetDirectory(index, range, prefix) + 'audit.json';
}

export function worksheetChartRoute(index: number, chart: number, range?: string, prefix = ''): string {
  return worksheetDirectory(index, range, prefix) + 'charts/' + chart + '/grid.txt';
}

export function worksheetDirectory(index: number, range?: string, prefix = ''): string {
  return `${prefix}sheets/${index}/${range ? `ranges/${worksheetRangeSegment(range)}/` : ''}`;
}

export function workbookRoute(route: string): boolean {
  return route === 'reading.txt'
    || route === `${RECALCULATED_WORKBOOK}reading.txt`
    || route === `${RECALCULATED_WORKBOOK}index.txt`
    || route === `${RECALCULATED_WORKBOOK}issues.txt`
    || route === `${RECALCULATED_WORKBOOK}diagnostics.json`
    || route === `${RECALCULATED_WORKBOOK}source-map.json`
    || route === `${RECALCULATED_WORKBOOK}data.json`
    || workbookAuditRoute.test(route)
    || workbookReadingRoute.test(route)
    || workbookSelectionSidecarRoute.test(route)
    || workbookDetailRoute.test(route);
}
