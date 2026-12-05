import { worksheetRangeSegment } from './selection.js';

export const RECALCULATED_WORKBOOK = 'recalculated/';
export const workbookReadingRoute = /^(recalculated\/)?sheets\/s([1-9]\d*)\/(?:ranges\/([A-Z]+[1-9]\d*)-([A-Z]+[1-9]\d*)\/)?(reading|grid)\.txt$/u;
export const workbookSelectionSidecarRoute = /^(recalculated\/)?sheets\/s([1-9]\d*)\/(?:ranges\/([A-Z]+[1-9]\d*)-([A-Z]+[1-9]\d*)\/)?(index\.txt|diagnostics\.txt|source-map\.json|raw\.json)$/u;
export const workbookDetailRoute = /^(recalculated\/)?sheets\/s([1-9]\d*)\/(?:data\.json|cells\/([A-Z]+[1-9]\d*)\.json|ranges\/([A-Z]+[1-9]\d*)-([A-Z]+[1-9]\d*)\/data\.json)$/u;

export function worksheetReadingRoute(index: number, range?: string, prefix = ''): string {
  return worksheetDirectory(index, range, prefix) + 'reading.txt';
}

export function worksheetDataRoute(index: number, range?: string, prefix = ''): string {
  return worksheetDirectory(index, range, prefix) + 'data.json';
}

export function worksheetDirectory(index: number, range?: string, prefix = ''): string {
  return `${prefix}sheets/s${index}/${range ? `ranges/${worksheetRangeSegment(range)}/` : ''}`;
}

export function workbookRoute(route: string): boolean {
  return route === 'reading.txt' || route === `${RECALCULATED_WORKBOOK}reading.txt`
    || workbookReadingRoute.test(route) || workbookDetailRoute.test(route);
}
