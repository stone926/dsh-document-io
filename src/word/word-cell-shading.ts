import { wordChild } from './word-package.js';
import type { WordProjectedTableCell } from './word-projection-core.js';
import { attr, type XmlNode } from './word-xml.js';

export function directWordCellBackground(properties: XmlNode | undefined): string | undefined {
  const shading = wordChild(properties, 'shd');
  const fill = attr(shading, 'fill');
  if (!fill || attr(shading, 'val') !== 'clear' || attr(shading, 'themeFill') !== undefined || !/^[0-9a-f]{6}$/i.test(fill)) return undefined;
  return `#${fill.toUpperCase()}`;
}

interface ShadeRange {
  firstRow: number;
  lastRow: number;
  firstCol: number;
  lastCol: number;
  color: string;
}

export function wordCellShadeRanges(cells: readonly WordProjectedTableCell[], limit: number) {
  const ranges: ShadeRange[] = [];
  const latest = new Map<string, ShadeRange>();
  let rowRun: ShadeRange | undefined;

  const addRange = (range: ShadeRange) => {
    const key = `${range.firstCol}:${range.lastCol}:${range.color}`;
    const prior = latest.get(key);
    if (prior?.lastRow === range.firstRow - 1) prior.lastRow = range.lastRow;
    else {
      if (ranges.length === limit) return false;
      ranges.push(range);
      latest.set(key, range);
    }
    return true;
  };

  for (const { row, col, colSpan, object } of cells) {
    const fill = object.attributes.backgroundColor;
    if (typeof fill !== 'string' || fill === '#FFFFFF' || !/^#[0-9A-F]{6}$/.test(fill) || object.attributes.excludedFromDefault
      || ![row, col, colSpan].every(n => Number.isSafeInteger(n) && n > 0)) continue;
    const lastCol = col + colSpan - 1;
    if (!Number.isSafeInteger(lastCol)) continue;
    if (rowRun && rowRun.firstRow === row && rowRun.lastCol + 1 === col && rowRun.color === fill) {
      rowRun.lastCol = lastCol;
      continue;
    }
    if (rowRun && !addRange(rowRun)) return { ranges, truncated: true };
    rowRun = { firstRow: row, lastRow: row, firstCol: col, lastCol, color: fill };
  }
  return { ranges, truncated: !!rowRun && !addRange(rowRun) };
}
