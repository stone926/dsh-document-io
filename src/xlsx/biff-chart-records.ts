import { corruptLegacy } from '../office/legacy-office-errors.js';
import { readCellValue } from './biff-cells.js';
import { biffFormula } from './biff-formula.js';
import { requireBytes, type BiffRecord } from './biff-records.js';
import { biffString } from './biff-strings.js';
import type { BinaryWorkbook } from './biff-workbook.js';
import { xlsxTooLarge } from './xlsx-budget.js';

export interface SeriesSource {
  name?: string;
  group?: number;
  counts: number[];
  refs: Map<number, string>;
  cache: Map<number, Map<number, string>>;
}
interface ChartGroup { kind?: string; grouping?: string; axis: number }
interface Label { value?: string; ref?: string; target?: number; axis: number }

function chartGroup(type: number, data: Buffer, group: ChartGroup) {
  let flags = 0;
  switch (type) {
    case 0x1017:
      requireBytes(data, 6);
      flags = data.readUInt16LE(4);
      group.kind = flags & 1 ? 'bar' : 'column';
      flags >>= 1;
      break;
    case 0x1018: case 0x101a:
      requireBytes(data, 2);
      group.kind = type === 0x1018 ? 'line' : 'area';
      flags = data.readUInt16LE(0);
      break;
    case 0x1019: group.kind = data.length >= 4 && data.readUInt16LE(2) ? 'doughnut' : 'pie'; break;
    case 0x101b: group.kind = data.length >= 6 && data[4]! & 1 ? 'bubble' : 'scatter'; break;
    case 0x103e: case 0x1040: group.kind = 'radar'; break;
    case 0x103f: group.kind = 'surface'; break;
  }
  if (flags & 1) group.grouping = flags & 2 ? 'percentStacked' : 'stacked';
}

// MS-XLS Chart Sheet Substream. Series are indexed by their record order,
// not by projected series order: auxiliary error/trend series also occupy
// columns in SERIESDATA. Text labels have separate BRAI records.
export function parseChartRecords(book: BinaryWorkbook, records: readonly BiffRecord[]) {
  const series: SeriesSource[] = [], labels: Label[] = [], groups: ChartGroup[] = [];
  const stack: number[] = [];
  const { version, codepage } = book.formula;
  let previous = -1, cache = 0, axis = 0, blanks: string | undefined;
  for (const record of records) {
    const { type, data } = record;
    const parent = stack.at(-1);
    if (type === 0x1033) {
      if (stack.length >= book.budget.maxDepth) xlsxTooLarge('BIFF chart nesting exceeds its depth budget.');
      stack.push(previous);
    } else if (type === 0x1034) {
      if (stack.pop() === undefined) corruptLegacy('Unmatched BIFF chart group end.');
    } else if (type === 0x1003) {
      requireBytes(data, 8);
      series.push({ counts: [0, data.readUInt16LE(6), data.readUInt16LE(4),
        data.length >= 12 ? data.readUInt16LE(10) : 0], refs: new Map(), cache: new Map() });
    } else if (type === 0x1045 && parent === 0x1003) {
      requireBytes(data, 2);
      series.at(-1)!.group = data.readUInt16LE(0);
    } else if (type === 0x1014) groups.push({ axis });
    else if (type === 0x1041) {
      requireBytes(data, 2);
      axis = data.readUInt16LE(0);
    } else if (type === 0x1044 && data.length >= 3) {
      blanks = ['gap', 'zero', 'span'][data[2]!];
    } else if (type === 0x1025) labels.push({ axis });
    else if (type === 0x1027 && parent === 0x1025) {
      requireBytes(data, 6);
      labels.at(-1)!.target = data.readUInt16LE(0);
    } else if (type === 0x1051 && (parent === 0x1003 || parent === 0x1025)) {
      requireBytes(data, 8);
      const size = data.readUInt16LE(6);
      requireBytes(data, 8 + size);
      const ref = size && data[1] === 2 && biffFormula(data.subarray(8, 8 + size), book.formula, 1, 1);
      if (ref) {
        if (parent === 0x1003) series.at(-1)!.refs.set(data[0]!, ref);
        else labels.at(-1)!.ref = ref;
      }
    } else if (type === 0x100d && (parent === 0x1003 || parent === 0x1025)) {
      requireBytes(data, 3);
      const text = biffString(data, 3, data[2]!, version, codepage);
      if (parent === 0x1003) series.at(-1)!.name = text;
      else labels.at(-1)!.value = text;
    } else if (type === 0x1065) {
      requireBytes(data, 2);
      cache = data.readUInt16LE(0);
      if (cache < 1 || cache > 3) corruptLegacy('Unknown BIFF chart cache dimension.');
    } else if (cache && [0x201, 0x203, 0x204, 0x205].includes(type)) {
      requireBytes(data, 6);
      const index = data.readUInt16LE(0), item = series[data.readUInt16LE(2)];
      if (!item || index >= item.counts[cache]!) corruptLegacy('Invalid BIFF chart cache coordinate.');
      const values = item.cache.get(cache) ?? new Map<number, string>();
      if (values.has(index)) corruptLegacy('Ambiguous BIFF chart cache coordinate.');
      const value = readCellValue(book, record, 4);
      values.set(index, value.type === 'b' ? value.raw === '1' ? 'TRUE' : 'FALSE' : value.raw ?? '');
      item.cache.set(cache, values);
    } else if (parent === 0x1014) chartGroup(type, data, groups.at(-1)!);
    previous = type;
  }
  if (stack.length) corruptLegacy('Incomplete BIFF chart group.');
  return { series, groups, labels, blanks };
}
