import { DocumentError } from './errors.js';
import type { Rectangle } from './grid-types.js';

function coordinateCount(coordinates: readonly number[], value: number): number {
  let left = 0, right = coordinates.length;
  while (left < right) {
    const middle = Math.floor((left + right) / 2);
    if (coordinates[middle]! <= value) left = middle + 1;
    else right = middle;
  }
  return left;
}

function prefixes(size: number) {
  const values = new Int32Array(size + 1);
  return {
    add(index: number, delta: number) {
      for (let position = index; position < values.length; position += position & -position) {
        values[position] = values[position]! + delta;
      }
    },
    count(index: number) {
      let total = 0;
      for (let position = index; position > 0; position -= position & -position) total += values[position]!;
      return total;
    },
  };
}

export function mergeSweep(merges: readonly Rectangle[], maxChecks: number) {
  const starts = [...merges].sort((a, b) => a.firstRow - b.firstRow);
  const ends = [...merges].sort((a, b) => a.lastRow - b.lastRow);
  const coordinates = [...new Set(merges.flatMap(merge => [merge.firstCol, merge.lastCol + 1]))].sort((a, b) => a - b);
  const starting = prefixes(coordinates.length);
  const changes = prefixes(coordinates.length);
  let start = 0, end = 0, checks = 0, currentRow = 0;
  const column = (value: number) => coordinateCount(coordinates, value);
  const change = (merge: Rectangle, delta: number) => {
    starting.add(column(merge.firstCol), delta);
    changes.add(column(merge.firstCol), delta);
    changes.add(column(merge.lastCol + 1), -delta);
  };
  const retire = (row: number) => {
    while (ends[end] && ends[end]!.lastRow < row) change(ends[end++]!, -1);
  };
  const check = () => {
    if (++checks > maxChecks) {
      throw new DocumentError('DOCUMENT_TOO_LARGE', 'Merge intersection work exceeds its budget; choose a smaller range.',
        { stage: 'project-grid', reason: 'grid-budget-exceeded' });
    }
  };
  return {
    advance(row: number) {
      if (row < currentRow) throw new RangeError('Merge sweep requires ascending row coordinates.');
      currentRow = row;
      while (starts[start] && starts[start]!.firstRow <= row) {
        const merge = starts[start++]!;
        retire(merge.firstRow);
        const left = column(merge.firstCol);
        check();
        if (changes.count(left) || starting.count(column(merge.lastCol)) > starting.count(left)) {
          throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Overlapping merged ranges.',
            { stage: 'project-grid', reason: 'grid-invalid' });
        }
        change(merge, 1);
      }
      retire(row);
    },
    covers(col: number) {
      if (!coordinates.length) return false;
      check();
      return changes.count(column(col)) > 0;
    },
  };
}
