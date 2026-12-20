export type OfficeBox = readonly [left: number, top: number, right: number, bottom: number];

export function relativePosition(box: OfficeBox, size: { width: number; height: number }) {
  const x = (box[0] + box[2]) / (2 * size.width), y = (box[1] + box[3]) / (2 * size.height);
  if (!(x >= 0 && y >= 0 && x <= 1 && y <= 1)) return;
  return [y < 1/3 ? 'top' : y > 2/3 ? 'bottom' : '',
    x < 1/3 ? 'left' : x > 2/3 ? 'right' : ''].filter(Boolean).join(' ') || 'center';
}

const CUT_INSET = 0.15;
const CONTAINER_SHARE = 0.6;
const SPANNER_WIDTH_SHARE = 0.8;
const MAX_DEPTH = 256;
const ROW_TOLERANCE = 45720;
const HORIZONTAL = 0, VERTICAL = 1;
type Axis = typeof HORIZONTAL | typeof VERTICAL;

interface Placed { index: number; box: OfficeBox }

function unionBoxes(boxes: Iterable<OfficeBox | null>): OfficeBox | null {
  let left = Infinity, top = Infinity, right = -Infinity, bottom = -Infinity;
  for (const box of boxes) {
    if (!box) continue;
    left = Math.min(left, box[0]);
    top = Math.min(top, box[1]);
    right = Math.max(right, box[2]);
    bottom = Math.max(bottom, box[3]);
  }
  return left === Infinity ? null : [left, top, right, bottom];
}

function cut(items: Placed[], axis: Axis): Placed[][] {
  const end = axis === HORIZONTAL ? 2 : 3;
  const spans = items.map(item => {
    const start = item.box[axis], finish = item.box[end], inset = (finish - start) * CUT_INSET;
    return { start: start + inset, finish: finish - inset, item };
  }).sort((a, b) => a.start - b.start || a.item.index - b.item.index);
  const runs: Placed[][] = [];
  let reach = -Infinity;
  for (const span of spans) {
    if (span.start >= reach) {
      runs.push([]);
      reach = span.finish;
    } else reach = Math.max(reach, span.finish);
    runs[runs.length - 1]!.push(span.item);
  }
  return runs;
}

function byAxis(axis: Axis) {
  return (a: Placed, b: Placed) => a.box[axis] - b.box[axis] || a.index - b.index;
}

function rowBands(items: Placed[]): Placed[][] {
  const bands: Placed[][] = [];
  let row: Placed[] = [], previous = -Infinity;
  for (const item of items.slice().sort(byAxis(VERTICAL))) {
    if (row.length && item.box[1] - previous > ROW_TOLERANCE) {
      bands.push(row.sort(byAxis(HORIZONTAL)));
      row = [];
    }
    row.push(item);
    previous = item.box[1];
  }
  if (row.length) bands.push(row.sort(byAxis(HORIZONTAL)));
  return bands;
}

function rows(items: Placed[]): Placed[] {
  return rowBands(items).flat();
}

/** Aligned horizontal bands in a single EMU coordinate system. */
export function readingRows(boxes: readonly OfficeBox[]): number[][] {
  return rowBands(boxes.map((box, index) => ({ box, index }))).map(row => row.map(item => item.index));
}

function area(box: OfficeBox) { return Math.max(0, box[2] - box[0]) * Math.max(0, box[3] - box[1]); }

function gap(runs: Placed[][], axis: Axis): number {
  const end = axis === HORIZONTAL ? 2 : 3;
  let widest = -Infinity, previous = Infinity;
  for (const run of runs) {
    let start = Infinity, finish = -Infinity;
    for (const item of run) {
      start = Math.min(start, item.box[axis]);
      finish = Math.max(finish, item.box[end]);
    }
    widest = Math.max(widest, start - previous);
    previous = finish;
  }
  return widest;
}

function bandRegions(items: Placed[], bands: Placed[][]): Placed[][] {
  const [left, , right] = unionBoxes(items.map(item => item.box))!, width = right - left;
  const spans = (band: Placed[]) => width > 0 && band.length === 1 && band[0]!.box[2] - band[0]!.box[0] >= width * SPANNER_WIDTH_SHARE;
  if (!bands.some(spans)) return bands;
  const regions: Placed[][] = [];
  let combined: Placed[] = [];
  for (const band of bands) {
    if (spans(band)) {
      if (combined.length) regions.push(combined);
      regions.push(band);
      combined = [];
    } else {
      for (const item of band) combined.push(item);
    }
  }
  if (combined.length) regions.push(combined);
  return regions;
}

function order(items: Placed[], result: Placed[], depth: number): void {
  let bands: Placed[][], columns: Placed[][];
  while (items.length > 1 && depth++ <= MAX_DEPTH) {
    bands = cut(items, VERTICAL);
    columns = cut(items, HORIZONTAL);
    if (bands.length > 1 && (columns.length === 1 || gap(bands, VERTICAL) >= gap(columns, HORIZONTAL))) {
      for (const band of bandRegions(items, bands)) order(band, result, depth);
      return;
    }
    if (columns.length > 1) {
      for (const column of columns) order(column, result, depth);
      return;
    }
    const span = area(unionBoxes(items.map(item => item.box))!);
    let largest = items[0]!, largestArea = area(largest.box);
    for (const item of items) {
      const itemArea = area(item.box);
      if (itemArea > largestArea || itemArea === largestArea && item.index < largest.index) {
        largestArea = itemArea;
        largest = item;
      }
    }
    if (span <= 0 || largestArea < span * CONTAINER_SHARE) break;
    result.push(largest);
    items = items.filter(item => item !== largest);
  }
  for (const item of rows(items)) result.push(item);
}

export function readingOrder(boxes: readonly (OfficeBox | null)[], mode: 'regions' | 'rows' = 'regions'): number[] {
  const placed: Placed[] = [], ordered: Placed[] = [], unplaced: number[] = [];
  for (const [index, box] of boxes.entries()) {
    if (box) placed.push({ index, box });
    else unplaced.push(index);
  }
  if (mode === 'rows') return rows(placed).map(item => item.index).concat(unplaced);
  order(placed, ordered, 0);
  return ordered.map(item => item.index).concat(unplaced);
}
