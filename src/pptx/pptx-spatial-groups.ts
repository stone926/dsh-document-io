import type { PptxBox, PptxItem, PptxLayoutBrace } from './pptx-types.js';

export interface SpatialCell {
  box: PptxBox;
  items: PptxItem[];
  picture: boolean;
  parent?: SpatialCell;
  prefix?: string;
  children: SpatialCell[];
}

const pt = 12700;
const width = (cell: SpatialCell) => cell.box[2] - cell.box[0];
const height = (cell: SpatialCell) => cell.box[3] - cell.box[1];
const x = (cell: SpatialCell) => (cell.box[0] + cell.box[2]) / 2;
const y = (cell: SpatialCell) => (cell.box[1] + cell.box[3]) / 2;
const topDown = (a: SpatialCell, b: SpatialCell) => y(a) - y(b);
const leftRight = (a: SpatialCell, b: SpatialCell) => x(a) - x(b);

function attach(parent: SpatialCell, children: SpatialCell[]) {
  for (const child of children) {
    child.parent = parent;
    parent.children.push(child);
  }
}

// A brace is a layout cue. Its spine must have one label, and the opening
// must span a single column of distinct labels reaching both ends.
function column(brace: PptxLayoutBrace, labels: SpatialCell[]) {
  const [l, t, r, b] = brace.box, h = b - t, w = r - l;
  if (!(h > w && w > 0)) return;
  const right = brace.openRight;
  const reach = Math.min(54 * pt, Math.max(w * 2, 36 * pt, h / 5));
  const owners = labels.filter(cell => {
    const gap = right ? l - cell.box[2] : cell.box[0] - r;
    return gap <= reach && gap >= -Math.min(width(cell) / 3, reach)
      && (right ? x(cell) < l : x(cell) > r) && height(cell) < h * 1.1
      && Math.abs(y(cell) - brace.tip) <= Math.max(height(cell) * 0.42, h * 0.14);
  });
  if (owners.length !== 1) return;
  const gap = (cell: SpatialCell) => right ? cell.box[0] - r : l - cell.box[2];
  const children = labels.filter(cell => {
    const margin = Math.min(height(cell) / 3, h / 6);
    return (right ? x(cell) > r : x(cell) < l) && gap(cell) <= reach
      && gap(cell) >= -Math.min(width(cell) / 3, Math.max(reach, 2.25 * w)) && y(cell) >= t - margin && y(cell) <= b + margin;
  }).sort(topDown);
  if (children.length < 2 || y(children[0]!) > t + 0.25 * h || y(children.at(-1)!) < b - 0.25 * h) return;
  for (const [i, child] of children.entries()) {
    if (Math.abs(gap(child) - gap(children[0]!)) > Math.max(w, 14 * pt)) return;
    if (i && y(child) - y(children[i - 1]!) < 0.55 * Math.min(height(child), height(children[i - 1]!))) return;
  }
  return { owner: owners[0]!, children, right };
}

function textOf(cell: SpatialCell) {
  const item = cell.items.at(-1);
  return item && 'text' in item ? item.text : '';
}

export function braceGroups(braces: PptxLayoutBrace[], labels: SpatialCell[], pictures: SpatialCell[]) {
  const groups = braces.flatMap(brace => column(brace, labels) ?? []).sort((a, b) => Number(b.right) - Number(a.right));
  for (const group of groups) {
    const { owner, children } = group;
    const clashes = groups.filter(other => other !== group && (owner === other.owner
      || children.some(cell => other.children.includes(cell))));
    // Matching braces on opposite sides enclose the same column. Read the
    // second side once after the column, without asserting directed edges.
    if (clashes.length && !(clashes.length === 1 && group.right && !clashes[0]!.right
      && clashes[0]!.children.length === children.length && clashes[0]!.children.every((cell, i) => cell === children[i]))) continue;
    const members = clashes.length ? [...children, clashes[0]!.owner] : children;
    if (owner.children.length || members.some(c => c.parent || c === owner)) continue;
    let ancestor = owner.parent;
    while (ancestor && !members.includes(ancestor)) ancestor = ancestor.parent;
    if (ancestor) continue;
    owner.prefix = '[brace layout] ';
    attach(owner, members);
    if (clashes.length) clashes[0]!.owner.prefix = '[right] ';
  }
  for (const { owner, children, right } of groups) {
    if (!right || owner.children.length !== children.length || !children.every(c => c.parent === owner)) continue;
    // A single picture alongside the entire column belongs at the column
    // level. It is not evidence of a one-to-one match with its last row.
    const start = Math.max(...children.map(cell => cell.box[2]));
    const first = children[0]!, last = children.at(-1)!;
    const panels = pictures.filter(c => !c.parent && Math.abs(c.box[0] - start) <= 24 * pt
      && Math.abs(c.box[1] - first.box[1]) <= height(first) && Math.abs(c.box[3] - last.box[3]) <= height(last)
      && c.box[1] <= y(first) && c.box[3] >= y(last));
    if (panels.length === 1 && children.every(c => !c.children.length)) attach(owner, panels);
    // A short label can be followed by a separate explanation on the same
    // baseline. Require a unique, immediate neighbour on the same row.
    for (const child of children) {
      if (child.children.length || !/[:：]\s*$/u.test(textOf(child))) continue;
      const next = labels.filter(c => c !== owner && !c.parent && !c.children.length
        && Math.abs(c.box[0] - child.box[2]) < Math.min(28 * pt, width(child) / 4)
        && Math.abs(y(c) - y(child)) <= height(child) / 2);
      if (next.length === 1 && children.filter(c => Math.abs(y(next[0]!) - y(c)) <= height(c) / 2).length === 1) {
        attach(child, next);
      }
    }
  }
}

function completeHeaders(lists: SpatialCell[][]) {
  const result = lists.flat();
  if (lists.length && lists.every(c => c.length === 1) && new Set(result).size === result.length) return result;
}

// Read a rectangular picture matrix by its complete set of headings.
// A ragged row, overlaid object or competing heading axis is ambiguous.
function panel(rows: SpatialCell[][], labels: SpatialCell[]) {
  const first = rows[0]!, cols = first.length;
  if (rows.length < 2 || cols < 2 || rows.some(row => row.length !== cols)) return;
  const images = rows.flat();
  if (images.some(c => c.parent || c.children.length)) return;
  for (const [i, row] of rows.entries()) {
    for (const [j, c] of row.entries()) {
      if (Math.abs(x(c) - x(first[j]!)) > 0.2 * Math.min(width(c), width(first[j]!))) return;
      if (i && c.box[1] < rows[i - 1]![j]!.box[3] - 0.16 * height(c)) return;
      if (j && c.box[0] < row[j - 1]!.box[2] - 0.12 * width(c)) return;
    }
  }
  if (labels.some(c => images.some(p => x(c) > p.box[0] && x(c) < p.box[2] && y(c) > p.box[1] && y(c) < p.box[3]))) return;
  const headings = labels.filter(c => !c.children.length);
  const horizontal = rows.map(row => headings.filter(c => {
    const p = row[0]!, gap = p.box[0] - c.box[2];
    return Math.abs(y(p) - y(c)) <= 0.34 * height(p) && gap >= -0.12 * width(p) && gap <= Math.max(44 * pt, width(p) / 3);
  }));
  const vertical = first.map(p => headings.filter(c => {
    const gap = p.box[1] - c.box[3];
    return Math.abs(x(p) - x(c)) <= 0.18 * width(p) && width(c) <= width(p) * 1.12
      && gap >= -0.10 * height(p) && gap <= Math.max(32 * pt, height(p) / 3);
  }));
  const left = completeHeaders(horizontal), top = completeHeaders(vertical);
  if (left && !vertical.flat().length && left.every(c => c.parent === left[0]!.parent
    && Math.abs(c.box[0] - left[0]!.box[0]) <= 0.5 * height(first[0]!))) {
    for (const [i, label] of left.entries()) {
      label.prefix ??= '[row] ';
      attach(label, rows[i]!);
    }
  } else if (top && !horizontal.flat().length && top.every(c => !c.parent
    && Math.abs(y(c) - y(top[0]!)) <= height(c) / 2)) {
    for (const [i, label] of top.entries()) {
      label.prefix = '[column] ';
      attach(label, rows.map(row => row[i]!));
    }
  }
}

export function pictureGroups(pictures: SpatialCell[], labels: SpatialCell[]) {
  const rows: SpatialCell[][] = [];
  for (const cell of pictures.filter(p => !p.parent).sort(topDown)) {
    const row = rows.at(-1), head = row?.[0];
    if (head && row && y(cell) - y(head) <= 0.24 * Math.min(height(head), height(cell))) row.push(cell);
    else rows.push([cell]);
  }
  for (const row of rows) row.sort(leftRight);
  for (let start = 0; start < rows.length;) {
    let end = start + 1;
    while (end < rows.length && rows[end]!.length === rows[start]!.length) end++;
    panel(rows.slice(start, end), labels);
    start = end;
  }
}
