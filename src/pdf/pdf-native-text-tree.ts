import type { FigureRun } from './pdf-native-figure-labels.js';
import type { PdfPageShapes } from './pdfium-engine-shapes.js';
import type { PdfiumPoint } from './pdfium-engine-vector.js';
import { shapeRow, type PositionedRow } from './pdf-native-shape-rows.js';
import { maxSpatialChecks } from './pdf-native-policy.js';

const center = (node: FigureRun) => (node.bbox[0] + node.bbox[2]) / 2;

// Match the top and bottom of each stroke separately. The same printed
// spelling in different locations denotes distinct nodes.
function touching([x, y]: PdfiumPoint, runs: FigureRun[], below: boolean) {
  return runs.filter(({ bbox: [l, t, r, b], em, text }) => {
    const distance = below ? t - y : y - b;
    return text.length <= 32 && l - em * .45 <= x && x <= r + em * .45
      && distance >= -.32 * em && distance <= .86 * em;
  });
}

export function textTrees(shapes: PdfPageShapes, runs: FigureRun[]) {
  const links = shapes.lines.filter(({ white, dashed, blockArrow, from, to }) =>
    !white && !dashed && !blockArrow && Math.abs(from[1] - to[1]) >= 12);
  const output: PositionedRow[][] = [];
  if (links.length < 3 || links.length * runs.length * 2 > maxSpatialChecks) return output;
  const parent = new Map<FigureRun, FigureRun>(), children = new Map<FigureRun, FigureRun[]>();
  const uncertain = new Set<FigureRun>();
  for (const { from, to } of links) {
    const [top, bottom] = from[1] < to[1] ? [from, to] : [to, from];
    const upper = touching(top!, runs, false), lower = touching(bottom!, runs, true);
    const a = upper[0], b = lower[0];
    if (!a || !b || upper.length !== 1 || lower.length !== 1 || a.bbox[3] >= b.bbox[1] || parent.has(b)) {
      for (const match of [...upper, ...lower]) uncertain.add(match);
      continue;
    }
    parent.set(b, a);
    const siblings = children.get(a) ?? [];
    siblings.push(b);
    children.set(a, siblings);
  }
  for (const root of children.keys()) {
    if (parent.has(root)) continue;
    const rows: PositionedRow[] = [];
    function visit(node: FigureRun, ancestors: boolean[], more: boolean): boolean {
      if (ancestors.length > 12 || rows.length >= 64 || uncertain.has(node)) return false;
      const branches = children.get(node)?.sort((a, b) => a.bbox[0] - b.bbox[0]);
      const kind = node === root ? 'tree' : more ? 'child' : 'last';
      rows.push(shapeRow(kind, [[node]], 'space', 'space', { ancestors }));
      if (!branches) return true;
      if (branches.length < 2 || branches.length > 12 || center(node) < center(branches[0]!)
        || center(node) > center(branches.at(-1)!) || branches.some((sibling, i) =>
          Math.abs(sibling.baseline - branches[0]!.baseline) > 1.2 * node.em
          || i > 0 && sibling.bbox[0] <= branches[i - 1]!.bbox[2])) return false;
      const path = node === root ? [] : [...ancestors, more];
      return branches.every((child, i) => visit(child, path, i + 1 < branches.length));
    }
    if (visit(root, [], false) && rows.length >= 4) output.push(rows);
  }
  return output;
}
