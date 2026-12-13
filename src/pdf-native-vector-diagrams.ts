import { maxSpatialChecks } from './pdf-native-policy.js';
import type { PdfLayout } from './pdf-native-layout.js';
import { MAX_PDF_VECTOR_REGIONS } from './pdf-native-visual-coverage.js';
import type { PdfiumBox, PdfiumPage } from './pdfium-engine.js';
import { unionVectorBoxes, type PdfiumArrowhead, type PdfiumVectorPrimitive } from './pdfium-engine-vector.js';

export function pdfHorizontalArrowShafts(page: PdfiumPage) {
  const shafts = new Set<PdfiumBox>();
  if (!page.arrowheads?.length) return { shafts, incomplete: false };
  const headsByCell = new Map<string, PdfiumArrowhead[]>();
  const cell = (coordinate: number) => Math.floor(coordinate / 8);
  for (const head of page.arrowheads) {
    for (const x of new Set([cell(head.tip[0]), cell(head.joinX)])) {
      const key = `${x},${cell(head.tip[1])}`;
      const heads = headsByCell.get(key);
      if (heads) heads.push(head);
      else headsByCell.set(key, [head]);
    }
  }
  const rules = [...(page.filledRules ?? []), ...(page.strokedHorizontalRules ?? [])].filter(
    box => box[2] - box[0] >= 6 && box[3] - box[1] > 0 && box[3] - box[1] <= 2.5,
  );
  let checks = 0;
  const midpoint = (rule: PdfiumBox) => (rule[1] + rule[3]) / 2;
  const directions = [-1, 1] as const;
  for (const rule of rules) {
    const mid = midpoint(rule);
    for (const direction of directions) {
      const edge = rule[direction === -1 ? 0 : 2];
      const cellsX = new Set([cell(edge - 3.5), cell(edge), cell(edge + 3.5)]);
      const cellsY = new Set([cell(mid - 4), cell(mid), cell(mid + 4)]);
      for (const x of cellsX) {
        for (const y of cellsY) {
          for (const head of headsByCell.get(`${x},${y}`) ?? []) {
            if (++checks > maxSpatialChecks) return { shafts, incomplete: true };
            if (head.direction !== direction || Math.min(Math.abs(head.tip[0] - edge), Math.abs(head.joinX - edge)) > 3.5
              || Math.abs(head.tip[1] - mid) > 2 || Math.abs((head.bbox[1] + head.bbox[3]) / 2 - mid) > 4
              || head.bbox[3] - head.bbox[1] < rule[3] - rule[1] + 0.8) continue;
            shafts.add(rule);
          }
        }
      }
    }
  }
  for (const shaft of [...shafts]) {
    for (const rule of rules) {
      if (++checks > maxSpatialChecks) return { shafts, incomplete: true };
      const distance = Math.abs(midpoint(rule) - midpoint(shaft));
      if (distance >= 1.2 && distance <= 5 && Math.abs(rule[0] - shaft[0]) <= 3.5
        && Math.abs(rule[2] - shaft[2]) <= 3.5) shafts.add(rule);
    }
  }
  return { shafts, incomplete: false };
}

type Cluster = Omit<PdfiumVectorPrimitive, 'detailedContour'> & { arrow: boolean; contour?: PdfiumBox; separatedContours?: true };
const clusterRadius = 8;
const gridStep = 4;

// Expanded envelopes sharing a grid point are within 16 points on both axes.
function clusterPrimitives(primitives: Cluster[]): Cluster[] | undefined {
  const parents = primitives.map((_, index) => index);
  function root(index: number) {
    while (parents[index] !== index) {
      parents[index] = parents[parents[index]!]!;
      index = parents[index]!;
    }
    return index;
  }
  const rows = new Map<number, { first: number; last: number; index: number }[]>();
  let spans = 0;
  for (const [index, { bbox: [left, top, right, bottom] }] of primitives.entries()) {
    const start = Math.ceil((top - clusterRadius) / gridStep);
    const end = Math.floor((bottom + clusterRadius) / gridStep);
    const first = Math.ceil((left - clusterRadius) / gridStep);
    const last = Math.floor((right + clusterRadius) / gridStep);
    spans += end - start + 1;
    if (spans > maxSpatialChecks || ![start, end, first, last].every(Number.isSafeInteger)) return;
    const interval = { first, last, index };
    for (let row = start; row <= end; row++) {
      const intervals = rows.get(row);
      if (intervals) intervals.push(interval);
      else rows.set(row, [interval]);
    }
  }
  for (const intervals of rows.values()) {
    intervals.sort((a, b) => a.first - b.first);
    let last = -Infinity, representative = -1;
    for (const interval of intervals) {
      if (interval.first <= last) {
        parents[root(interval.index)] = root(representative);
        last = Math.max(last, interval.last);
      } else {
        last = interval.last;
        representative = interval.index;
      }
    }
  }
  const clusters = new Map<number, Cluster>();
  for (const [index, primitive] of primitives.entries()) {
    const key = root(index);
    const cluster = clusters.get(key);
    if (!cluster) clusters.set(key, { ...primitive });
    else {
      cluster.bbox = unionVectorBoxes(cluster.bbox, primitive.bbox);
      cluster.segments += primitive.segments;
      cluster.obliqueSegments += primitive.obliqueSegments;
      cluster.arrow ||= primitive.arrow;
      if (primitive.contour) {
        if (cluster.contour) {
          const a = cluster.contour, b = primitive.contour;
          if (a[2] < b[0] || b[2] < a[0] || a[3] < b[1] || b[3] < a[1]) cluster.separatedContours = true;
        } else cluster.contour = primitive.contour;
      }
    }
  }
  return [...clusters.values()];
}

const boxArea = ([left, top, right, bottom]: PdfiumBox) => Math.max(0, right - left) * Math.max(0, bottom - top);
function coveredByImage(box: PdfiumBox, image: PdfiumBox): boolean {
  return boxArea([Math.max(box[0], image[0]), Math.max(box[1], image[1]), Math.min(box[2], image[2]), Math.min(box[3], image[3])])
    >= 0.7 * boxArea(box);
}

function shortLabels(layout: PdfLayout | undefined, lines: readonly string[]) {
  const labels: PdfiumBox[] = [];
  if (!layout) return labels;
  for (const [line, item] of layout.lines) {
    const compact = lines[line - 1]?.replace(/\s/gu, '');
    if (item.bbox && compact && compact.length <= 8 && /^\p{L}[\p{L}\p{N}+\-−]*$/u.test(compact)) labels.push(item.bbox);
  }
  return labels;
}

export function pdfVectorDiagramClusters(page: PdfiumPage, shafts: ReadonlySet<PdfiumBox>, layout: PdfLayout | undefined,
  sourceLines: readonly string[]) {
  const regions: PdfiumBox[] = [];
  if (!page.vectorPrimitives?.length) return { regions, incomplete: false };
  const clusters = clusterPrimitives([
    ...page.vectorPrimitives.map(({ bbox, segments, obliqueSegments, detailedContour }) =>
      ({ bbox, segments, obliqueSegments, arrow: false, ...(detailedContour && { contour: bbox }) })),
    ...Array.from(shafts, bbox => ({ bbox, segments: 1, obliqueSegments: 0, arrow: true })),
  ]);
  if (!clusters) return { regions, incomplete: true };
  const labels = shortLabels(layout, sourceLines);
  let checks = 0;
  clusters.sort((a, b) => a.bbox[1] - b.bbox[1] || a.bbox[0] - b.bbox[0]);
  for (const { bbox, segments, obliqueSegments, arrow, separatedContours } of clusters) {
    const [left, top, right, bottom] = bbox;
    const width = right - left, height = bottom - top;
    if (width < 28 || height < 20 || width * height < 800 || segments < 5) continue;
    const ratio = width / height;
    let count = 0;
    if (!arrow && !((obliqueSegments >= 18 || separatedContours) && ratio >= 0.15 && ratio <= 6.5)) {
      for (const [x0, y0, x1, y1] of labels) {
        if (++checks > maxSpatialChecks) return { regions, incomplete: true };
        if (x0 >= left - 6 && x1 <= right + 6 && y0 >= top - 6 && y1 <= bottom + 6 && ++count >= 2) break;
      }
      if (count < 2) continue;
    }
    const images = page.imageObjects ?? [];
    checks += images.length;
    if (checks > maxSpatialChecks) return { regions, incomplete: true };
    if (images.some(image => coveredByImage(bbox, image.bbox))) continue;
    if (regions.length === MAX_PDF_VECTOR_REGIONS) return { regions, incomplete: true };
    regions.push(bbox);
  }
  return { regions, incomplete: false };
}
