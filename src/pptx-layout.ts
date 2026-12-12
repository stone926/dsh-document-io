import { DEFAULT_CONFIG, nonnegativeConfigValue } from './config.js';
import { intersectsBox } from './pptx-geometry.js';
import { shapeNonvisual } from './pptx-placeholders.js';
import type { PptxBox, PptxDiagramConnection, PptxOverlayShape, PptxPage, PptxShapeNode, PptxTable, PptxText } from './pptx-types.js';
import { A, P, child, descendants, get, isXml, xmlInteger } from './pptx-xml.js';
import type { DocumentConfig } from './service-types.js';

const MAX_EVIDENCE_PER_OBJECT = 64;
const MAX_CONNECTION_LABEL = 60;
const MAX_EDGE_LABEL_CHARS = 32;
const MAX_EDGE_LABEL_WIDTH_EMU = 1_600_000;
const MAX_EDGE_LABEL_HEIGHT_EMU = 650_000;
const ARROW_PRESET = /^(?:.*arrow|.*connector\d*|line|arc|.*brace|.*bracket|chevron)$/iu;

interface ShapeInfo {
  shapeId: number;
  sourceObject: string;
  box: PptxBox | null;
  order: number;
  hasText: boolean;
  isTitlePlaceholder?: boolean;
  diagram?: PptxOverlayShape;
}

function* visibleShapes(nodes: readonly PptxShapeNode[]): Generator<PptxShapeNode> {
  for (const node of nodes) {
    if (['1', 'true'].includes(get(child(shapeNonvisual(node.element), P, 'cNvPr'), 'hidden') ?? '')) continue;
    if (node.isGroup) yield* visibleShapes(node.children);
    else yield node;
  }
}

function shapeInfo(node: PptxShapeNode, part: string, order: number): ShapeInfo {
  const { box, element, shapeId } = node, sourceObject = `${part}#shape-${shapeId}`;
  const body = child(element, P, 'txBody');
  const hasText = Boolean(body && isXml(element, P, 'sp') && Array.from(descendants(body, A, 't')).some(run => run.text.trim()));
  const phType = get(child(child(shapeNonvisual(element), P, 'nvPr'), P, 'ph'), 'type');
  const isTitlePlaceholder = phType === 'title' || phType === 'ctrTitle' || phType === 'subTitle';
  const shape = { shapeId, sourceObject, box, order, hasText, ...(isTitlePlaceholder ? { isTitlePlaceholder: true } : {}) };
  if (!box || hasText || (!isXml(element, P, 'sp') && !isXml(element, P, 'cxnSp'))) return shape;

  const properties = child(element, P, 'spPr'), stroke = child(properties, A, 'ln');
  const xfrm = child(properties, A, 'xfrm');
  const flipH = ['1', 'true'].includes(get(xfrm, 'flipH') ?? '');
  const flipV = ['1', 'true'].includes(get(xfrm, 'flipV') ?? '');
  const connector = child(child(element, P, 'nvCxnSpPr'), P, 'cNvCxnSpPr');
  const startShape = xmlInteger(get(child(connector, A, 'stCxn'), 'id'));
  const endShape = xmlInteger(get(child(connector, A, 'endCxn'), 'id'));
  const head = get(child(stroke, A, 'headEnd'), 'type'), tail = get(child(stroke, A, 'tailEnd'), 'type');
  const headArrow = Boolean(head && head !== 'none');
  const tailArrow = Boolean(tail && tail !== 'none');
  const preset = get(child(properties, A, 'prstGeom'), 'prst');
  const geometry = isXml(element, P, 'cxnSp') ? 'connector'
    : headArrow || tailArrow ? 'arrow-stroke'
    : preset && ARROW_PRESET.test(preset) ? preset
    : child(child(child(properties, A, 'custGeom'), A, 'pathLst'), A, 'path') ? 'custom-path' : undefined;
  if (!geometry) return shape;
  return { ...shape, diagram: { sourceObject, bounds: box, geometry,
    ...(startShape && { startShape }), ...(endShape && { endShape }),
    ...(headArrow && { headArrow: true as const }), ...(tailArrow && { tailArrow: true as const }),
    ...(flipH && { flipH: true as const }), ...(flipV && { flipV: true as const }) } };
}

function area(box: PptxBox): number {
  return (box[2] - box[0]) * (box[3] - box[1]);
}

function sharedArea(a: PptxBox, b: PptxBox): number {
  if (!intersectsBox(a, b)) return 0;
  const width = Math.min(a[2], b[2]) - Math.max(a[0], b[0]);
  const height = Math.min(a[3], b[3]) - Math.max(a[1], b[1]);
  return width * height;
}

function allNumericValues(table: PptxTable): boolean {
  const { num_rows: rows, num_cols: columns, table_cells: cells } = table.data;
  const numeric = /^[+-]?\p{Nd}+(?:[.,:/-]\p{Nd}+)*$/u;
  return rows >= 2 && columns >= 2 && cells.length === rows * columns
    && cells.every(cell => cell.row_span === 1 && cell.col_span === 1 && numeric.test(cell.rawText.trim()));
}

function compactLabel(parts: readonly string[]): string {
  const joined = parts.join(' ').replace(/\s+/gu, ' ').trim();
  if (!joined) return '';
  const scalars = [...joined];
  return scalars.length <= MAX_CONNECTION_LABEL ? joined : scalars.slice(0, MAX_CONNECTION_LABEL - 1).join('') + '…';
}

function connectorRelation(shape: PptxOverlayShape): PptxDiagramConnection['relation'] {
  if (shape.headArrow && shape.tailArrow) return '<->';
  if (shape.tailArrow) return '->';
  if (shape.headArrow) return '<-';
  return '--';
}

function shapeTextMap(sourcePart: string, texts: readonly PptxText[]): Map<number, string> {
  const prefix = `${sourcePart}#shape-`;
  const grouped = new Map<number, string[]>();
  for (const item of texts) {
    if (item.generated || item.content_layer !== 'body' || !item.sourceObject?.startsWith(prefix)) continue;
    const match = /^(\d+)(?:\/|$)/.exec(item.sourceObject.slice(prefix.length));
    if (!match) continue;
    const id = Number(match[1]);
    const value = (item.readingText ?? item.text).trim();
    if (!value) continue;
    const list = grouped.get(id) ?? [];
    list.push(value);
    grouped.set(id, list);
  }
  const labels = new Map<number, string>();
  for (const [id, parts] of grouped) {
    const label = compactLabel(parts);
    if (label) labels.set(id, label);
  }
  return labels;
}

function pointToBoxDistance(x: number, y: number, box: PptxBox): number {
  const dx = x < box[0] ? box[0] - x : x > box[2] ? x - box[2] : 0;
  const dy = y < box[1] ? box[1] - y : y > box[3] ? y - box[3] : 0;
  return Math.hypot(dx, dy);
}

function connectorEndpoints(shape: PptxOverlayShape): { start: [number, number]; end: [number, number]; mid: [number, number] } {
  const [l, t, r, b] = shape.bounds;
  const x1 = shape.flipH ? r : l;
  const x2 = shape.flipH ? l : r;
  const y1 = shape.flipV ? b : t;
  const y2 = shape.flipV ? t : b;
  return {
    start: [x1, y1],
    end: [x2, y2],
    mid: [(x1 + x2) / 2, (y1 + y2) / 2],
  };
}

function findUniqueSnapTarget(
  point: readonly [number, number],
  textShapes: readonly { shapeId: number; box: PptxBox }[],
  tolerance: number,
): number | undefined {
  let bestId: number | undefined;
  let bestDist = tolerance;
  let secondDist = Infinity;
  for (const candidate of textShapes) {
    const dist = pointToBoxDistance(point[0], point[1], candidate.box);
    if (dist <= tolerance) {
      if (dist < bestDist) {
        secondDist = bestDist;
        bestDist = dist;
        bestId = candidate.shapeId;
      } else if (dist < secondDist) {
        secondDist = dist;
      }
    }
  }
  if (bestId === undefined) return undefined;
  // Require unambiguous snap when two targets are both nearly touching the endpoint
  if (secondDist <= tolerance && secondDist - bestDist < tolerance * 0.25) return undefined;
  return bestId;
}

export function inspectSlideLayout(
  page: PptxPage,
  trees: readonly PptxShapeNode[],
  sourceTables: readonly PptxTable[],
  sourceTexts: readonly PptxText[] = [],
  config?: Partial<Pick<DocumentConfig, 'connectorSnapToleranceEmu' | 'connectorLabelDistanceEmu'>>,
): void {
  const snapTolerance = nonnegativeConfigValue(config?.connectorSnapToleranceEmu, DEFAULT_CONFIG.connectorSnapToleranceEmu);
  const labelDistance = nonnegativeConfigValue(config?.connectorLabelDistanceEmu, DEFAULT_CONFIG.connectorLabelDistanceEmu);
  const shapes = Array.from(visibleShapes(trees), (node, index) => shapeInfo(node, page.sourcePart, index));
  const ordered = new Map(shapes.map(shape => [shape.sourceObject, shape]));
  const tables = sourceTables.flatMap(table => {
    if (!table.geometryTrusted || !table.sourceObject.endsWith('/table')) return [];
    const shape = ordered.get(table.sourceObject.slice(0, -'/table'.length));
    return shape?.box ? [{ table, box: shape.box, order: shape.order }] : [];
  });
  for (const { table, box, order } of tables) {
    for (const candidate of shapes) {
      if (candidate.order <= order || !candidate.diagram || !candidate.box || !intersectsBox(box, candidate.box)) continue;
      const overlay = candidate.diagram;
      if (overlay.geometry === 'custom-path'
        && (candidate.box[0] < box[0] || candidate.box[2] > box[2] || candidate.box[1] < box[1] || candidate.box[3] > box[3])) continue;
      (table.visualOverlays ??= []).push(overlay);
      if (table.visualOverlays.length === MAX_EVIDENCE_PER_OBJECT) break;
    }
    for (const other of tables) {
      if (other.order === order || !other.table.sourceOrdinal) continue;
      const overlap = sharedArea(box, other.box);
      if (overlap < 0.15 * Math.min(area(box), area(other.box))) continue;
      (table.overlappingTables ??= []).push({
        ordinal: other.table.sourceOrdinal, sourceObject: other.table.sourceObject, position: other.order > order ? 'above' : 'below',
      });
      if (table.cellHeaderPolicy !== 'explicit' && other.order < order && overlap > 0.95 * area(box) && allNumericValues(table)) {
        table.cellHeaderPolicy = 'explicit';
        for (const cell of table.data.table_cells) cell.column_header = false;
      }
      if (table.overlappingTables.length === MAX_EVIDENCE_PER_OBJECT) break;
    }
  }
  const diagram = shapes.flatMap(shape => shape.diagram && shape.diagram.geometry !== 'custom-path'
    && (shape.diagram.startShape || shape.diagram.endShape || !tables.some(({ box }) => shape.box && intersectsBox(box, shape.box)))
    ? [shape.diagram] : []);
  const links = diagram.filter(shape => shape.startShape || shape.endShape).length;
  if (links >= 2 || (diagram.length >= 3 && shapes.filter(shape => shape.hasText).length >= 3)) {
    page.diagramShapes = diagram.slice(0, MAX_EVIDENCE_PER_OBJECT);
  }
  const labels = shapeTextMap(page.sourcePart, sourceTexts);
  if (labels.size) {
    const connections: PptxDiagramConnection[] = [];
    const connectionShapes: PptxOverlayShape[] = [];
    const textShapes = shapes.flatMap(shape =>
      shape.hasText && shape.box && labels.has(shape.shapeId)
        ? [{ shapeId: shape.shapeId, box: shape.box, text: labels.get(shape.shapeId)!, isTitle: Boolean(shape.isTitlePlaceholder) }]
        : [],
    );

    // 1) Deterministic source-bound connectors (stCxn / endCxn)
    for (const shape of shapes) {
      const connector = shape.diagram;
      if (!connector || connector.geometry !== 'connector' || !connector.startShape || !connector.endShape) continue;
      if (connector.startShape === connector.endShape) continue;
      const from = labels.get(connector.startShape);
      const to = labels.get(connector.endShape);
      if (!from || !to) continue;
      connections.push({
        sourceObject: connector.sourceObject,
        fromShape: connector.startShape,
        toShape: connector.endShape,
        from,
        to,
        relation: connectorRelation(connector),
      });
      connectionShapes.push(connector);
      if (connections.length === MAX_EVIDENCE_PER_OBJECT) break;
    }

    // 2) Geometric snap inference for unbound arrow strokes / connectors
    if (snapTolerance > 0 && textShapes.length >= 2 && connections.length < MAX_EVIDENCE_PER_OBJECT) {
      for (const shape of shapes) {
        const connector = shape.diagram;
        if (!connector || connector.startShape || connector.endShape) continue;
        if (!(connector.headArrow || connector.tailArrow)) continue;
        if (connector.geometry !== 'connector' && connector.geometry !== 'arrow-stroke') continue;
        const { start, end } = connectorEndpoints(connector);
        const startId = findUniqueSnapTarget(start, textShapes, snapTolerance);
        const endId = findUniqueSnapTarget(end, textShapes, snapTolerance);
        if (!startId || !endId || startId === endId) continue;
        const from = labels.get(startId);
        const to = labels.get(endId);
        if (!from || !to) continue;
        connections.push({
          sourceObject: connector.sourceObject,
          fromShape: startId,
          toShape: endId,
          from,
          to,
          relation: connectorRelation(connector),
          inferred: true,
        });
        connectionShapes.push(connector);
        if (connections.length === MAX_EVIDENCE_PER_OBJECT) break;
      }
    }

    // 3) Attach standalone short text boxes near connector midpoints as edge labels
    if (labelDistance > 0 && connections.length > 0) {
      const endpointIds = new Set<number>();
      for (const conn of connections) {
        endpointIds.add(conn.fromShape);
        endpointIds.add(conn.toShape);
      }
      const usedLabelIds = new Set<number>();
      const candidateLabels = textShapes.filter(s => {
        if (endpointIds.has(s.shapeId) || s.isTitle) return false;
        if (Array.from(s.text).length > MAX_EDGE_LABEL_CHARS) return false;
        const w = s.box[2] - s.box[0];
        const h = s.box[3] - s.box[1];
        return w > 0 && h > 0 && w <= MAX_EDGE_LABEL_WIDTH_EMU && h <= MAX_EDGE_LABEL_HEIGHT_EMU;
      });
      const boxByShapeId = new Map(textShapes.map(s => [s.shapeId, s.box]));
      for (let i = 0; i < connections.length; i++) {
        const conn = connections[i]!;
        const overlay = connectionShapes[i]!;
        const fromBox = boxByShapeId.get(conn.fromShape);
        const toBox = boxByShapeId.get(conn.toShape);
        const { start, end, mid } = connectorEndpoints(overlay);
        const dx = end[0] - start[0];
        const dy = end[1] - start[1];
        const segLenSq = dx * dx + dy * dy;
        let best: { shapeId: number; text: string; dist: number } | undefined;
        for (const cand of candidateLabels) {
          if (usedLabelIds.has(cand.shapeId)) continue;
          const cx = (cand.box[0] + cand.box[2]) / 2;
          const cy = (cand.box[1] + cand.box[3]) / 2;
          if (segLenSq > 0) {
            const t = ((cx - start[0]) * dx + (cy - start[1]) * dy) / segLenSq;
            if (t < 0.1 || t > 0.9) continue;
          }
          const dist = Math.min(Math.hypot(cx - mid[0], cy - mid[1]), pointToBoxDistance(mid[0], mid[1], cand.box));
          if (dist > labelDistance) continue;
          const distToFrom = fromBox ? pointToBoxDistance(cx, cy, fromBox) : Infinity;
          const distToTo = toBox ? pointToBoxDistance(cx, cy, toBox) : Infinity;
          if (dist >= Math.min(distToFrom, distToTo)) continue;
          if (!best || dist < best.dist) {
            best = { shapeId: cand.shapeId, text: cand.text, dist };
          }
        }
        if (best) {
          conn.label = best.text;
          usedLabelIds.add(best.shapeId);
        }
      }
    }

    if (connections.length) page.diagramConnections = connections;
  }
}
