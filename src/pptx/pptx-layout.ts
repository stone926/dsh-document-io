import { collectOutline, shortStroke } from './pptx-outlines.js';
import type { diagramColors, DiagramPaint } from './pptx-diagram-colors.js';
import { shapeParagraphs } from '../office/shape-labels.js';
import { lineAttributes, readConnector, shapeGraph, type ShapeConnector, type ShapeNode } from '../office/shape-graph.js';
import { nonnegativeConfigValue } from '../config.js';
import { currentRecoveryMode } from '../recovery-policy.js';
import { intersectsBox } from './pptx-geometry.js';
import { shapeNonvisual } from './pptx-placeholders.js';
import type { PptxBox, PptxDiagramConnection, PptxOverlayShape, PptxPage, PptxShapeNode, PptxShapeTransform, PptxTable, PptxText } from './pptx-types.js';
import { A, P, child, children, descendants, get, isXml, xmlInteger } from './pptx-xml.js';
import { BLOCK_ARROW_SPEC, connectorEndpoints, nearest, pointToBoxDistance, snapArrow } from './pptx-connectors.js';

const MAX_EVIDENCE_PER_OBJECT = 64;
const MAX_EDGE_LABEL_CHARS = 32;
const MAX_EDGE_LABEL_WIDTH_EMU = 1_600_000;
const MAX_EDGE_LABEL_HEIGHT_EMU = 650_000;
const ARROW_PRESET = /^(?:.*arrow|.*connector\d*|line|arc|.*brace|.*bracket|chevron)$/iu;

interface ShapeInfo {
  shapeId: number;
  sourceObject: string;
  box: PptxBox | null;
  transform?: PptxShapeTransform;
  order: number;
  hasText: boolean;
  isTitlePlaceholder?: boolean;
  diagram?: PptxOverlayShape;
}

function* visibleShapes(nodes: readonly PptxShapeNode[], group?: number): Generator<{ node: PptxShapeNode; group?: number }> {
  for (const node of nodes) {
    if (node.hidden) continue;
    if (node.isGroup) yield* visibleShapes(node.children, node.shapeId);
    else yield { node, group };
  }
}

function shapeInfo(node: PptxShapeNode, part: string, order: number, paint?: DiagramPaint): ShapeInfo {
  const { box, element, shapeId } = node, sourceObject = `${part}#shape-${shapeId}`;
  const body = child(element, P, 'txBody');
  const hasText = Boolean(body && isXml(element, P, 'sp') && Array.from(descendants(body, A, 't')).some(run => run.text.trim()));
  const phType = get(child(child(shapeNonvisual(element), P, 'nvPr'), P, 'ph'), 'type');
  const isTitlePlaceholder = phType === 'title' || phType === 'ctrTitle' || phType === 'subTitle';
  const shape = { shapeId, sourceObject, box, ...(node.transform ? { transform: node.transform } : {}), order, hasText, ...(isTitlePlaceholder ? { isTitlePlaceholder: true } : {}) };
  if (!box || (!isXml(element, P, 'sp') && !isXml(element, P, 'cxnSp'))) return shape;

  const properties = child(element, P, 'spPr'), stroke = child(properties, A, 'ln');
  const xfrm = child(properties, A, 'xfrm');
  const flipH = ['1', 'true'].includes(get(xfrm, 'flipH') ?? '');
  const flipV = ['1', 'true'].includes(get(xfrm, 'flipV') ?? '');
  const rotation = node.transform?.rotation;
  const connector = child(child(element, P, 'nvCxnSpPr'), P, 'cNvCxnSpPr');
  const startShape = xmlInteger(get(child(connector, A, 'stCxn'), 'id'));
  const endShape = xmlInteger(get(child(connector, A, 'endCxn'), 'id'));
  const { head, tail } = paint?.traits ?? lineAttributes(stroke);
  const headArrow = Boolean(head && head !== 'none');
  const tailArrow = Boolean(tail && tail !== 'none');
  const preset = get(child(properties, A, 'prstGeom'), 'prst');
  const block = preset && Object.hasOwn(BLOCK_ARROW_SPEC, preset);
  if (hasText && !block || isXml(element, P, 'cxnSp') && (paint?.noLine || child(stroke, A, 'noFill'))) return shape;
  const geometry = isXml(element, P, 'cxnSp') ? 'connector'
    : block ? preset
    : headArrow || tailArrow ? 'arrow-stroke'
    : preset && ARROW_PRESET.test(preset) ? preset
    : child(child(child(properties, A, 'custGeom'), A, 'pathLst'), A, 'path') ? 'custom-path' : undefined;
  if (!geometry) return shape;
  return { ...shape, diagram: { sourceObject, bounds: box, geometry,
    ...(startShape && { startShape }), ...(endShape && { endShape }),
    ...(headArrow && { headArrow: true as const }), ...(tailArrow && { tailArrow: true as const }),
    ...(flipH && { flipH: true as const }), ...(flipV && { flipV: true as const }),
    ...(rotation ? { rotation } : {}) } };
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
    const source = item.placedShape ?? item.sourceObject;
    if (item.generated || item.content_layer !== 'body' || !source?.startsWith(prefix)) continue;
    const match = /^(\d+)(?:\/|$)/.exec(source.slice(prefix.length));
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
    const label = shapeParagraphs(parts);
    if (label) labels.set(id, label);
  }
  return labels;
}

export function inspectSlideLayout(
  page: PptxPage,
  trees: readonly PptxShapeNode[],
  sourceTables: readonly PptxTable[],
  sourceTexts: readonly PptxText[] = [],
  config?: { connectorSnapToleranceEmu?: number; connectorLabelDistanceEmu?: number; colors?: ReturnType<typeof diagramColors> },
): void {
  const snapTolerance = nonnegativeConfigValue(config?.connectorSnapToleranceEmu, 180000);
  const labelDistance = nonnegativeConfigValue(config?.connectorLabelDistanceEmu, 270000);
  const labels = shapeTextMap(page.sourcePart, sourceTexts);
  const nodes: ShapeNode[] = [], connectors: ShapeConnector[] = [];
  const visible = Array.from(visibleShapes(trees));
  const seen = new Set<number>();
  for (const { node } of visible) {
    // Source text records share a path prefix when their IDs collide.
    if (seen.has(node.shapeId)) labels.delete(node.shapeId);
    seen.add(node.shapeId);
  }
  const colors = visible.some(entry => isXml(entry.node.element, P, 'cxnSp')) ? config?.colors : undefined;
  const shapes = visible.map(({ node, group }, index) => {
    const { element, shapeId } = node;
    const properties = child(element, P, 'spPr');
    const style = child(element, P, 'style');
    const paint = colors?.(properties, style);
    const shape = shapeInfo(node, page.sourcePart, index, paint);
    const text = labels.get(shapeId);
    const { transform, box } = node;
    const preset = shape.diagram?.geometry;
    if (box && transform && !text && preset && /^(?:left|right)(?:Brace|Bracket)$/u.test(preset)
      && !paint?.noLine && !child(child(properties, A, 'ln'), A, 'noFill')
      && transform.matrix[1] === 0 && transform.matrix[2] === 0) {
      const adjust = children(child(child(properties, A, 'prstGeom'), A, 'avLst'), A, 'gd')
        .find(gd => get(gd, 'name') === 'adj2');
      const ratio = adjust ? Number(/^val (\d+)$/u.exec(get(adjust, 'fmla') ?? '')?.[1]) / 100_000 : 0.5;
      const tip = transform.matrix[5] + transform.matrix[3] * transform.height * ratio;
      if (ratio > 0 && ratio < 1) (page.layoutBraces ??= []).push({ shapeId, box, tip, kind: preset.endsWith('Brace') ? 'brace' : 'bracket',
        openRight: preset.startsWith('left') === (transform.matrix[0] > 0) });
    }
    const emptyOutline = !text && !shape.hasText && !shape.diagram && isXml(element, P, 'sp') && child(properties, A, 'noFill');
    const pictureFrame = isXml(element, P, 'pic') && child(properties, A, 'ln');
    if (properties && (emptyOutline || pictureFrame)) {
      collectOutline(page, node, properties, paint ?? config?.colors?.(properties, style));
    }
    if (isXml(element, P, 'cxnSp')) {
      if (!text && (paint?.noLine || child(child(properties, A, 'ln'), A, 'noFill'))) return shape;
      const binding = child(child(element, P, 'nvCxnSpPr'), P, 'cNvCxnSpPr');
      const connector: ShapeConnector = { ...readConnector(shape.sourceObject, binding, properties, paint?.traits),
        group, stroke: paint?.stroke, label: text };
      const type = get(child(properties, A, 'prstGeom'), 'prst');
      if (!connector.start && !connector.end && shape.diagram && transform && (type === 'line' || type === 'straightConnector1')) {
        const { start, end } = connectorEndpoints(shape.diagram, transform);
        connector.segment = [...start, ...end];
        if (box && !text && !shape.diagram.headArrow && !shape.diagram.tailArrow
          && (!connector.dash || connector.dash === 'solid') && child(properties, A, 'ln')) shortStroke(page, shapeId, box);
      }
      connectors.push(connector);
    } else {
      nodes.push({ id: shapeId > 0 ? shapeId : -(index + 1), sourceObject: shape.sourceObject, text, group, box: shape.box ?? undefined,
        title: shape.isTitlePlaceholder ? true : undefined, fill: paint?.fill, border: paint?.border,
        geometry: isXml(element, P, 'pic') ? 'pic' : get(child(properties, A, 'prstGeom'), 'prst') ?? element.local });
    }
    return shape;
  });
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
  if (connectors.length || labels.size) {
    const heuristic = currentRecoveryMode() === 'heuristic';
    const graph = shapeGraph(nodes, connectors);
    const connections = graph.edges;
    const textShapes = shapes.flatMap(shape =>
      shape.hasText && !shape.diagram && shape.box && labels.has(shape.shapeId)
        ? [{ shapeId: shape.shapeId, box: shape.box, text: labels.get(shape.shapeId)!, isTitle: Boolean(shape.isTitlePlaceholder) }]
        : [],
    );

    // Heuristic geometric snap for unbound connectors, arrow strokes, and single-axis block arrows
    if (heuristic && snapTolerance > 0 && textShapes.length >= 2 && connections.length < MAX_EVIDENCE_PER_OBJECT) {
      const targets = textShapes.filter(candidate => !candidate.isTitle);
      for (const shape of shapes) {
        const connector = shape.diagram;
        if (!connector || !shape.transform || connector.startShape || connector.endShape) continue;
        const block = BLOCK_ARROW_SPEC[connector.geometry];
        const stroke = (connector.geometry === 'connector' || connector.geometry === 'arrow-stroke')
          && (connector.headArrow || connector.tailArrow);
        if (!block && !stroke) continue;
        const ends = snapArrow(connector, shape.transform, targets, snapTolerance);
        if (!ends) continue;
        const { from, to } = ends;
        const label = shape.hasText && labels.get(shape.shapeId);
        connections.push({
          sourceObject: connector.sourceObject,
          fromShape: from.shapeId, toShape: to.shapeId,
          relation: block?.relation ?? connectorRelation(connector),
          ...(label && [...label].length <= MAX_EDGE_LABEL_CHARS && { label }),
          inferred: true,
        });
        if (connections.length === MAX_EVIDENCE_PER_OBJECT) break;
      }
    }

    // Heuristic attachment of standalone short text boxes near connector midpoints as edge labels
    if (heuristic && labelDistance > 0 && connections.length > 0 && connections.length <= MAX_EVIDENCE_PER_OBJECT) {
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
      for (const conn of connections) {
        const shape = ordered.get(conn.sourceObject);
        if (conn.label || !shape?.diagram || !shape.transform) continue;
        const fromBox = boxByShapeId.get(conn.fromShape);
        const toBox = boxByShapeId.get(conn.toShape);
        const { start, end, mid } = connectorEndpoints(shape.diagram, shape.transform);
        const dx = end[0] - start[0];
        const dy = end[1] - start[1];
        const segLenSq = dx * dx + dy * dy;
        if (!(segLenSq > 0)) continue;
        const best = nearest(candidateLabels, labelDistance, cand => {
          if (usedLabelIds.has(cand.shapeId)) return;
          const cx = (cand.box[0] + cand.box[2]) / 2;
          const cy = (cand.box[1] + cand.box[3]) / 2;
          const t = ((cx - start[0]) * dx + (cy - start[1]) * dy) / segLenSq;
          if (t < 0.1 || t > 0.9) return;
          const dist = Math.min(Math.hypot(cx - mid[0], cy - mid[1]), pointToBoxDistance(mid[0], mid[1], cand.box));
          const distToFrom = fromBox ? pointToBoxDistance(cx, cy, fromBox) : Infinity;
          const distToTo = toBox ? pointToBoxDistance(cx, cy, toBox) : Infinity;
          if (dist < Math.min(distToFrom, distToTo)) return dist;
        });
        if (best) {
          conn.label = best.text;
          conn.inferredLabel = true;
          conn.labelShape = best.shapeId;
          usedLabelIds.add(best.shapeId);
        }
      }
    }

    const inferred = new Set(connections.filter(edge => edge.inferred).map(edge => edge.sourceObject));
    graph.unresolved = graph.unresolved.filter(edge => !inferred.has(edge.sourceObject));
    if (connections.length || graph.unresolved.length) page.shapeGraph = graph;
  }
}
