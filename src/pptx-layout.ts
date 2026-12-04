import { intersectsBox } from './pptx-geometry.js';
import { shapeNonvisual } from './pptx-placeholders.js';
import type { PptxBox, PptxOverlayShape, PptxPage, PptxShapeNode, PptxTable } from './pptx-types.js';
import { A, P, child, descendants, get, isXml, xmlInteger } from './pptx-xml.js';

const MAX_EVIDENCE_PER_OBJECT = 64;
const ARROW_PRESET = /^(?:.*arrow|.*connector\d*|line|arc|.*brace|.*bracket|chevron)$/iu;

interface ShapeInfo {
  sourceObject: string;
  box: PptxBox | null;
  order: number;
  hasText: boolean;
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
  const shape = { sourceObject, box, order, hasText };
  if (!box || hasText || (!isXml(element, P, 'sp') && !isXml(element, P, 'cxnSp'))) return shape;

  const properties = child(element, P, 'spPr'), stroke = child(properties, A, 'ln');
  const connector = child(child(element, P, 'nvCxnSpPr'), P, 'cNvCxnSpPr');
  const startShape = xmlInteger(get(child(connector, A, 'stCxn'), 'id'));
  const endShape = xmlInteger(get(child(connector, A, 'endCxn'), 'id'));
  const head = get(child(stroke, A, 'headEnd'), 'type'), tail = get(child(stroke, A, 'tailEnd'), 'type');
  const preset = get(child(properties, A, 'prstGeom'), 'prst');
  const geometry = isXml(element, P, 'cxnSp') ? 'connector'
    : [head, tail].some(type => type && type !== 'none') ? 'arrow-stroke'
    : preset && ARROW_PRESET.test(preset) ? preset
    : child(child(child(properties, A, 'custGeom'), A, 'pathLst'), A, 'path') ? 'custom-path' : undefined;
  if (!geometry) return shape;
  return { ...shape, diagram: { sourceObject, bounds: box, geometry,
    ...(startShape && { startShape }), ...(endShape && { endShape }) } };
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

export function inspectSlideLayout(page: PptxPage, trees: readonly PptxShapeNode[], sourceTables: readonly PptxTable[]): void {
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
}
