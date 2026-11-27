import { A, P, child, get, isNamespace, xmlInteger } from './pptx-xml.js';
import { SHAPE_TAGS, matchingPlaceholder, placeholderOf, placeholderType, shapeNonvisual, shapeTreeElement } from './pptx-text.js';
import type { PptxBox, PptxShapeNode } from './pptx-types.js';
import type { XmlNode } from './word-xml.js';

type Matrix = readonly [number, number, number, number, number, number];
type Dimensions = readonly [number, number, number, number];
type Frame = readonly [...Dimensions, rotation: number, flipH: boolean, flipV: boolean];
const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];
const TURN = 360 * 60_000;
const MASTER_TYPES = new Map([
  ...['body', 'chart', 'clipArt', 'dgm', 'media', 'obj', 'pic', 'subTitle', 'tbl'].map(type => [type, 'body'] as const),
  ['ctrTitle', 'title'], ['title', 'title'], ['dt', 'dt'], ['ftr', 'ftr'], ['sldNum', 'sldNum'],
]);

function translation(x: number, y: number): Matrix {
  return [1, 0, 0, 1, x, y];
}

function compose(outer: Matrix, inner: Matrix): Matrix {
  const [a, b, c, d, e, f] = outer, [g, h, i, j, k, m] = inner;
  return [a * g + c * h, b * g + d * h, a * i + c * j, b * i + d * j, a * k + c * m + e, b * k + d * m + f];
}

function aboutCenter(width: number, height: number, degrees: number, flipH: boolean, flipV: boolean): Matrix {
  const x = width / 2, y = height / 2, sx = flipH ? -1 : 1, sy = flipV ? -1 : 1;
  const angle = degrees * (Math.PI / 180), cosine = Math.cos(angle), sine = Math.sin(angle);
  const a = cosine * sx, b = sine * sx, c = -sine * sy, d = cosine * sy;
  return [a, b, c, d, x - a * x - c * y, y - b * x - d * y];
}

function dimensions(offset: XmlNode | undefined, extent: XmlNode | undefined): Dimensions | null {
  const x = xmlInteger(get(offset, 'x')), y = xmlInteger(get(offset, 'y'));
  const width = xmlInteger(get(extent, 'cx')), height = xmlInteger(get(extent, 'cy'));
  return x !== undefined && y !== undefined && width !== undefined && height !== undefined && width >= 0 && height >= 0
    ? [x, y, width, height] : null;
}

function frame(node: XmlNode): Frame | null {
  const values = dimensions(child(node, A, 'off'), child(node, A, 'ext'));
  const rotation = xmlInteger(get(node, 'rot') ?? '0');
  const flipH = get(node, 'flipH'), flipV = get(node, 'flipV');
  return values && rotation !== undefined ? [...values, ((rotation % TURN + TURN) % TURN) / 60_000,
    flipH === '1' || flipH === 'true', flipV === '1' || flipV === 'true'] : null;
}

function transform(shape: XmlNode): XmlNode | undefined {
  return child(child(shape, P, 'spPr'), A, 'xfrm') ?? child(child(shape, P, 'grpSpPr'), A, 'xfrm') ?? child(shape, P, 'xfrm');
}

function groupMatrix(node: XmlNode | undefined): Matrix | null {
  if (!node) return IDENTITY;
  const own = frame(node);
  if (!own) return null;
  const offset = child(node, A, 'chOff'), extent = child(node, A, 'chExt');
  const inner = !offset && !extent ? own : dimensions(offset, extent);
  const [x, y, width, height, rotation, flipH, flipV] = own;
  if (!inner || width !== 0 && inner[2] === 0 || height !== 0 && inner[3] === 0) return null;
  const sx = inner[2] ? width / inner[2] : 1, sy = inner[3] ? height / inner[3] : 1;
  const placed = compose(translation(x, y), compose(aboutCenter(width, height, rotation, flipH, flipV),
    [sx, 0, 0, sy, -inner[0] * sx, -inner[1] * sy]));
  return placed.every(Number.isFinite) ? placed : null;
}

export function groupTransform(shape: XmlNode): readonly [scaleX: number, scaleY: number, shiftX: number, shiftY: number] | null {
  const node = child(child(shape, P, 'grpSpPr'), A, 'xfrm');
  if (!node || ['rot', 'flipH', 'flipV'].some(key => !['0', 'false'].includes(get(node, key) ?? '0'))
    || ['off', 'ext', 'chOff', 'chExt'].some(key => !child(node, A, key))) return null;
  const extent = child(node, A, 'chExt');
  if (!xmlInteger(get(extent, 'cx')) || !xmlInteger(get(extent, 'cy'))) return null;
  const matrix = groupMatrix(node);
  return matrix && matrix[0] > 0 && matrix[3] > 0 ? [matrix[0], matrix[3], matrix[4], matrix[5]] : null;
}

const UNIT_SCALE = new Map([['in', 914400], ['cm', 360000], ['mm', 36000], ['pt', 12700], ['pc', 152400], ['pi', 152400]]);

export function drawingCoordinate(value: string | undefined): number | undefined {
  const measurement = value && /^([+-]?(?:\d+(?:\.\d*)?|\.\d+))(in|cm|mm|pt|pc|pi)$/.exec(value);
  if (!measurement) return xmlInteger(value);
  const scaled = Math.trunc(Number(measurement[1]) * UNIT_SCALE.get(measurement[2]!)!);
  return Number.isSafeInteger(scaled) ? scaled : undefined;
}

function sourceDimensions(node: XmlNode | undefined): (number | undefined)[] {
  const offset = child(node, A, 'off'), extent = child(node, A, 'ext');
  return [drawingCoordinate(get(offset, 'x')), drawingCoordinate(get(offset, 'y')),
    xmlInteger(get(extent, 'cx')), xmlInteger(get(extent, 'cy'))];
}

function inheritedFrame(shape: XmlNode, layout: XmlNode | undefined, master: XmlNode | undefined): Frame | null {
  if (shape.local !== 'sp' && shape.local !== 'pic') return null;
  const placeholder = placeholderOf(shape), layoutShape = placeholder && matchingPlaceholder(layout, placeholder, 'idx');
  if (!layoutShape) return null;
  const effective = sourceDimensions(transform(layoutShape));
  if (effective.some(value => value === undefined)) {
    const layoutPlaceholder = placeholderOf(layoutShape)!;
    const masterType = MASTER_TYPES.get(placeholderType(layoutPlaceholder));
    const masterShape = masterType && matchingPlaceholder(master, layoutPlaceholder, 'type', masterType);
    if (masterShape) {
      const values = sourceDimensions(transform(masterShape));
      for (let i = 0; i < effective.length; i++) effective[i] ??= values[i];
    }
  }
  const [x, y, width, height] = effective;
  return x !== undefined && y !== undefined && width !== undefined && height !== undefined && width >= 0 && height >= 0
    ? [x, y, width, height, 0, false, false] : null;
}

function slideBox(own: Frame, matrix: Matrix): PptxBox | null {
  const [x, y, width, height, rotation] = own;
  const [a, b, c, d, e, f] = compose(matrix, compose(translation(x, y), aboutCenter(width, height, rotation, false, false)));
  const xs = [e, a * width + e, c * height + e, a * width + c * height + e];
  const ys = [f, b * width + f, d * height + f, b * width + d * height + f];
  const box: PptxBox = [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
  return box.every(Number.isFinite) ? box : null;
}

export function shapeTree(root: XmlNode, fallbacks: readonly (XmlNode | undefined)[] = []): PptxShapeNode[] {
  function visit(parent: XmlNode, matrix: Matrix | null, top: boolean): PptxShapeNode[] {
    const result: PptxShapeNode[] = [];
    for (const element of parent.children) {
      if (!isNamespace(element.ns, P) || !SHAPE_TAGS.has(element.local)) continue;
      const node = transform(element);
      const own = node ? frame(node) : top ? inheritedFrame(element, fallbacks[0], fallbacks[1]) : null;
      const box = own && matrix ? slideBox(own, matrix) : null;
      const gridTrusted = Boolean(box && own && matrix && box[0] < box[2] && box[1] < box[3]
        && matrix[0] > 0 && matrix[3] > 0 && matrix[1] === 0 && matrix[2] === 0 && own[4] === 0 && !own[5] && !own[6]);
      const isGroup = element.local === 'grpSp';
      const local = isGroup && matrix ? groupMatrix(child(child(element, P, 'grpSpPr'), A, 'xfrm')) : null;
      const children = isGroup ? visit(element, matrix && local && compose(matrix, local), false) : [];
      const shapeId = xmlInteger(get(child(shapeNonvisual(element), P, 'cNvPr'), 'id')) ?? 0;
      result.push({ element, shapeId, box, gridTrusted, isGroup, children });
    }
    return result;
  }
  const tree = shapeTreeElement(root);
  return tree ? visit(tree, IDENTITY, true) : [];
}

export function union(boxes: readonly (PptxBox | null)[]): PptxBox | null {
  let result: PptxBox | null = null;
  for (const box of boxes) if (box) {
    result = result ? [Math.min(result[0], box[0]), Math.min(result[1], box[1]),
      Math.max(result[2], box[2]), Math.max(result[3], box[3])] : box;
  }
  return result;
}
