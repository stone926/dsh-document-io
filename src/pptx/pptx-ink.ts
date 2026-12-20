import { DocumentError } from '../errors.js';
import { inkEvidence, inkTransform, INKML } from '../office/ink.js';
import { pictureCaption } from '../office/object-caption.js';
import type { XmlNode } from '../word/word-xml.js';
import type { XlsxRelationship } from '../xlsx/xlsx-opc.js';
import type { PptxBox, PptxPicture, PptxShapeNode } from './pptx-types.js';
import { leafPptxShapes } from './pptx-ppt-source-ole.js';
import { pptxRelationshipKind, type PptxPackage } from './pptx-package.js';
import { intersectsBox, union } from './pptx-geometry.js';
import { A, P, P14, R, child, descendants, get, qattr, xmlInteger } from './pptx-xml.js';

export interface SlideInk {
  part: string;
  relationship: string;
  traces: number;
  transform?: ReturnType<typeof inkTransform>;
  maskPen?: string;
}
export interface InkLayer {
  traces: number;
  members: number[]; // slide-local source picture ordinals, in paint order
  background?: number;
}
export interface InkPlacement {
  box: PptxBox;
  pictureIndex: number;
  maskPen?: string;
}
type Appearance = { node: PptxShapeNode; picture: PptxPicture; box: PptxBox };
const MAX_PARTS = 256;

function penMask(root: XmlNode) {
  const brushes = [...descendants(root, INKML, 'brush')];
  const properties = [...descendants(root, INKML, 'brushProperty')];
  const ops = properties.filter(p => get(p, 'name') === 'rasterOp');
  if (!ops.length || ops.every(p => get(p, 'value') === 'copyPen')) return;
  if (brushes.length !== 1 || ops.length !== 1 || get(ops[0], 'value') !== 'maskPen') return false;
  const colors = properties.filter(p => get(p, 'name') === 'color');
  const color = get(colors[0], 'value');
  return colors.length === 1 && color && /^#[a-fA-F\d]{6}$/u.test(color) ? color : false;
}

// The alternate rectangle includes the brush and a transparent gutter.
// It must enclose the primary content at the same centre. Compare local
// coordinates before the group's positive scale and translation.
function matchingFrames(source: XmlNode, picture: XmlNode) {
  const primary = child(source, P14, 'xfrm'), fallback = child(child(picture, P, 'spPr'), A, 'xfrm');
  if (!primary || !fallback || ['rot', 'flipH', 'flipV'].some(k => !['0', 'false'].includes(get(primary, k) ?? '0'))) return false;
  for (const axis of ['x', 'y']) {
    const pos = (n: XmlNode) => xmlInteger(get(child(n, A, 'off'), axis));
    const size = (n: XmlNode) => xmlInteger(get(child(n, A, 'ext'), 'c' + axis));
    const a = pos(primary), b = pos(fallback), w = size(primary), width = size(fallback);
    if (a === undefined || b === undefined || !w || !width || w < 0 || width < w - 2
      || Math.abs(a + w / 2 - b - width / 2) > Math.max(2, width * .03)) return false;
  }
  return true;
}

function covers(base: PptxBox, mark: PptxBox) {
  const w = mark[2] - mark[0], h = mark[3] - mark[1];
  const x = Math.min((base[2] - base[0]) * .015, w * .2), y = Math.min((base[3] - base[1]) * .015, h * .2);
  return mark[0] >= base[0] - x && mark[1] >= base[1] - y && mark[2] <= base[2] + x && mark[3] <= base[3] + y;
}

function plain(node: PptxShapeNode, picture: PptxPicture | undefined): Appearance | undefined {
  if (!picture?.plainPlacement || !picture.sourceOrdinal || picture.content_layer !== 'body' || !node.box
    || pictureCaption(picture) || picture.equationPreview || picture.modelPreview) return;
  return { node, picture, box: node.box };
}

function plan(marks: Appearance[], backdrop?: Appearance) {
  if (!marks.length || marks.length > MAX_PARTS) return;
  const area = union(marks.map(m => m.box))!;
  const base = backdrop && marks.every(m => covers(backdrop.box, m.box)) ? backdrop : undefined;
  if (!base && marks.length < 2) return;
  const items = base ? [base, ...marks] : marks;
  const layer: InkLayer = { traces: marks.reduce((n, m) => n + m.picture.ink!.traces, 0),
    members: items.map(m => m.picture.sourceOrdinal!), ...(base && { background: base.picture.sourceOrdinal }) };
  const placements: InkPlacement[] = items.map(({ picture, box }) => ({
    box, pictureIndex: Number(picture.self_ref.slice('#/pictures/'.length)), maskPen: picture.ink?.maskPen,
  }));
  return { layer, placements, box: base ? union([base.box, area])! : area };
}

// Adjacent ink-only groups can build a single graph. Keep paint order,
// including across group boundaries. An intervening object ends a run.
// A single plain image directly underneath can supply the marked text.
export async function slideInk(pkg: PptxPackage, shapes: PptxShapeNode[], relationships: ReadonlyMap<string, XlsxRelationship>,
  pictures: ReadonlyMap<PptxShapeNode, PptxPicture>, sourceOf: (element: XmlNode) => XmlNode | undefined) {
  const plans: NonNullable<ReturnType<typeof plan>>[] = [];
  let backdrop: Appearance | undefined, marks: Appearance[] = [], count = 0, valid = true;
  const intervening: PptxBox[] = [];
  const finish = () => {
    const overlaps = intervening.some(box => marks.some(m => intersectsBox(box, m.box)));
    const result = valid && plan(marks, overlaps ? undefined : backdrop);
    intervening.length = 0;
    if (result) plans.push(result);
    marks = [];
    valid = true;
    backdrop = undefined;
  };
  for (const node of leafPptxShapes(shapes)) {
    const source = sourceOf(node.element), picture = pictures.get(node);
    const appearance = plain(node, picture);
    if (!source || node.hidden) {
      if (backdrop && !marks.length && valid && node.gridTrusted && node.box && node.element.local === 'sp' && intervening.length < 8) {
        intervening.push(node.box);
        continue;
      }
      finish();
      backdrop = appearance;
      continue;
    }
    if (++count > MAX_PARTS) { valid = false; break; }
    const relationship = qattr(source, R, 'id'), rel = relationship && relationships.get(relationship);
    const part = rel && pptxRelationshipKind(rel) === 'customXml' && pkg.target(rel);
    if (!picture || !part || !relationship || pkg.contentType(part) !== 'application/inkml+xml'
        || (pkg.archive.size(part) ?? Infinity) > 256 * 1024) { valid = false; continue; }
    let root: XmlNode;
    try { root = await pkg.xml(part, 'ink', INKML); }
    catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
      valid = false;
      continue;
    }
    const evidence = inkEvidence(root);
    if (!evidence?.traces) { valid = false; continue; }
    const maskPen = penMask(root);
    picture.ink = { part, relationship, traces: evidence.traces, transform: inkTransform(source), ...(maskPen && { maskPen }) };
    const fill = child(node.element, P, 'blipFill');
    if (!appearance || maskPen === false || !matchingFrames(source, node.element)
      || child(fill, A, 'srcRect') || child(child(fill, A, 'stretch'), A, 'fillRect')?.attrs.length) valid = false;
    else marks.push(appearance);
  }
  finish();
  return plans;
}
