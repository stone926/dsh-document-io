import { OFFICE_CROP_UNITS, officeImageCrop, parseDrawingImageCrop, type OfficeImageCrop } from '../office/office-image-crop.js';
import { DRAWING_NAMESPACES, MARKUP_COMPATIBILITY, VML_NAMESPACE } from './word-graph-builder.js';
import { isWord, OFFICE_RELATIONSHIP_NAMESPACES } from './word-package.js';
import { vmlShapeType, vmlStyle } from './word-vml.js';
import type { WordPictureTransform } from './word-types.js';
import { attr, plainAttr, qualifiedAttr, type XmlNode } from './word-xml.js';

const DRAWING_MAIN = new Set(['http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main']);
const CROP_CONTROLS = new Set(['srcRect', 'fillRect', 'tile']);

// A picture may be used as a texture, a mask or a clipped fragment. Only
// replace text in whole frames. A quarter turn is useful for dot leaders
// inside groups, whose bounds are rotated in the layout reader.
export function wholePictureFrame(image: XmlNode, id: unknown): 'upright' | 'quarter-turn' | undefined {
  if (!id || ['link', 'href', 'src'].some(key => attr(image, key) !== undefined)) return;
  const parent = image.parent;
  if (image.ns === VML_NAMESPACE) {
    if (!parent || parent.ns !== VML_NAMESPACE || parent.local !== 'shape' || vmlShapeType(parent) !== '75'
      || qualifiedAttr(image, 'id', OFFICE_RELATIONSHIP_NAMESPACES) !== id || attr(parent, 'path') !== undefined
      || parent.children.some(n => n !== image && ['imagedata', 'textbox', 'textpath', 'fill'].includes(n.local))) return;
    const style = vmlStyle(parent);
    if (style.has('flip') || style.has('opacity') || attr(image, 'chromakey')) return;
    const angle = Number(style.get('rotation') ?? 0) % 360;
    if (parent.parent?.ns === VML_NAMESPACE && parent.parent.local === 'group') {
      if (Math.abs(angle) % 180 === 90) return 'quarter-turn';
    } else if (!parent.parent || !isWord(parent.parent, 'object') && (!isWord(parent.parent, 'pict') || style.get('position') === 'absolute')) return;
    return angle === 0 ? 'upright' : undefined;
  }
  const picture = parent?.parent, data = picture?.parent, frame = data?.parent?.parent;
  if (!DRAWING_MAIN.has(image.ns) || image.local !== 'blip' || qualifiedAttr(image, 'embed', OFFICE_RELATIONSHIP_NAMESPACES) !== id
    || parent?.local !== 'blipFill' || picture?.local !== 'pic' || !DRAWING_NAMESPACES.has(picture.ns)
    || data?.local !== 'graphicData' || data.children.length !== 1 || frame?.local !== 'inline' || !DRAWING_NAMESPACES.has(frame.ns)
    || parent.children.some(n => n !== image && n.local !== 'stretch' && n.local !== 'srcRect')
    || image.children.some(n => n.local !== 'extLst' || n.children.some(ext => ext.local !== 'ext' ||
      ext.children.some(c => c.local !== 'useLocalDpi' || c.ns !== 'http://schemas.microsoft.com/office/drawing/2010/main')))) return;
  const props = picture.children.filter(n => n.local === 'spPr');
  if (props.length !== 1) return;
  for (const node of props[0]!.children) {
    if (node.local === 'xfrm') {
      if (Number(attr(node, 'rot') ?? 0) !== 0 || ['flipH', 'flipV'].some(k => !/^(?:0|false)$/u.test(attr(node, k) ?? '0'))) return;
    } else if (node.local === 'prstGeom') {
      if (attr(node, 'prst') !== 'rect') return;
    } else if (!['ln', 'noFill'].includes(node.local) && !(node.local === 'effectLst' && !node.children.length)) return;
  }
  return 'upright';
}

function effectiveParent(node: XmlNode): XmlNode | undefined {
  let parent = node.parent;
  while (parent?.ns === MARKUP_COMPATIBILITY) parent = parent.parent;
  return parent;
}

function vmlCropUnits(written: string): number {
  if (/^[+-]?\d+f$/i.test(written)) return Number(written.slice(0, -1)) * OFFICE_CROP_UNITS / 65_536;
  if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)%?$/.test(written)) return NaN;
  return written.endsWith('%') ? Number(written.slice(0, -1)) * (OFFICE_CROP_UNITS / 100) : Number(written) * OFFICE_CROP_UNITS;
}

export function wordPictureCropContext(selected: readonly XmlNode[]): ReadonlyMap<XmlNode, XmlNode[]> {
  const byFill = new Map<XmlNode, XmlNode[]>();
  for (const node of selected) {
    if (!DRAWING_MAIN.has(node.ns) || !CROP_CONTROLS.has(node.local)) continue;
    let fill = effectiveParent(node);
    if (node.local === 'fillRect') {
      if (!fill || fill.local !== 'stretch' || !DRAWING_MAIN.has(fill.ns)) continue;
      fill = effectiveParent(fill);
    }
    if (!fill || fill.local !== 'blipFill' || !DRAWING_NAMESPACES.has(fill.ns)) continue;
    const children = byFill.get(fill);
    if (children) children.push(node);
    else byFill.set(fill, [node]);
  }
  return byFill;
}

function drawingRect(rect: XmlNode | undefined, tiled = false): OfficeImageCrop | undefined | null {
  if (!rect) return;
  return parseDrawingImageCrop(['l', 't', 'r', 'b'].map(side => plainAttr(rect, side)), tiled);
}

export function wordPictureCrop(image: XmlNode, byFill: ReadonlyMap<XmlNode, XmlNode[]>): WordPictureTransform | null {
  if (image.ns === VML_NAMESPACE && image.local === 'imagedata') {
    const crop = officeImageCrop(['left', 'top', 'right', 'bottom'].map(side => vmlCropUnits(plainAttr(image, `crop${side}`)?.trim() ?? '0')));
    return crop === null ? null : { crop };
  }
  const fill = effectiveParent(image);
  if (!fill || fill.local !== 'blipFill' || !DRAWING_NAMESPACES.has(fill.ns) || image.local !== 'blip' || !DRAWING_MAIN.has(image.ns)) return {};
  const children = byFill.get(fill);
  if (!children) return {};
  const rectangles = children.filter(node => node.local === 'srcRect');
  const fillRectangles = children.filter(node => node.local === 'fillRect');
  const tiled = children.some(node => node.local === 'tile');
  if (rectangles.length > 1 || fillRectangles.length > 1 || tiled && fillRectangles.length) return null;
  const crop = drawingRect(rectangles[0], tiled), fillRect = drawingRect(fillRectangles[0]);
  return crop === null || fillRect === null ? null : { crop, fillRect };
}
