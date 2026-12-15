import { OFFICE_CROP_UNITS, officeImageCrop, parseDrawingImageCrop, type OfficeImageCrop } from '../office/office-image-crop.js';
import { DRAWING_NAMESPACES, MARKUP_COMPATIBILITY, VML_NAMESPACE } from './word-graph-builder.js';
import type { WordPictureTransform } from './word-types.js';
import { plainAttr, type XmlNode } from './word-xml.js';

const DRAWING_MAIN = new Set(['http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main']);
const CROP_CONTROLS = new Set(['srcRect', 'fillRect', 'tile']);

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
