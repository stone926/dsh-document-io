import { VML_NAMESPACE } from './word-graph-builder.js';
import { plainAttr, qualifiedAttr, type XmlNode } from './word-xml.js';

const OFFICE = new Set(['urn:schemas-microsoft-com:office:office']);
export const VML_SHAPES = new Set(['shape', 'line', 'arc', 'curve', 'polyline', 'oval', 'rect', 'roundrect']);

export function vmlStyle(shape: XmlNode): Map<string, string> {
  const style = plainAttr(shape, 'style') ?? '';
  return new Map(Array.from(style.matchAll(/(?:^|;)\s*([\w-]+)\s*:\s*([^;]*)/g),
    ([, key, value]) => [key!.toLowerCase(), value!.trim().toLowerCase()]));
}

export function vmlShapeType(node: XmlNode) {
  return qualifiedAttr(node, 'spt', OFFICE) ?? /^#_x0000_t(\d+)$/u.exec(plainAttr(node, 'type') ?? '')?.[1];
}

// Some writers add <v:imagedata o:title=""/> to every vector primitive.
// A picture frame, image fill or an attempted source (even an empty r:id)
// must still pass through image resolution and diagnostics.
export function emptyVectorImage(node: XmlNode) {
  const owner = node.parent;
  if (node.ns !== VML_NAMESPACE || node.local !== 'imagedata' || node.children.length || node.text.trim()
    || !owner || owner.ns !== VML_NAMESPACE || !VML_SHAPES.has(owner.local)
    || node.attrs.length && (node.attrs.length !== 2 || qualifiedAttr(node, 'title', OFFICE) !== '')) return false;
  const type = vmlShapeType(owner);
  if (owner.local === 'shape' && !type || type === '75' || type === '201' || plainAttr(owner, 'type') === '#_x0000_t75') return false;
  return !owner.children.some(n => n.ns === VML_NAMESPACE && n.local === 'fill'
    && /^(?:frame|tile|pattern)$/iu.test(plainAttr(n, 'type') ?? ''));
}
