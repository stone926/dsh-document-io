import { VML_NAMESPACE } from './word-graph-builder.js';
import type { OfficeBox } from '../office/office-reading-order.js';
import { get } from '../pptx/pptx-xml.js';
import { plainAttr, qualifiedAttr, type XmlNode } from './word-xml.js';

export const VML_WORD_NAMESPACE = 'urn:schemas-microsoft-com:office:word';
export function vmlColor(value?: string) {
  const raw = value?.split(' ')[0];
  if (raw === 'black' || raw === 'windowText') return 0;
  if (raw === 'white') return 0xffffff;
  return raw && /^#[\da-f]{6}$/iu.test(raw) ? parseInt(raw.slice(1), 16) : undefined;
}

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

export function points(value?: string) {
  if (value === '0') return 0;
  const n = Number(/^([+-]?(?:\d+(?:\.\d*)?|\.\d+))pt$/iu.exec(value ?? '')?.[1]);
  if (Number.isFinite(n) && Math.abs(n) <= 1_000_000) return n;
}

export function coordinate(value: string | undefined) {
  if (value === undefined || !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/u.test(value)) return;
  const n = Number(value);
  if (Number.isFinite(n) && Math.abs(n) <= 2 ** 31) return n;
}

export function pair(value: string | undefined, absolute = false): [number, number] | undefined {
  if (value === undefined) return;
  const fields = value.split(',');
  if (fields.length > 2) return;
  const item = (s: string) => absolute ? points(s.trim()) : coordinate(s.trim() || '0');
  const x = item(fields[0]!), y = item(fields[1] ?? '');
  if (x !== undefined && y !== undefined) return [x, y];
}

export const vmlOff = (value?: string) => /^(?:f|false|0|off)$/iu.test(value ?? '');
export function vmlReflections(style: ReadonlyMap<string, string>) {
  const flip = style.get('flip') ?? '';
  const raw = style.get('rotation') ?? '0';
  const angle = raw.endsWith('f') ? Number(raw.slice(0, -1)) / 65536 : Number(raw);
  if (!/^(?:x|y|x y|y x)?$/u.test(flip) || !Number.isFinite(angle) || angle % 180 !== 0) return;
  const turn = angle % 360 !== 0;
  return { x: flip.includes('x') !== turn, y: flip.includes('y') !== turn };
}
const lineEnds = ['none', 'block', 'classic', 'diamond', 'oval', 'open'];
export function vmlLine(node: XmlNode, absolute: boolean) {
  const styles = vmlStyle(node);
  const connector = node.local === 'shape' && vmlShapeType(node) === '32';
  const number = absolute ? points : coordinate;
  const start = connector ? [0, 0] as const : pair(plainAttr(node, 'from'), absolute);
  const dx = number(styles.get('width')), dy = number(styles.get('height'));
  const end = !connector ? pair(plainAttr(node, 'to'), absolute)
    : dx !== undefined && dy !== undefined && dx >= 0 && dy >= 0 ? [dx, dy] as const : undefined;
  const flip = vmlReflections(styles);
  if (!start || !end || !flip) return;
  const [stroke, extra] = node.children.filter(c => c.ns === VML_NAMESPACE && c.local === 'stroke');
  if (extra || vmlOff(plainAttr(node, 'stroked')) || vmlOff(get(stroke, 'on')) || get(stroke, 'opacity') !== undefined
      || get(stroke, 'linestyle') && get(stroke, 'linestyle') !== 'single') return;
  const first = lineEnds.indexOf(get(stroke, 'startarrow')?.toLowerCase() ?? 'none');
  const last = lineEnds.indexOf(get(stroke, 'endarrow')?.toLowerCase() ?? 'none');
  const width = points(get(stroke, 'weight') ?? plainAttr(node, 'strokeweight') ?? '.75pt');
  if (first < 0 || last < 0 || !width || width < 0) return;
  const [x, y] = start, [u, v] = end;
  const bounds: OfficeBox = [flip.x ? u : x, flip.y ? v : y, flip.x ? x : u, flip.y ? y : v];
  const dashed = (get(stroke, 'dashstyle') ?? 'solid') !== 'solid';
  return { bounds, width: width * 20, start: first, end: last, dashed, color: get(stroke, 'color') ?? plainAttr(node, 'strokecolor') };
}
