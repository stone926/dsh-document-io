import { eachNode, plainAttr, type XmlNode } from '../word/word-xml.js';
import { A, P14, child } from '../pptx/pptx-xml.js';

export const INKML = 'http://www.w3.org/2003/InkML';

export function inkLabel(traces: number) {
  return `${traces} ink ${traces === 1 ? 'stroke' : 'strokes'}`;
}
export const INK_SUFFIX = String.raw` · \d+ ink strokes?`;

function properties(node: XmlNode | undefined, keys: string[]) {
  if (!node) return;
  return Object.fromEntries(keys.flatMap(key => {
    const value = plainAttr(node, key);
    return value === undefined ? [] : [[key, value]];
  }));
}

export function inkTransform(node: XmlNode) {
  const transform = node.children.find(n => n.local === 'xfrm' && (n.ns === node.ns || n.ns === A || n.ns === P14));
  if (!transform) return;
  return {
    ...properties(transform, ['rot', 'flipH', 'flipV']), units: 'EMU',
    offset: properties(child(transform, A, 'off'), ['x', 'y']),
    extent: properties(child(transform, A, 'ext'), ['cx', 'cy']),
  };
}

// Preserve source coordinate declarations. Differential traces and pressure
// channels cannot be interpreted as absolute x/y pairs without their context.
export function inkEvidence(root: XmlNode) {
  if (root.ns !== INKML || root.local !== 'ink') return;
  let traces = 0;
  const channels: Record<string, string>[] = [];
  const canvases: Record<string, string>[] = [];
  eachNode(root, node => {
    if (node.ns !== INKML) return;
    if (node.local === 'trace') traces++;
    if (node.local === 'channel') channels.push(properties(node, ['name', 'type', 'units', 'min', 'max', 'orientation'])!);
    if (node.local === 'canvas' || node.local === 'canvasTransform' || node.local === 'mapping') {
      canvases.push({ kind: node.local, ...properties(node, ['canvasRef', 'traceFormatRef', 'type', 'id']) });
    }
  });
  return { traces, ...(channels.length && { channels }), ...(canvases.length && { canvases }) };
}
