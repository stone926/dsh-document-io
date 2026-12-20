import type { DrawingCommand } from '../doc/doc-drawing-path.js';
import { mapOfficeArtBounds, type OfficeArtTransform } from '../office/binary-art.js';
import { coordinate } from './word-vml.js';

// A single contour with numeric coordinates. Relative Bézier controls
// and the end point are all measured from the start of that segment.
export function vmlPath(text: string, frame: OfficeArtTransform, transpose = false): DrawingCommand[] | undefined {
  if (!text || text.length > 65_536) return;
  if (text.includes('n')) {
    // Only unfilled shapes enter this reader. Some arc fallbacks include
    // a no-stroke sector and a separate no-fill contour for the arc.
    const parts = text.trim().split('e');
    if (parts.pop() !== '' || parts.length > 2 || parts.some(p => !/^m[\d,.\s+-]+n[fs][clrv][\d,.\s+clrvx-]+$/u.test(p))) return;
    const visible = parts.filter(p => p.includes('nf'));
    if (visible.length !== 1) return;
    text = visible[0]!.replace('nf', '') + 'e';
  }
  if (!/^m[\d,.\s+mlcrvx-]+e\s*$/u.test(text)) return;
  if (transpose) {
    const [l, t, r, b] = frame.group;
    frame = { ...frame, group: [t, l, b, r] };
  }
  const result: DrawingCommand[] = [];
  let x = 0, y = 0;
  for (const [_, command, rest] of text.matchAll(/([mlcrvxe])([^mlcrvxe]*)/gu)) {
    if (command === 'e' || command === 'x') {
      if (rest!.trim() || result.length < 2) return;
      if (command === 'e') return result;
      if (result.at(-1)?.[0] === 'Z') return;
      result.push(['Z']);
      continue;
    }
    if ((command === 'm') !== !result.length || result.at(-1)?.[0] === 'Z') return;
    const fields = rest!.trim().split(',').flatMap(field => field.trim().split(/\s+/u));
    const curve = command === 'c' || command === 'v';
    const relative = command === 'r' || command === 'v';
    const arity = curve ? 6 : 2;
    if (fields.length % arity || command === 'm' && fields.length !== 2 || result.length + fields.length / arity > 4096) return;
    for (let i = 0; i < fields.length; i += arity) {
      const coords: number[] = [];
      for (let k = 0; k < arity; k += 2) {
        const a = coordinate(fields[i + k] || '0'), b = coordinate(fields[i + k + 1] || '0');
        if (a === undefined || b === undefined) return;
        const u = a + (relative ? x : 0), v = b + (relative ? y : 0);
        const pt = mapOfficeArtBounds(transpose ? [v, u, v, u] : [u, v, u, v], frame);
        if (!pt || Math.abs(pt[0]) > 1e8 || Math.abs(pt[1]) > 1e8) return;
        coords.push(pt[0], pt[1]);
        if (k + 2 === arity) { x = u; y = v; }
      }
      if (curve) result.push(['C', coords[0]!, coords[1]!, coords[2]!, coords[3]!, coords[4]!, coords[5]!]);
      else result.push([command === 'm' ? 'M' : 'L', coords[0]!, coords[1]!]);
    }
  }
}
