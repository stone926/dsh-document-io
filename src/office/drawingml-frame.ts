import { A, child, get, xmlInteger } from '../pptx/pptx-xml.js';
import type { XmlNode } from '../word/word-xml.js';

type Dimensions = readonly [number, number, number, number];
export type Frame = readonly [...Dimensions, rotation: number, flipH: boolean, flipV: boolean];
const TURN = 360 * 60_000;

export function dimensions(offset: XmlNode | undefined, extent: XmlNode | undefined): Dimensions | null {
  const x = xmlInteger(get(offset, 'x')), y = xmlInteger(get(offset, 'y'));
  const width = xmlInteger(get(extent, 'cx')), height = xmlInteger(get(extent, 'cy'));
  return x !== undefined && y !== undefined && width !== undefined && height !== undefined && width >= 0 && height >= 0
    ? [x, y, width, height] : null;
}

export function frame(node: XmlNode): Frame | null {
  const values = dimensions(child(node, A, 'off'), child(node, A, 'ext'));
  const rotation = xmlInteger(get(node, 'rot') ?? '0');
  const flipH = get(node, 'flipH'), flipV = get(node, 'flipV');
  return values && rotation !== undefined ? [...values, ((rotation % TURN + TURN) % TURN) / 60_000,
    flipH === '1' || flipH === 'true', flipV === '1' || flipV === 'true'] : null;
}
