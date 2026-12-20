import { DocumentError } from '../errors.js';
import { wmfPairedArrows } from '../office/paired-arrows.js';
import type { WordPackage } from './word-package.js';
import { points, vmlStyle, VML_WORD_NAMESPACE } from './word-vml.js';
import { attr, type XmlNode } from './word-xml.js';

export interface SignFrame {
  x: number;
  y: number;
  width: number;
  height: number;
  paragraph: string;
  outsideCell?: true;
}

function pointLength(value?: string) {
  const inches = /^([+-]?(?:\d+(?:\.\d*)?|\.\d+))in$/iu.exec(value ?? '');
  return inches ? Number(inches[1]) * 72 : points(value);
}

export function signFrame(shape: XmlNode, paragraph: string): SignFrame | undefined {
  const s = vmlStyle(shape);
  const positioning = ['mso-position-horizontal', 'mso-position-vertical'];
  const offsetsOnly = positioning.every(k => !s.has(k) && !s.has(k + '-relative')) && s.get('left') === '0';
  if (s.get('position') !== 'absolute' || s.has('mso-left-percent') || s.has('mso-top-percent')
    || s.has('left') && pointLength(s.get('left')) !== 0 || s.has('top') && pointLength(s.get('top')) !== 0
    || s.has('mso-wrap-style') && s.get('mso-wrap-style') !== 'none'
    || !offsetsOnly && positioning.some(k => s.get(k) !== 'absolute' || s.get(k + '-relative') !== 'text')
    || shape.children.some(n => n.ns === VML_WORD_NAMESPACE && n.local === 'wrap')) return;
  const x = pointLength(s.get('margin-left')), y = pointLength(s.get('margin-top'));
  const width = pointLength(s.get('width')), height = pointLength(s.get('height'));
  if (x === undefined || y === undefined || width === undefined || height === undefined
    || ![x, y, width, height].every(Number.isFinite) || width <= 0 || height <= 0) return;
  const outside = !offsetsOnly && /^(?:f|false|0)$/iu.test(attr(shape, 'allowincell') ?? '');
  return { paragraph, x, y, width, height, ...(outside && { outsideCell: true }) };
}

export function savedSigns(pkg: WordPackage) {
  const byPart = new Map<string, ReturnType<typeof wmfPairedArrows>>();
  return (part: string, frame: SignFrame) => {
    const bytes = pkg.partMap.get(part)?.bytes;
    if (!bytes || bytes > 65536) return;
    if (!byPart.has(part)) {
      try { byPart.set(part, wmfPairedArrows(pkg.bytesSync(part))); }
      catch (error) {
        if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
        byPart.set(part, undefined);
      }
    }
    const sign = byPart.get(part);
    if (sign && Math.abs(frame.width / frame.height * sign.height / sign.width - 1) < .05) {
      return { ...frame, part, symbol: sign.symbol, strokeOffsets: sign.offsets };
    }
  };
}
