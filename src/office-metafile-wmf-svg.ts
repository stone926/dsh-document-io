import { decodeGdiFaceName, GDI_CHARSET_DEFAULT } from './font-charset.js';
import type { FontCatalog } from './font-catalog.js';
import type { MetafileFontReport } from './office-gdi-fonts.js';
import { restoredWmfStateIndex } from './office-metafile-wmf-state.js';
import {
  collapseDxForRun,
  colorRefToCss,
  decodeMetafileSymbolRun,
  dibToPngDataUri,
  fillAttrs,
  formatNum,
  MAX_EMBEDDED_DIBS,
  normalizeCanonicalFont,
  renderSvgTextElement,
  strokeAttrs,
  SvgDocumentBuilder,
  SvgFontResolver,
  type SvgBrush,
  type SvgFont,
  type SvgPen,
} from './office-metafile-svg-shared.js';

type ClipRect = readonly [left: number, top: number, right: number, bottom: number];

interface WmfState {
  winOrgX: number;
  winOrgY: number;
  winExtX: number;
  winExtY: number;
  vpOrgX: number;
  vpOrgY: number;
  vpExtX: number;
  vpExtY: number;
  hasWindowExt: boolean;
  hasViewportExt: boolean;
  curX: number;
  curY: number;
  pen: SvgPen;
  brush: SvgBrush;
  font: SvgFont;
  textColor: string;
  bkColor: string;
  bkMode: number;
  textAlign: number;
  polyFillMode: number;
  clip?: { bounds: ClipRect; id: string };
}

type WmfObject =
  | { kind: 'pen'; value: SvgPen }
  | { kind: 'brush'; value: SvgBrush }
  | { kind: 'font'; value: SvgFont }
  | { kind: 'other' };

const DEFAULT_PEN: SvgPen = { style: 0, width: 1, color: 'rgb(0,0,0)' };
const DEFAULT_BRUSH: SvgBrush = { style: 0, color: 'rgb(255,255,255)' };
const NULL_BRUSH: SvgBrush = { style: 1, color: 'none' };
const DEFAULT_FONT: SvgFont = {
  height: 12, weight: 400, italic: false, underline: false, strikeOut: false,
  escapement: 0, charset: GDI_CHARSET_DEFAULT, pitchAndFamily: 0, faceName: 'Arial',
};

const WMF_UNSUPPORTED_IGNORE = new Set([0x0000, 0x0626, 0x0104, 0x0107, 0x0103, 0x00f7, 0x0231, 0x0234, 0x0035, 0x0108, 0x0139, 0x020a, 0x012c]);

async function dibPatternBrush(svg: SvgDocumentBuilder, record: Buffer, signal?: AbortSignal): Promise<SvgBrush> {
  const dib = record.subarray(10);
  if (svg.embeddedDibs >= MAX_EMBEDDED_DIBS || dib.length < 40 ||
    record.readUInt16LE(6) === 3 || record.readUInt16LE(8) !== 0 || dib.readUInt32LE(0) !== 40 ||
    dib.readUInt16LE(14) !== 1 || dib.readUInt32LE(16) !== 0) {
    svg.unsupportedRecords++;
    return NULL_BRUSH;
  }
  const width = dib.readInt32LE(4), height = Math.abs(dib.readInt32LE(8));
  if (width < 1 || width > 8 || height < 1 || height > 8) {
    svg.unsupportedRecords++;
    return NULL_BRUSH;
  }
  const uri = await dibToPngDataUri(dib.subarray(0, 48 + 4 * height), signal);
  if (!uri) {
    svg.unsupportedRecords++;
    return NULL_BRUSH;
  }
  const id = `p${++svg.embeddedDibs}`;
  const [x, y, vw, vh] = svg.viewBox;
  const devicePixel = Math.max(vw / svg.width, vh / svg.height);
  const tileWidth = formatNum(width * devicePixel), tileHeight = formatNum(height * devicePixel);
  svg.addDef(`<pattern id="${id}" x="${formatNum(x)}" y="${formatNum(y)}" width="${tileWidth}" height="${tileHeight}" patternUnits="userSpaceOnUse" viewBox="0 0 ${width} ${height}"><image width="${width}" height="${height}" href="${uri}"/></pattern>`);
  return { style: 5, color: `url(#${id})` };
}

export async function wmfToSvg(
  data: Buffer,
  width: number,
  height: number,
  options: { bounds?: readonly number[]; catalog?: FontCatalog; signal?: AbortSignal } = {},
): Promise<{ svg: string; fontReport: MetafileFontReport }> {
  const placeable = data.length >= 22 && data.readUInt32LE(0) === 0x9ac6cdd7;
  const start = placeable ? 22 : 0;
  let vx = 0, vy = 0, vw = width, vh = height;
  if (placeable) {
    const left = data.readInt16LE(6), top = data.readInt16LE(8), right = data.readInt16LE(10), bottom = data.readInt16LE(12);
    vx = left; vy = top; vw = Math.max(1, right - left); vh = Math.max(1, bottom - top);
  } else if (options.bounds && options.bounds.length === 4) {
    vx = options.bounds[0]!; vy = options.bounds[1]!;
    vw = Math.max(1, options.bounds[2]! - options.bounds[0]!);
    vh = Math.max(1, options.bounds[3]! - options.bounds[1]!);
  }

  const end = data.length >= start + 18 ? Math.min(data.length, start + data.readUInt32LE(start + 6) * 2) : data.length;
  const svg = new SvgDocumentBuilder(width, height, [vx, vy, vw, vh]);
  const fontResolver = new SvgFontResolver(options.catalog);

  let state: WmfState = {
    winOrgX: vx, winOrgY: vy, winExtX: vw, winExtY: vh,
    vpOrgX: vx, vpOrgY: vy, vpExtX: vw, vpExtY: vh,
    hasWindowExt: false, hasViewportExt: false,
    curX: 0, curY: 0,
    pen: { ...DEFAULT_PEN },
    brush: { ...DEFAULT_BRUSH },
    font: { ...DEFAULT_FONT },
    textColor: 'rgb(0,0,0)',
    bkColor: 'rgb(255,255,255)',
    bkMode: 1,
    textAlign: 0,
    polyFillMode: 1,
  };
  const stack: WmfState[] = [];
  const objects: (WmfObject | null)[] = [];

  const allocObject = (obj: WmfObject) => {
    const idx = objects.indexOf(null);
    if (idx >= 0) objects[idx] = obj;
    else objects.push(obj);
  };

  const mapX = (x: number) => {
    if (!state.hasWindowExt || !state.hasViewportExt || !state.winExtX) return x;
    return (x - state.winOrgX) * (state.vpExtX / state.winExtX) + state.vpOrgX;
  };
  const mapY = (y: number) => {
    if (!state.hasWindowExt || !state.hasViewportExt || !state.winExtY) return y;
    return (y - state.winOrgY) * (state.vpExtY / state.winExtY) + state.vpOrgY;
  };
  const scaleX = (dx: number) => (state.hasWindowExt && state.hasViewportExt && state.winExtX ? dx * (state.vpExtX / state.winExtX) : dx);
  const scaleY = (dy: number) => (state.hasWindowExt && state.hasViewportExt && state.winExtY ? dy * (state.vpExtY / state.winExtY) : dy);
  const clipAttr = (id = state.clip?.id) => (id ? ` clip-path="url(#${id})"` : '');
  const intersectClip = (rect: ClipRect) => {
    const old = state.clip?.bounds;
    const bounds: ClipRect = old ? [Math.max(old[0], rect[0]), Math.max(old[1], rect[1]),
      Math.min(old[2], rect[2]), Math.min(old[3], rect[3])] : rect;
    const [left, top, right, bottom] = bounds;
    const id = svg.nextClipId();
    svg.addDef(`<clipPath id="${id}"><rect x="${formatNum(left)}" y="${formatNum(top)}" width="${formatNum(Math.max(0, right - left))}" height="${formatNum(Math.max(0, bottom - top))}"/></clipPath>`);
    return { bounds, id };
  };

  let pos = start + 18;
  while (pos + 6 <= end) {
    const words = data.readUInt32LE(pos);
    const type = data.readUInt16LE(pos + 4);
    const byteLen = words * 2;
    if (words < 3 || pos + byteLen > end) break;
    const op = type & 0xff;

    if (type === 0x020b && byteLen >= 10) {
      state.winOrgY = data.readInt16LE(pos + 6);
      state.winOrgX = data.readInt16LE(pos + 8);
      if (!placeable && !options.bounds) {
        svg.viewBox[0] = state.winOrgX;
        svg.viewBox[1] = state.winOrgY;
      }
    } else if (type === 0x020c && byteLen >= 10) {
      state.winExtY = data.readInt16LE(pos + 6);
      state.winExtX = data.readInt16LE(pos + 8);
      state.hasWindowExt = true;
      if (!placeable && !options.bounds && state.winExtX > 0 && state.winExtY > 0) {
        svg.viewBox[2] = state.winExtX;
        svg.viewBox[3] = state.winExtY;
      }
    } else if (type === 0x020d && byteLen >= 10) {
      state.vpOrgY = data.readInt16LE(pos + 6);
      state.vpOrgX = data.readInt16LE(pos + 8);
    } else if (type === 0x020e && byteLen >= 10) {
      state.vpExtY = data.readInt16LE(pos + 6);
      state.vpExtX = data.readInt16LE(pos + 8);
      state.hasViewportExt = true;
    } else if (type === 0x0412 && byteLen >= 14) {
      const yDen = data.readInt16LE(pos + 6), yNum = data.readInt16LE(pos + 8);
      const xDen = data.readInt16LE(pos + 10), xNum = data.readInt16LE(pos + 12);
      if (xDen && yDen) {
        state.winExtX = (state.winExtX * xNum) / xDen;
        state.winExtY = (state.winExtY * yNum) / yDen;
      }
    } else if (type === 0x0201 && byteLen >= 10) {
      state.bkColor = colorRefToCss(data.readUInt32LE(pos + 6));
    } else if (type === 0x0102 && byteLen >= 8) {
      state.bkMode = data.readUInt16LE(pos + 6);
    } else if (type === 0x0209 && byteLen >= 10) {
      state.textColor = colorRefToCss(data.readUInt32LE(pos + 6));
    } else if (type === 0x012e && byteLen >= 8) {
      state.textAlign = data.readUInt16LE(pos + 6);
    } else if (type === 0x0106 && byteLen >= 8) {
      state.polyFillMode = data.readUInt16LE(pos + 6);
    } else if (type === 0x001e && words === 3) {
      stack.push({ ...state });
    } else if (type === 0x0127 && words === 4) {
      const index = restoredWmfStateIndex(data.readInt16LE(pos + 6), stack.length);
      if (index >= 0) {
        state = stack[index]!;
        stack.length = index;
      }
    } else if (type === 0x0416 && byteLen >= 14) {
      const b = mapY(data.readInt16LE(pos + 6)), r = mapX(data.readInt16LE(pos + 8));
      const t = mapY(data.readInt16LE(pos + 10)), l = mapX(data.readInt16LE(pos + 12));
      state.clip = intersectClip([Math.min(l, r), Math.min(t, b), Math.max(l, r), Math.max(t, b)]);
    } else if (type === 0x02fa && byteLen >= 16) {
      const style = data.readUInt16LE(pos + 6);
      const penW = Math.abs(data.readInt16LE(pos + 8));
      const color = colorRefToCss(data.readUInt32LE(pos + 12));
      allocObject({ kind: 'pen', value: { style, width: penW || 1, color } });
    } else if (type === 0x02fc && byteLen >= 14) {
      const style = data.readUInt16LE(pos + 6);
      const color = colorRefToCss(data.readUInt32LE(pos + 8));
      allocObject({ kind: 'brush', value: { style, color } });
    } else if (type === 0x02fb && byteLen >= 24) {
      const fh = data.readInt16LE(pos + 6);
      const escapement = data.readInt16LE(pos + 10);
      const weight = data.readInt16LE(pos + 14);
      const italic = data[pos + 16]! !== 0;
      const underline = data[pos + 17]! !== 0;
      const strikeOut = data[pos + 18]! !== 0;
      const charset = data[pos + 19]!;
      const pitchAndFamily = data[pos + 23]!;
      const faceSlice = data.subarray(pos + 24, Math.min(pos + byteLen, pos + 56));
      const faceName = decodeGdiFaceName(faceSlice, charset);
      allocObject({
        kind: 'font',
        value: {
          height: fh, weight, italic, underline, strikeOut, escapement, charset, pitchAndFamily,
          faceName, canonicalSymbol: normalizeCanonicalFont(faceName),
        },
      });
    } else if (type === 0x0142) {
      allocObject({ kind: 'brush', value: await dibPatternBrush(svg, data.subarray(pos, pos + byteLen), options.signal) });
    } else if (type === 0x0940 || type === 0x01f9 || type === 0x06ff) {
      allocObject({ kind: 'other' });
    } else if (type === 0x012d && byteLen >= 8) {
      const idx = data.readUInt16LE(pos + 6);
      const obj = idx < objects.length ? objects[idx] : undefined;
      if (obj?.kind === 'pen') state.pen = { ...obj.value };
      else if (obj?.kind === 'brush') state.brush = { ...obj.value };
      else if (obj?.kind === 'font') state.font = { ...obj.value };
    } else if (type === 0x01f0 && byteLen >= 8) {
      const idx = data.readUInt16LE(pos + 6);
      if (idx < objects.length) objects[idx] = null;
    } else if (type === 0x0213 && byteLen >= 10) {
      const ny = data.readInt16LE(pos + 6), nx = data.readInt16LE(pos + 8);
      if ((state.pen.style & 0x0f) !== 5) {
        svg.addElement(`<line x1="${formatNum(mapX(state.curX))}" y1="${formatNum(mapY(state.curY))}" x2="${formatNum(mapX(nx))}" y2="${formatNum(mapY(ny))}" ${strokeAttrs(state.pen)}${clipAttr()}/>`);
      }
      state.curX = nx; state.curY = ny;
    } else if (type === 0x0214 && byteLen >= 10) {
      state.curY = data.readInt16LE(pos + 6);
      state.curX = data.readInt16LE(pos + 8);
    } else if ((type === 0x0325 || type === 0x0324) && byteLen >= 8) {
      const count = data.readUInt16LE(pos + 6);
      if (count >= 2 && pos + 8 + count * 4 <= pos + byteLen) {
        const pts: string[] = [];
        for (let i = 0; i < count; i++) {
          const px = mapX(data.readInt16LE(pos + 8 + i * 4));
          const py = mapY(data.readInt16LE(pos + 10 + i * 4));
          pts.push(`${formatNum(px)},${formatNum(py)}`);
        }
        if (type === 0x0325) {
          svg.addElement(`<polyline points="${pts.join(' ')}" fill="none" ${strokeAttrs(state.pen)}${clipAttr()}/>`);
        } else {
          svg.addElement(`<polygon points="${pts.join(' ')}" ${fillAttrs(state.brush, state.polyFillMode)} ${strokeAttrs(state.pen)}${clipAttr()}/>`);
        }
      }
    } else if (type === 0x0538 && byteLen >= 8) {
      const numPolys = data.readUInt16LE(pos + 6);
      const countsEnd = pos + 8 + numPolys * 2;
      if (numPolys > 0 && countsEnd <= pos + byteLen) {
        const counts: number[] = [];
        let total = 0;
        for (let i = 0; i < numPolys; i++) {
          const c = data.readUInt16LE(pos + 8 + i * 2);
          counts.push(c);
          total += c;
        }
        if (countsEnd + total * 4 <= pos + byteLen) {
          const segs: string[] = [];
          let pOff = countsEnd;
          for (const c of counts) {
            for (let i = 0; i < c; i++) {
              const px = mapX(data.readInt16LE(pOff));
              const py = mapY(data.readInt16LE(pOff + 2));
              pOff += 4;
              segs.push(`${i === 0 ? 'M' : 'L'}${formatNum(px)} ${formatNum(py)}`);
            }
            if (c > 0) segs.push('Z');
          }
          if (segs.length) {
            svg.addElement(`<path d="${segs.join(' ')}" ${fillAttrs(state.brush, state.polyFillMode)} ${strokeAttrs(state.pen)}${clipAttr()}/>`);
          }
        }
      }
    } else if (type === 0x041b && byteLen >= 14) {
      const b = mapY(data.readInt16LE(pos + 6)), r = mapX(data.readInt16LE(pos + 8));
      const t = mapY(data.readInt16LE(pos + 10)), l = mapX(data.readInt16LE(pos + 12));
      svg.addElement(`<rect x="${formatNum(Math.min(l, r))}" y="${formatNum(Math.min(t, b))}" width="${formatNum(Math.abs(r - l))}" height="${formatNum(Math.abs(b - t))}" ${fillAttrs(state.brush, state.polyFillMode)} ${strokeAttrs(state.pen)}${clipAttr()}/>`);
    } else if (type === 0x041f && byteLen >= 18) {
      const eh = Math.abs(scaleY(data.readInt16LE(pos + 6))) / 2;
      const ew = Math.abs(scaleX(data.readInt16LE(pos + 8))) / 2;
      const b = mapY(data.readInt16LE(pos + 10)), r = mapX(data.readInt16LE(pos + 12));
      const t = mapY(data.readInt16LE(pos + 14)), l = mapX(data.readInt16LE(pos + 16));
      svg.addElement(`<rect x="${formatNum(Math.min(l, r))}" y="${formatNum(Math.min(t, b))}" width="${formatNum(Math.abs(r - l))}" height="${formatNum(Math.abs(b - t))}" rx="${formatNum(ew)}" ry="${formatNum(eh)}" ${fillAttrs(state.brush, state.polyFillMode)} ${strokeAttrs(state.pen)}${clipAttr()}/>`);
    } else if (type === 0x0418 && byteLen >= 14) {
      const b = mapY(data.readInt16LE(pos + 6)), r = mapX(data.readInt16LE(pos + 8));
      const t = mapY(data.readInt16LE(pos + 10)), l = mapX(data.readInt16LE(pos + 12));
      svg.addElement(`<ellipse cx="${formatNum((l + r) / 2)}" cy="${formatNum((t + b) / 2)}" rx="${formatNum(Math.abs(r - l) / 2)}" ry="${formatNum(Math.abs(b - t) / 2)}" ${fillAttrs(state.brush, state.polyFillMode)} ${strokeAttrs(state.pen)}${clipAttr()}/>`);
    } else if (type === 0x061d && byteLen >= 18) {
      const rop = data.readUInt32LE(pos + 6);
      const h = scaleY(data.readInt16LE(pos + 10)), w = scaleX(data.readInt16LE(pos + 12));
      const y = mapY(data.readInt16LE(pos + 14)), x = mapX(data.readInt16LE(pos + 16));
      const fill = rop === 0x00ff0062 ? 'rgb(255,255,255)' : rop === 0x00000042 ? 'rgb(0,0,0)' :
        rop === 0x00f00021 ? state.brush.color : undefined;
      if (fill === undefined) svg.unsupportedRecords++;
      else if (rop !== 0x00f00021 || state.brush.style !== 1) {
        svg.addElement(`<rect x="${formatNum(Math.min(x, x + w))}" y="${formatNum(Math.min(y, y + h))}" width="${formatNum(Math.abs(w))}" height="${formatNum(Math.abs(h))}" fill="${fill}" stroke="none"${clipAttr()}/>`);
      }
    } else if ((type === 0x0f43 || type === 0x0b41) && svg.embeddedDibs < MAX_EMBEDDED_DIBS) {
      const isStretchDib = type === 0x0f43;
      const minBytes = isStretchDib ? 28 : 26;
      if (byteLen > minBytes) {
        const dstH = scaleY(data.readInt16LE(pos + (isStretchDib ? 20 : 18)));
        const dstW = scaleX(data.readInt16LE(pos + (isStretchDib ? 22 : 20)));
        const dstY = mapY(data.readInt16LE(pos + (isStretchDib ? 24 : 22)));
        const dstX = mapX(data.readInt16LE(pos + (isStretchDib ? 26 : 24)));
        const dib = data.subarray(pos + minBytes, pos + byteLen);
        const uri = await dibToPngDataUri(dib, options.signal);
        if (uri) {
          svg.embeddedDibs++;
          svg.addElement(`<image x="${formatNum(Math.min(dstX, dstX + dstW))}" y="${formatNum(Math.min(dstY, dstY + dstH))}" width="${formatNum(Math.abs(dstW))}" height="${formatNum(Math.abs(dstH))}" preserveAspectRatio="none" href="${uri}"${clipAttr()}/>`);
        }
      }
    } else if (op === 0x32 && byteLen >= 14) {
      const ty = data.readInt16LE(pos + 6);
      const tx = data.readInt16LE(pos + 8);
      const count = data.readUInt16LE(pos + 10);
      const opts = data.readUInt16LE(pos + 12);
      const hasRect = Boolean(opts & 0x06);
      let opaqueRect: [number, number, number, number] | undefined;
      if (hasRect && byteLen >= 22 && (opts & 0x02)) {
        const rl = mapX(data.readInt16LE(pos + 14)), rt = mapY(data.readInt16LE(pos + 16));
        const rr = mapX(data.readInt16LE(pos + 18)), rb = mapY(data.readInt16LE(pos + 20));
        opaqueRect = [Math.min(rl, rr), Math.min(rt, rb), Math.abs(rr - rl), Math.abs(rb - rt)];
      }
      const strOff = pos + 14 + (hasRect ? 8 : 0);
      if (count > 0 && strOff + count <= pos + byteLen) {
        const glyphIndex = Boolean(opts & 0x10);
        const raw = data.subarray(strOff, strOff + count);
        const decoded = glyphIndex
          ? { text: '\u25a1'.repeat(Math.min(count, 64)), mappedCount: 0, unmappedCount: count, mapVersion: undefined }
          : decodeMetafileSymbolRun(state.font, raw);
        const dxOff = strOff + count + (count & 1);
        const pdy = Boolean(opts & 0x2000);
        const dxStep = pdy ? 4 : 2;
        let dx: number[] | undefined;
        let rawAdvance = 0;
        if (!glyphIndex && dxOff + count * dxStep <= pos + byteLen) {
          const rawDx: number[] = [];
          for (let i = 0; i < count; i++) {
            const step = data.readInt16LE(dxOff + i * dxStep);
            rawAdvance += step;
            rawDx.push(scaleX(step));
          }
          dx = collapseDxForRun(raw, rawDx, decoded.text, state.font);
        }
        const cssFamily = await fontResolver.resolve(state.font, decoded.text, {
          glyphIndex, unmappedSymbols: decoded.unmappedCount, mapVersion: decoded.mapVersion,
        });
        const useX = (state.textAlign & 1) ? state.curX : tx;
        const useY = (state.textAlign & 1) ? state.curY : ty;
        const fontScaled: SvgFont = { ...state.font, height: Math.abs(scaleY(state.font.height || 12)) };
        svg.addElement(renderSvgTextElement({
          x: mapX(useX), y: mapY(useY), text: decoded.text, font: fontScaled, cssFamily,
          color: state.textColor, textAlign: state.textAlign, bkMode: state.bkMode, bkColor: state.bkColor,
          opaqueRect, dx, clipAttr: clipAttr(),
        }));
        if (state.textAlign & 1) state.curX += rawAdvance;
      }
    } else if (op === 0x21 && byteLen >= 8) {
      const count = data.readUInt16LE(pos + 6);
      const padded = count + (count & 1);
      if (count > 0 && pos + 8 + padded + 4 <= pos + byteLen) {
        const raw = data.subarray(pos + 8, pos + 8 + count);
        const ty = data.readInt16LE(pos + 8 + padded);
        const tx = data.readInt16LE(pos + 10 + padded);
        const decoded = decodeMetafileSymbolRun(state.font, raw);
        const cssFamily = await fontResolver.resolve(state.font, decoded.text, {
          unmappedSymbols: decoded.unmappedCount, mapVersion: decoded.mapVersion,
        });
        const useX = (state.textAlign & 1) ? state.curX : tx;
        const useY = (state.textAlign & 1) ? state.curY : ty;
        const fontScaled: SvgFont = { ...state.font, height: Math.abs(scaleY(state.font.height || 12)) };
        svg.addElement(renderSvgTextElement({
          x: mapX(useX), y: mapY(useY), text: decoded.text, font: fontScaled, cssFamily,
          color: state.textColor, textAlign: state.textAlign, bkMode: state.bkMode, bkColor: state.bkColor,
          clipAttr: clipAttr(),
        }));
      }
    } else if (!WMF_UNSUPPORTED_IGNORE.has(type)) {
      svg.unsupportedRecords++;
    }

    if (op === 0) break;
    pos += byteLen;
  }

  return { svg: svg.build(), fontReport: fontResolver.buildReport(svg.unsupportedRecords) };
}
