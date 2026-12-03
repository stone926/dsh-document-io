import type { FontCatalog } from './font-catalog.js';
import { GDI_CHARSET_DEFAULT } from './font-charset.js';
import type { MetafileFontReport } from './office-gdi-fonts.js';
import {
  argbToCss,
  collapseDxForRun,
  colorRefToCss,
  decodeMetafileSymbolRun,
  dibToPngDataUri,
  fillAttrs,
  formatNum,
  IDENTITY_TRANSFORM,
  isIdentityTransform,
  MAX_EMBEDDED_DIBS,
  multiplyTransform,
  normalizeCanonicalFont,
  renderSvgTextElement,
  strokeAttrs,
  SvgDocumentBuilder,
  SvgFontResolver,
  type SvgBrush,
  type SvgFont,
  type SvgPen,
  type SvgTransform,
} from './office-metafile-svg-shared.js';

interface EmfState {
  winOrgX: number;
  winOrgY: number;
  winExtX: number;
  winExtY: number;
  vpOrgX: number;
  vpOrgY: number;
  vpExtX: number;
  vpExtY: number;
  useWindowMap: boolean;
  transform: SvgTransform;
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
  clipId?: string;
}

type EmfObject =
  | { kind: 'pen'; value: SvgPen }
  | { kind: 'brush'; value: SvgBrush }
  | { kind: 'font'; value: SvgFont };

const STOCK_BRUSHES: Record<number, SvgBrush> = {
  0x80000000: { style: 0, color: 'rgb(255,255,255)' },
  0x80000001: { style: 0, color: 'rgb(192,192,192)' },
  0x80000002: { style: 0, color: 'rgb(128,128,128)' },
  0x80000003: { style: 0, color: 'rgb(64,64,64)' },
  0x80000004: { style: 0, color: 'rgb(0,0,0)' },
  0x80000005: { style: 1, color: 'rgb(0,0,0)' },
};

const STOCK_PENS: Record<number, SvgPen> = {
  0x80000006: { style: 0, width: 1, color: 'rgb(255,255,255)' },
  0x80000007: { style: 0, width: 1, color: 'rgb(0,0,0)' },
  0x80000008: { style: 5, width: 0, color: 'rgb(0,0,0)' },
};

const DEFAULT_FONT: SvgFont = {
  height: 12, weight: 400, italic: false, underline: false, strikeOut: false,
  escapement: 0, charset: GDI_CHARSET_DEFAULT, pitchAndFamily: 0, faceName: 'Arial',
};

const EMF_IGNORED = new Set([1, 13, 14, 15, 16, 17, 20, 21, 26, 28, 31, 48, 49, 50, 51, 52, 53, 58, 67, 68, 69, 70, 75, 98, 102, 115]);

function transformAttr(t: SvgTransform): string {
  if (isIdentityTransform(t)) return '';
  return ` transform="matrix(${formatNum(t.a)} ${formatNum(t.b)} ${formatNum(t.c)} ${formatNum(t.d)} ${formatNum(t.e)} ${formatNum(t.f)})"`;
}

function readPoints(data: Buffer, offset: number, count: number, is16: boolean): [number, number][] {
  const out: [number, number][] = [];
  const stride = is16 ? 4 : 8;
  for (let i = 0; i < count; i++) {
    const p = offset + i * stride;
    if (p + stride > data.length) break;
    out.push(is16 ? [data.readInt16LE(p), data.readInt16LE(p + 2)] : [data.readInt32LE(p), data.readInt32LE(p + 4)]);
  }
  return out;
}

async function replayEmfPlus(
  data: Buffer,
  headerSize: number,
  end: number,
  svg: SvgDocumentBuilder,
  fontResolver: SvgFontResolver,
): Promise<boolean> {
  const brushes = new Map<number, { color: string; opacity: number }>();
  const pens = new Map<number, { color: string; opacity: number; width: number }>();
  const fonts = new Map<number, SvgFont>();
  let transform = { ...IDENTITY_TRANSFORM };
  const stack: SvgTransform[] = [];
  let drewAnything = false;

  let pos = headerSize;
  while (pos + 8 <= end) {
    const type = data.readUInt32LE(pos);
    const size = data.readUInt32LE(pos + 4);
    if (size < 8 || pos + size > end) break;
    if (type === 70 && size >= 16 && data.readUInt32LE(pos + 12) === 0x2b464d45) {
      const cBytes = data.readUInt32LE(pos + 8);
      const cEnd = Math.min(pos + size, pos + 12 + cBytes);
      let p = pos + 16;
      while (p + 12 <= cEnd) {
        const rType = data.readUInt16LE(p);
        const rFlags = data.readUInt16LE(p + 2);
        const rLen = data.readUInt32LE(p + 4);
        if (rLen < 12 || p + rLen > cEnd) break;
        const dOff = p + 12;
        if (rType === 0x4008) {
          const id = rFlags & 0xff;
          const objType = (rFlags >> 8) & 0x7f;
          if (objType === 1 && dOff + 12 <= p + rLen && data.readUInt32LE(dOff + 4) === 0) {
            brushes.set(id, argbToCss(data.readUInt32LE(dOff + 8)));
          } else if (objType === 2 && dOff + 24 <= p + rLen) {
            const penWidth = Math.max(0.5, data.readFloatLE(dOff + 16));
            const argb = data.readUInt32LE(p + rLen - 4);
            pens.set(id, { ...argbToCss(argb), width: penWidth });
          } else if (objType === 6 && dOff + 24 <= p + rLen) {
            const emSize = data.readFloatLE(dOff + 4);
            const styleFlags = data.readInt32LE(dOff + 12);
            const nameLen = data.readUInt32LE(dOff + 20);
            if (nameLen > 0 && nameLen <= 128 && dOff + 24 + nameLen * 2 <= p + rLen) {
              const faceName = data.subarray(dOff + 24, dOff + 24 + nameLen * 2).toString('utf16le').replace(/\0.*$/, '').trim();
              fonts.set(id, {
                height: emSize || 12,
                weight: (styleFlags & 1) ? 700 : 400,
                italic: Boolean(styleFlags & 2),
                underline: Boolean(styleFlags & 4),
                strikeOut: Boolean(styleFlags & 8),
                escapement: 0,
                charset: GDI_CHARSET_DEFAULT,
                pitchAndFamily: 0,
                faceName,
                canonicalSymbol: normalizeCanonicalFont(faceName),
              });
            }
          }
        } else if (rType === 0x4025) {
          stack.push({ ...transform });
        } else if (rType === 0x4026) {
          const prev = stack.pop();
          if (prev) transform = prev;
        } else if (rType === 0x402a && dOff + 24 <= p + rLen) {
          transform = {
            a: data.readFloatLE(dOff), b: data.readFloatLE(dOff + 4),
            c: data.readFloatLE(dOff + 8), d: data.readFloatLE(dOff + 12),
            e: data.readFloatLE(dOff + 16), f: data.readFloatLE(dOff + 20),
          };
        } else if (rType === 0x402b) {
          transform = { ...IDENTITY_TRANSFORM };
        } else if (rType === 0x402c && dOff + 24 <= p + rLen) {
          const m: SvgTransform = {
            a: data.readFloatLE(dOff), b: data.readFloatLE(dOff + 4),
            c: data.readFloatLE(dOff + 8), d: data.readFloatLE(dOff + 12),
            e: data.readFloatLE(dOff + 16), f: data.readFloatLE(dOff + 20),
          };
          transform = (rFlags & 0x2000) ? multiplyTransform(transform, m) : multiplyTransform(m, transform);
        } else if (rType === 0x401c && dOff + 28 <= p + rLen) {
          const fontId = rFlags & 0xff;
          const isDirectColor = Boolean(rFlags & 0x8000);
          const brushIdOrColor = data.readUInt32LE(dOff);
          const count = data.readUInt32LE(dOff + 8);
          const rx = data.readFloatLE(dOff + 12), ry = data.readFloatLE(dOff + 16);
          if (count > 0 && dOff + 28 + count * 2 <= p + rLen) {
            const rawText = data.subarray(dOff + 28, dOff + 28 + count * 2).toString('utf16le');
            const font = fonts.get(fontId) ?? DEFAULT_FONT;
            const decoded = decodeMetafileSymbolRun(font, rawText);
            const cssFamily = await fontResolver.resolve(font, decoded.text, {
              unmappedSymbols: decoded.unmappedCount, mapVersion: decoded.mapVersion,
            });
            const fill = isDirectColor ? argbToCss(brushIdOrColor) : (brushes.get(brushIdOrColor) ?? { color: 'rgb(0,0,0)', opacity: 1 });
            svg.addElement(renderSvgTextElement({
              x: rx, y: ry, text: decoded.text, font, cssFamily, color: fill.color,
              textAlign: 0, bkMode: 1, bkColor: 'rgb(255,255,255)', clipAttr: '', transform,
            }));
            drewAnything = true;
          }
        } else if ((rType === 0x400a || rType === 0x400b) && dOff + 8 <= p + rLen) {
          const isFill = rType === 0x400a;
          const compressed = Boolean(rFlags & 0x4000);
          const brushVal = isFill ? data.readUInt32LE(dOff) : 0;
          const count = data.readUInt32LE(dOff + (isFill ? 4 : 0));
          const startOff = dOff + (isFill ? 8 : 4);
          const stride = compressed ? 8 : 16;
          const fill = isFill ? ((rFlags & 0x8000) ? argbToCss(brushVal) : brushes.get(brushVal)) : undefined;
          const pen = !isFill ? pens.get(rFlags & 0xff) : undefined;
          for (let i = 0; i < count && startOff + (i + 1) * stride <= p + rLen; i++) {
            const o = startOff + i * stride;
            const x = compressed ? data.readInt16LE(o) : data.readFloatLE(o);
            const y = compressed ? data.readInt16LE(o + 2) : data.readFloatLE(o + 4);
            const w = compressed ? data.readInt16LE(o + 4) : data.readFloatLE(o + 8);
            const h = compressed ? data.readInt16LE(o + 6) : data.readFloatLE(o + 12);
            const styleAttr = isFill
              ? `fill="${fill?.color ?? 'rgb(0,0,0)'}" fill-opacity="${fill?.opacity ?? 1}" stroke="none"`
              : `fill="none" stroke="${pen?.color ?? 'rgb(0,0,0)'}" stroke-width="${formatNum(pen?.width ?? 1)}"`;
            svg.addElement(`<rect x="${formatNum(x)}" y="${formatNum(y)}" width="${formatNum(Math.abs(w))}" height="${formatNum(Math.abs(h))}" ${styleAttr}${transformAttr(transform)}/>`);
            drewAnything = true;
          }
        } else if ((rType === 0x400d || rType === 0x400c) && dOff + 4 <= p + rLen) {
          const isFill = rType === 0x400c;
          const compressed = Boolean(rFlags & 0x4000);
          const brushVal = isFill ? data.readUInt32LE(dOff) : 0;
          const count = data.readUInt32LE(dOff + (isFill ? 4 : 0));
          const startOff = dOff + (isFill ? 8 : 4);
          const stride = compressed ? 4 : 8;
          if (count >= 2 && startOff + count * stride <= p + rLen) {
            const pts: string[] = [];
            for (let i = 0; i < count; i++) {
              const o = startOff + i * stride;
              const x = compressed ? data.readInt16LE(o) : data.readFloatLE(o);
              const y = compressed ? data.readInt16LE(o + 2) : data.readFloatLE(o + 4);
              pts.push(`${formatNum(x)},${formatNum(y)}`);
            }
            if (isFill) {
              const fill = (rFlags & 0x8000) ? argbToCss(brushVal) : brushes.get(brushVal);
              svg.addElement(`<polygon points="${pts.join(' ')}" fill="${fill?.color ?? 'rgb(0,0,0)'}" fill-opacity="${fill?.opacity ?? 1}" stroke="none"${transformAttr(transform)}/>`);
            } else {
              const pen = pens.get(rFlags & 0xff);
              svg.addElement(`<polyline points="${pts.join(' ')}" fill="none" stroke="${pen?.color ?? 'rgb(0,0,0)'}" stroke-width="${formatNum(pen?.width ?? 1)}"${transformAttr(transform)}/>`);
            }
            drewAnything = true;
          }
        }
        p += rLen;
      }
    }
    if (type === 14) break;
    pos += size;
  }
  return drewAnything;
}

export async function emfToSvg(
  data: Buffer,
  width: number,
  height: number,
  options: { catalog?: FontCatalog; signal?: AbortSignal } = {},
): Promise<{ svg: string; fontReport: MetafileFontReport }> {
  const headerSize = data.readUInt32LE(4);
  const bLeft = data.readInt32LE(8), bTop = data.readInt32LE(12), bRight = data.readInt32LE(16), bBottom = data.readInt32LE(20);
  const end = Math.min(data.length, data.readUInt32LE(48));
  const vx = bLeft, vy = bTop, vw = Math.max(1, bRight - bLeft), vh = Math.max(1, bBottom - bTop);
  const svg = new SvgDocumentBuilder(width, height, [vx, vy, vw, vh]);
  const fontResolver = new SvgFontResolver(options.catalog);

  const state: EmfState = {
    winOrgX: 0, winOrgY: 0, winExtX: vw, winExtY: vh,
    vpOrgX: 0, vpOrgY: 0, vpExtX: vw, vpExtY: vh,
    useWindowMap: false,
    transform: { ...IDENTITY_TRANSFORM },
    curX: 0, curY: 0,
    pen: { style: 0, width: 1, color: 'rgb(0,0,0)' },
    brush: { style: 0, color: 'rgb(255,255,255)' },
    font: { ...DEFAULT_FONT },
    textColor: 'rgb(0,0,0)',
    bkColor: 'rgb(255,255,255)',
    bkMode: 1,
    textAlign: 0,
    polyFillMode: 1,
  };
  const stack: EmfState[] = [];
  const objects = new Map<number, EmfObject>();
  let inPath = false;
  let pathCmds: string[] = [];
  let gdiDraws = 0;

  const mapX = (x: number) => (state.useWindowMap && state.winExtX ? (x - state.winOrgX) * (state.vpExtX / state.winExtX) + state.vpOrgX : x);
  const mapY = (y: number) => (state.useWindowMap && state.winExtY ? (y - state.winOrgY) * (state.vpExtY / state.winExtY) + state.vpOrgY : y);
  const clipAttr = () => (state.clipId ? ` clip-path="url(#${state.clipId})"` : '');
  const tAttr = () => transformAttr(state.transform);

  let pos = headerSize;
  while (pos + 8 <= end) {
    const type = data.readUInt32LE(pos);
    const size = data.readUInt32LE(pos + 4);
    if (size < 8 || pos + size > end) break;

    if (type === 9 && size >= 16) {
      state.winExtX = data.readInt32LE(pos + 8); state.winExtY = data.readInt32LE(pos + 12);
      state.useWindowMap = true;
    } else if (type === 10 && size >= 16) {
      state.winOrgX = data.readInt32LE(pos + 8); state.winOrgY = data.readInt32LE(pos + 12);
      state.useWindowMap = true;
    } else if (type === 11 && size >= 16) {
      state.vpExtX = data.readInt32LE(pos + 8); state.vpExtY = data.readInt32LE(pos + 12);
      state.useWindowMap = true;
    } else if (type === 12 && size >= 16) {
      state.vpOrgX = data.readInt32LE(pos + 8); state.vpOrgY = data.readInt32LE(pos + 12);
      state.useWindowMap = true;
    } else if (type === 18 && size >= 12) {
      state.bkMode = data.readUInt32LE(pos + 8);
    } else if (type === 19 && size >= 12) {
      state.polyFillMode = data.readUInt32LE(pos + 8);
    } else if (type === 22 && size >= 12) {
      state.textAlign = data.readUInt32LE(pos + 8);
    } else if (type === 24 && size >= 12) {
      state.textColor = colorRefToCss(data.readUInt32LE(pos + 8));
    } else if (type === 25 && size >= 12) {
      state.bkColor = colorRefToCss(data.readUInt32LE(pos + 8));
    } else if (type === 27 && size >= 16) {
      state.curX = data.readInt32LE(pos + 8); state.curY = data.readInt32LE(pos + 12);
      if (inPath) pathCmds.push(`M${formatNum(mapX(state.curX))} ${formatNum(mapY(state.curY))}`);
    } else if (type === 30 && size >= 24) {
      const l = mapX(data.readInt32LE(pos + 8)), t = mapY(data.readInt32LE(pos + 12));
      const r = mapX(data.readInt32LE(pos + 16)), b = mapY(data.readInt32LE(pos + 20));
      const id = svg.nextClipId();
      svg.addDef(`<clipPath id="${id}"><rect x="${formatNum(Math.min(l, r))}" y="${formatNum(Math.min(t, b))}" width="${formatNum(Math.abs(r - l))}" height="${formatNum(Math.abs(b - t))}"${tAttr()}/></clipPath>`);
      state.clipId = id;
    } else if (type === 33) {
      stack.push({ ...state, transform: { ...state.transform }, pen: { ...state.pen }, brush: { ...state.brush }, font: { ...state.font } });
    } else if (type === 34 && size >= 12) {
      const saved = data.readInt32LE(pos + 8);
      let restored: EmfState | undefined;
      if (saved < 0) {
        for (let i = 0; i < -saved && stack.length; i++) restored = stack.pop();
      } else if (saved > 0 && saved <= stack.length) {
        restored = stack[saved - 1];
        stack.length = saved - 1;
      }
      if (restored) Object.assign(state, restored);
    } else if (type === 35 && size >= 32) {
      state.transform = {
        a: data.readFloatLE(pos + 8), b: data.readFloatLE(pos + 12),
        c: data.readFloatLE(pos + 16), d: data.readFloatLE(pos + 20),
        e: data.readFloatLE(pos + 24), f: data.readFloatLE(pos + 28),
      };
    } else if (type === 36 && size >= 36) {
      const m: SvgTransform = {
        a: data.readFloatLE(pos + 8), b: data.readFloatLE(pos + 12),
        c: data.readFloatLE(pos + 16), d: data.readFloatLE(pos + 20),
        e: data.readFloatLE(pos + 24), f: data.readFloatLE(pos + 28),
      };
      const mode = data.readUInt32LE(pos + 32);
      if (mode === 1) state.transform = { ...IDENTITY_TRANSFORM };
      else if (mode === 2) state.transform = multiplyTransform(m, state.transform);
      else if (mode === 3) state.transform = multiplyTransform(state.transform, m);
      else if (mode === 4) state.transform = m;
    } else if (type === 37 && size >= 12) {
      const ih = data.readUInt32LE(pos + 8);
      if (ih >= 0x80000000) {
        if (STOCK_BRUSHES[ih]) state.brush = { ...STOCK_BRUSHES[ih]! };
        else if (STOCK_PENS[ih]) state.pen = { ...STOCK_PENS[ih]! };
        else if (ih >= 0x8000000a && ih <= 0x80000011) state.font = { ...DEFAULT_FONT };
      } else {
        const obj = objects.get(ih);
        if (obj?.kind === 'pen') state.pen = { ...obj.value };
        else if (obj?.kind === 'brush') state.brush = { ...obj.value };
        else if (obj?.kind === 'font') state.font = { ...obj.value };
      }
    } else if (type === 38 && size >= 28) {
      const ih = data.readUInt32LE(pos + 8);
      const style = data.readUInt32LE(pos + 12);
      const penW = Math.abs(data.readInt32LE(pos + 16));
      const color = colorRefToCss(data.readUInt32LE(pos + 24));
      objects.set(ih, { kind: 'pen', value: { style, width: penW || 1, color } });
    } else if (type === 95 && size >= 52) {
      const ih = data.readUInt32LE(pos + 8);
      const style = data.readUInt32LE(pos + 28);
      const penW = Math.abs(data.readInt32LE(pos + 32));
      const color = colorRefToCss(data.readUInt32LE(pos + 40));
      objects.set(ih, { kind: 'pen', value: { style, width: penW || 1, color } });
    } else if (type === 39 && size >= 24) {
      const ih = data.readUInt32LE(pos + 8);
      const style = data.readUInt32LE(pos + 12);
      const color = colorRefToCss(data.readUInt32LE(pos + 16));
      objects.set(ih, { kind: 'brush', value: { style, color } });
    } else if (type === 40 && size >= 12) {
      objects.delete(data.readUInt32LE(pos + 8));
    } else if (type === 82 && size >= 104) {
      const ih = data.readUInt32LE(pos + 8);
      const fh = data.readInt32LE(pos + 12);
      const escapement = data.readInt32LE(pos + 20);
      const weight = data.readInt32LE(pos + 28);
      const italic = data[pos + 32]! !== 0;
      const underline = data[pos + 33]! !== 0;
      const strikeOut = data[pos + 34]! !== 0;
      const charset = data[pos + 35]!;
      const pitchAndFamily = data[pos + 39]!;
      const faceName = data.subarray(pos + 40, pos + 104).toString('utf16le').replace(/\0.*$/, '').trim();
      objects.set(ih, {
        kind: 'font',
        value: {
          height: fh, weight, italic, underline, strikeOut, escapement, charset, pitchAndFamily,
          faceName, canonicalSymbol: normalizeCanonicalFont(faceName),
        },
      });
    } else if (type === 59) {
      inPath = true;
      pathCmds = [];
    } else if (type === 60) {
      inPath = false;
    } else if (type === 61) {
      if (inPath) pathCmds.push('Z');
    } else if (type === 62 || type === 63 || type === 64) {
      if (pathCmds.length) {
        const fill = type === 64 ? 'fill="none"' : fillAttrs(state.brush, state.polyFillMode);
        const stroke = type === 62 ? 'stroke="none"' : strokeAttrs(state.pen);
        svg.addElement(`<path d="${pathCmds.join(' ')}" ${fill} ${stroke}${tAttr()}${clipAttr()}/>`);
        gdiDraws++;
        pathCmds = [];
      }
    } else if (type === 54 && size >= 16) {
      const nx = data.readInt32LE(pos + 8), ny = data.readInt32LE(pos + 12);
      if (inPath) {
        if (!pathCmds.length) pathCmds.push(`M${formatNum(mapX(state.curX))} ${formatNum(mapY(state.curY))}`);
        pathCmds.push(`L${formatNum(mapX(nx))} ${formatNum(mapY(ny))}`);
      } else if ((state.pen.style & 0x0f) !== 5) {
        svg.addElement(`<line x1="${formatNum(mapX(state.curX))}" y1="${formatNum(mapY(state.curY))}" x2="${formatNum(mapX(nx))}" y2="${formatNum(mapY(ny))}" ${strokeAttrs(state.pen)}${tAttr()}${clipAttr()}/>`);
        gdiDraws++;
      }
      state.curX = nx; state.curY = ny;
    } else if (type === 43 && size >= 24) {
      const l = mapX(data.readInt32LE(pos + 8)), t = mapY(data.readInt32LE(pos + 12));
      const r = mapX(data.readInt32LE(pos + 16)), b = mapY(data.readInt32LE(pos + 20));
      if (inPath) {
        pathCmds.push(`M${formatNum(l)} ${formatNum(t)} L${formatNum(r)} ${formatNum(t)} L${formatNum(r)} ${formatNum(b)} L${formatNum(l)} ${formatNum(b)} Z`);
      } else {
        svg.addElement(`<rect x="${formatNum(Math.min(l, r))}" y="${formatNum(Math.min(t, b))}" width="${formatNum(Math.abs(r - l))}" height="${formatNum(Math.abs(b - t))}" ${fillAttrs(state.brush, state.polyFillMode)} ${strokeAttrs(state.pen)}${tAttr()}${clipAttr()}/>`);
        gdiDraws++;
      }
    } else if (type === 44 && size >= 32) {
      const l = mapX(data.readInt32LE(pos + 8)), t = mapY(data.readInt32LE(pos + 12));
      const r = mapX(data.readInt32LE(pos + 16)), b = mapY(data.readInt32LE(pos + 20));
      const rw = Math.abs(data.readInt32LE(pos + 24)) / 2, rh = Math.abs(data.readInt32LE(pos + 28)) / 2;
      svg.addElement(`<rect x="${formatNum(Math.min(l, r))}" y="${formatNum(Math.min(t, b))}" width="${formatNum(Math.abs(r - l))}" height="${formatNum(Math.abs(b - t))}" rx="${formatNum(rw)}" ry="${formatNum(rh)}" ${fillAttrs(state.brush, state.polyFillMode)} ${strokeAttrs(state.pen)}${tAttr()}${clipAttr()}/>`);
      gdiDraws++;
    } else if (type === 42 && size >= 24) {
      const l = mapX(data.readInt32LE(pos + 8)), t = mapY(data.readInt32LE(pos + 12));
      const r = mapX(data.readInt32LE(pos + 16)), b = mapY(data.readInt32LE(pos + 20));
      svg.addElement(`<ellipse cx="${formatNum((l + r) / 2)}" cy="${formatNum((t + b) / 2)}" rx="${formatNum(Math.abs(r - l) / 2)}" ry="${formatNum(Math.abs(b - t) / 2)}" ${fillAttrs(state.brush, state.polyFillMode)} ${strokeAttrs(state.pen)}${tAttr()}${clipAttr()}/>`);
      gdiDraws++;
    } else if ([2, 3, 4, 5, 6, 85, 86, 87, 88, 89].includes(type) && size >= 28) {
      const is16 = type >= 85;
      const count = data.readUInt32LE(pos + 24);
      const pts = readPoints(data, pos + 28, count, is16);
      if (pts.length) {
        const isBezier = type === 2 || type === 5 || type === 85 || type === 88;
        const isTo = type === 5 || type === 6 || type === 87 || type === 88;
        const isPolygon = type === 3 || type === 86;
        const cmds: string[] = [];
        if (isTo) {
          if (!inPath || !pathCmds.length) cmds.push(`M${formatNum(mapX(state.curX))} ${formatNum(mapY(state.curY))}`);
          if (isBezier) {
            for (let i = 0; i + 2 < pts.length; i += 3) {
              cmds.push(`C${formatNum(mapX(pts[i]![0]))} ${formatNum(mapY(pts[i]![1]))} ${formatNum(mapX(pts[i + 1]![0]))} ${formatNum(mapY(pts[i + 1]![1]))} ${formatNum(mapX(pts[i + 2]![0]))} ${formatNum(mapY(pts[i + 2]![1]))}`);
            }
          } else {
            for (const [x, y] of pts) cmds.push(`L${formatNum(mapX(x))} ${formatNum(mapY(y))}`);
          }
          const last = pts[pts.length - 1]!;
          state.curX = last[0]; state.curY = last[1];
        } else if (isBezier) {
          cmds.push(`M${formatNum(mapX(pts[0]![0]))} ${formatNum(mapY(pts[0]![1]))}`);
          for (let i = 1; i + 2 < pts.length; i += 3) {
            cmds.push(`C${formatNum(mapX(pts[i]![0]))} ${formatNum(mapY(pts[i]![1]))} ${formatNum(mapX(pts[i + 1]![0]))} ${formatNum(mapY(pts[i + 1]![1]))} ${formatNum(mapX(pts[i + 2]![0]))} ${formatNum(mapY(pts[i + 2]![1]))}`);
          }
        } else {
          cmds.push(`M${formatNum(mapX(pts[0]![0]))} ${formatNum(mapY(pts[0]![1]))}`);
          for (let i = 1; i < pts.length; i++) cmds.push(`L${formatNum(mapX(pts[i]![0]))} ${formatNum(mapY(pts[i]![1]))}`);
          if (isPolygon) cmds.push('Z');
        }
        if (inPath) pathCmds.push(...cmds);
        else {
          const fill = isPolygon ? fillAttrs(state.brush, state.polyFillMode) : 'fill="none"';
          svg.addElement(`<path d="${cmds.join(' ')}" ${fill} ${strokeAttrs(state.pen)}${tAttr()}${clipAttr()}/>`);
          gdiDraws++;
        }
      }
    } else if ([7, 8, 90, 91].includes(type) && size >= 32) {
      const is16 = type >= 90;
      const isPolygon = type === 8 || type === 91;
      const nPolys = data.readUInt32LE(pos + 24);
      const totalPts = data.readUInt32LE(pos + 28);
      const countsEnd = pos + 32 + nPolys * 4;
      if (nPolys > 0 && countsEnd <= pos + size) {
        const counts: number[] = [];
        for (let i = 0; i < nPolys; i++) counts.push(data.readUInt32LE(pos + 32 + i * 4));
        const pts = readPoints(data, countsEnd, totalPts, is16);
        const cmds: string[] = [];
        let cursor = 0;
        for (const c of counts) {
          for (let i = 0; i < c && cursor < pts.length; i++, cursor++) {
            const [x, y] = pts[cursor]!;
            cmds.push(`${i === 0 ? 'M' : 'L'}${formatNum(mapX(x))} ${formatNum(mapY(y))}`);
          }
          if (isPolygon && c > 0) cmds.push('Z');
        }
        if (cmds.length) {
          if (inPath) pathCmds.push(...cmds);
          else {
            const fill = isPolygon ? fillAttrs(state.brush, state.polyFillMode) : 'fill="none"';
            svg.addElement(`<path d="${cmds.join(' ')}" ${fill} ${strokeAttrs(state.pen)}${tAttr()}${clipAttr()}/>`);
            gdiDraws++;
          }
        }
      }
    } else if (type === 81 && size >= 80 && svg.embeddedDibs < MAX_EMBEDDED_DIBS) {
      const xDest = mapX(data.readInt32LE(pos + 24)), yDest = mapY(data.readInt32LE(pos + 28));
      const offBmi = data.readUInt32LE(pos + 48), cbBmi = data.readUInt32LE(pos + 52);
      const offBits = data.readUInt32LE(pos + 56), cbBits = data.readUInt32LE(pos + 60);
      const cxDest = data.readInt32LE(pos + 72), cyDest = data.readInt32LE(pos + 76);
      if (cbBmi >= 40 && cbBits > 0 && offBmi + cbBmi <= size && offBits + cbBits <= size) {
        const dib = Buffer.concat([data.subarray(pos + offBmi, pos + offBmi + cbBmi), data.subarray(pos + offBits, pos + offBits + cbBits)]);
        const uri = await dibToPngDataUri(dib, options.signal);
        if (uri) {
          svg.embeddedDibs++;
          svg.addElement(`<image x="${formatNum(Math.min(xDest, xDest + cxDest))}" y="${formatNum(Math.min(yDest, yDest + cyDest))}" width="${formatNum(Math.abs(cxDest))}" height="${formatNum(Math.abs(cyDest))}" preserveAspectRatio="none" href="${uri}"${tAttr()}${clipAttr()}/>`);
          gdiDraws++;
        }
      }
    } else if (type === 76 && size >= 100 && svg.embeddedDibs < MAX_EMBEDDED_DIBS) {
      const xDest = mapX(data.readInt32LE(pos + 24)), yDest = mapY(data.readInt32LE(pos + 28));
      const cxDest = data.readInt32LE(pos + 32), cyDest = data.readInt32LE(pos + 36);
      const rop = data.readUInt32LE(pos + 40);
      const offBmi = data.readUInt32LE(pos + 84), cbBmi = data.readUInt32LE(pos + 88);
      const offBits = data.readUInt32LE(pos + 92), cbBits = data.readUInt32LE(pos + 96);
      if (cbBmi >= 40 && cbBits > 0 && offBmi + cbBmi <= size && offBits + cbBits <= size) {
        const dib = Buffer.concat([data.subarray(pos + offBmi, pos + offBmi + cbBmi), data.subarray(pos + offBits, pos + offBits + cbBits)]);
        const uri = await dibToPngDataUri(dib, options.signal);
        if (uri) {
          svg.embeddedDibs++;
          svg.addElement(`<image x="${formatNum(Math.min(xDest, xDest + cxDest))}" y="${formatNum(Math.min(yDest, yDest + cyDest))}" width="${formatNum(Math.abs(cxDest))}" height="${formatNum(Math.abs(cyDest))}" preserveAspectRatio="none" href="${uri}"${tAttr()}${clipAttr()}/>`);
          gdiDraws++;
        }
      } else if (rop === 0x00f00021 || rop === 0x00ff0062 || rop === 0x00000042) {
        const fill = rop === 0x00ff0062 ? 'rgb(255,255,255)' : rop === 0x00000042 ? 'rgb(0,0,0)' : state.brush.style === 1 ? 'none' : state.brush.color;
        if (fill !== 'none') {
          svg.addElement(`<rect x="${formatNum(Math.min(xDest, xDest + cxDest))}" y="${formatNum(Math.min(yDest, yDest + cyDest))}" width="${formatNum(Math.abs(cxDest))}" height="${formatNum(Math.abs(cyDest))}" fill="${fill}" stroke="none"${tAttr()}${clipAttr()}/>`);
          gdiDraws++;
        }
      }
    } else if ((type === 83 || type === 84) && size >= 76) {
      const rx = data.readInt32LE(pos + 36), ry = data.readInt32LE(pos + 40);
      const chars = data.readUInt32LE(pos + 44);
      const offString = data.readUInt32LE(pos + 48);
      const fOptions = data.readUInt32LE(pos + 52);
      const offDx = data.readUInt32LE(pos + 72);
      const stride = type === 84 ? 2 : 1;
      if (chars > 0 && offString >= 76 && offString + chars * stride <= size) {
        const glyphIndex = Boolean(fOptions & 0x10);
        let opaqueRect: [number, number, number, number] | undefined;
        if (fOptions & 0x02) {
          const rl = mapX(data.readInt32LE(pos + 56)), rt = mapY(data.readInt32LE(pos + 60));
          const rr = mapX(data.readInt32LE(pos + 64)), rb = mapY(data.readInt32LE(pos + 68));
          opaqueRect = [Math.min(rl, rr), Math.min(rt, rb), Math.abs(rr - rl), Math.abs(rb - rt)];
        }
        const raw = type === 84
          ? data.subarray(pos + offString, pos + offString + chars * 2).toString('utf16le')
          : data.subarray(pos + offString, pos + offString + chars);
        const decoded = glyphIndex
          ? { text: '\u25a1'.repeat(Math.min(chars, 64)), mappedCount: 0, unmappedCount: chars, mapVersion: undefined }
          : decodeMetafileSymbolRun(state.font, raw);
        const pdy = Boolean(fOptions & 0x2000);
        const dxStep = pdy ? 8 : 4;
        let dx: number[] | undefined;
        let rawAdvance = 0;
        const dxScale = state.useWindowMap && state.winExtX ? state.vpExtX / state.winExtX : 1;
        if (!glyphIndex && offDx >= 76 && offDx + chars * dxStep <= size) {
          const rawDx: number[] = [];
          for (let i = 0; i < chars; i++) {
            const step = data.readInt32LE(pos + offDx + i * dxStep);
            rawAdvance += step;
            rawDx.push(step * dxScale);
          }
          dx = collapseDxForRun(raw, rawDx, decoded.text, state.font);
        }
        const cssFamily = await fontResolver.resolve(state.font, decoded.text, {
          glyphIndex, unmappedSymbols: decoded.unmappedCount, mapVersion: decoded.mapVersion,
        });
        const useX = (state.textAlign & 1) ? state.curX : rx;
        const useY = (state.textAlign & 1) ? state.curY : ry;
        svg.addElement(renderSvgTextElement({
          x: mapX(useX), y: mapY(useY), text: decoded.text, font: state.font, cssFamily,
          color: state.textColor, textAlign: state.textAlign, bkMode: state.bkMode, bkColor: state.bkColor,
          opaqueRect, dx, clipAttr: clipAttr(), transform: state.transform,
        }));
        if (state.textAlign & 1) state.curX += rawAdvance;
        gdiDraws++;
      }
    } else if (!EMF_IGNORED.has(type)) {
      svg.unsupportedRecords++;
    }

    if (type === 14) break;
    pos += size;
  }

  if (gdiDraws === 0) {
    await replayEmfPlus(data, headerSize, end, svg, fontResolver);
  }

  return { svg: svg.build(), fontReport: fontResolver.buildReport(svg.unsupportedRecords) };
}
