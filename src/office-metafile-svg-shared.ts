import { createHash } from 'node:crypto';
import { DocumentError } from './errors.js';
import { cjkCharsetForFontName, decodeGdiText, fontFamilyAliases, GDI_CHARSET_DEFAULT, GDI_CHARSET_SYMBOL, normalizeFontName } from './font-charset.js';
import { FontCatalog, sharedFontCatalog } from './font-catalog.js';
import { decodeBitmap } from './office-bitmap.js';
import type { MetafileFontEntryReport, MetafileFontReport } from './office-gdi-fonts.js';
import { requireSharp } from './sharp-runtime.js';
import { canonicalSymbolFont, decodeSymbol, isPuaCode, symbolFontTable } from './symbol-maps.js';

export const MAX_SVG_ELEMENTS = 50_000;
export const MAX_SVG_BYTES = 16 * 1024 * 1024;
export const MAX_EMBEDDED_DIBS = 64;
export const MAX_EMBEDDED_DIB_PIXELS = 4_000_000;

export interface SvgPen {
  style: number;
  width: number;
  color: string;
}

export interface SvgBrush {
  style: number;
  color: string;
}

export interface SvgFont {
  height: number;
  weight: number;
  italic: boolean;
  underline: boolean;
  strikeOut: boolean;
  escapement: number;
  charset: number;
  pitchAndFamily: number;
  faceName: string;
  canonicalSymbol?: string;
}

export interface SvgTransform {
  a: number;
  b: number;
  c: number;
  d: number;
  e: number;
  f: number;
}

export const IDENTITY_TRANSFORM: SvgTransform = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 };

export function multiplyTransform(left: SvgTransform, right: SvgTransform): SvgTransform {
  return {
    a: left.a * right.a + left.b * right.c,
    b: left.a * right.b + left.b * right.d,
    c: left.c * right.a + left.d * right.c,
    d: left.c * right.b + left.d * right.d,
    e: left.e * right.a + left.f * right.c + right.e,
    f: left.e * right.b + left.f * right.d + right.f,
  };
}

export function isIdentityTransform(t: SvgTransform): boolean {
  return Math.abs(t.a - 1) < 1e-6 && Math.abs(t.b) < 1e-6 && Math.abs(t.c) < 1e-6
    && Math.abs(t.d - 1) < 1e-6 && Math.abs(t.e) < 1e-6 && Math.abs(t.f) < 1e-6;
}

export function formatNum(value: number): string {
  if (!Number.isFinite(value)) return '0';
  const rounded = Math.round(value * 1000) / 1000;
  return Object.is(rounded, -0) ? '0' : String(rounded);
}

export function escapeXml(text: string): string {
  return text
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&#39;');
}

export function colorRefToCss(colorRef: number): string {
  const r = colorRef & 0xff;
  const g = (colorRef >>> 8) & 0xff;
  const b = (colorRef >>> 16) & 0xff;
  return `rgb(${r},${g},${b})`;
}

export function argbToCss(argb: number): { color: string; opacity: number } {
  const a = ((argb >>> 24) & 0xff) / 255;
  const r = (argb >>> 16) & 0xff;
  const g = (argb >>> 8) & 0xff;
  const b = argb & 0xff;
  return { color: `rgb(${r},${g},${b})`, opacity: Math.round(a * 1000) / 1000 };
}

export function penDashArray(style: number, width: number): string | undefined {
  const unit = Math.max(1, width);
  switch (style & 0x0f) {
    case 1: return `${formatNum(unit * 4)},${formatNum(unit * 2)}`;
    case 2: return `${formatNum(unit)},${formatNum(unit * 2)}`;
    case 3: return `${formatNum(unit * 4)},${formatNum(unit * 2)},${formatNum(unit)},${formatNum(unit * 2)}`;
    case 4: return `${formatNum(unit * 4)},${formatNum(unit * 2)},${formatNum(unit)},${formatNum(unit * 2)},${formatNum(unit)},${formatNum(unit * 2)}`;
    default: return undefined;
  }
}

export function genericFamilyForPitch(pitchAndFamily: number): string {
  const family = pitchAndFamily & 0xf0;
  if (family === 0x10) return 'serif';
  if (family === 0x20) return 'sans-serif';
  if (family === 0x30) return 'monospace';
  if (family === 0x40) return 'cursive';
  return 'sans-serif';
}

function decodeMetafileSymbolRun(font: SvgFont, textOrBytes: Buffer | string): {
  text: string;
  mappedCount: number;
  unmappedCount: number;
  mapVersion?: string;
} {
  const key = font.canonicalSymbol;
  if (!key) {
    const text = typeof textOrBytes === 'string'
      ? textOrBytes
      : decodeGdiText(textOrBytes, font.charset, font.faceName);
    return { text, mappedCount: 0, unmappedCount: 0 };
  }
  const table = symbolFontTable(key);
  let out = '';
  let mappedCount = 0;
  let unmappedCount = 0;
  if (typeof textOrBytes === 'string') {
    for (const scalar of textOrBytes) {
      const code = scalar.codePointAt(0)!;
      if (isPuaCode(code) || (code >= 0x20 && code <= 0xff)) {
        const [mapped] = decodeSymbol(key, code.toString(16).toUpperCase().padStart(4, '0'));
        if (mapped !== undefined) {
          out += mapped;
          mappedCount++;
        } else {
          out += '\u25a1';
          unmappedCount++;
        }
      } else {
        out += scalar;
      }
    }
  } else {
    for (let i = 0; i < textOrBytes.length; i++) {
      const byte = textOrBytes[i]!;
      if (byte < 0x20) continue;
      const [mapped] = decodeSymbol(key, byte.toString(16).toUpperCase().padStart(2, '0'));
      if (mapped !== undefined) {
        out += mapped;
        mappedCount++;
      } else {
        out += '\u25a1';
        unmappedCount++;
      }
    }
  }
  return { text: out, mappedCount, unmappedCount, mapVersion: table?.evidence.mapVersion };
}

export async function dibToPngDataUri(dib: Buffer, signal?: AbortSignal): Promise<string | undefined> {
  if (dib.length < 40) return undefined;
  const headerSize = dib.readUInt32LE(0);
  if (headerSize < 40 || headerSize > dib.length) return undefined;
  const bitCount = dib.readUInt16LE(14);
  const compression = dib.readUInt32LE(16);
  const clrUsed = dib.readUInt32LE(32);
  let paletteBytes = 0;
  if (bitCount <= 8) paletteBytes = (clrUsed || (1 << bitCount)) * 4;
  else if (compression === 3 && headerSize === 40) paletteBytes = 12;
  const dataOffset = 14 + headerSize + paletteBytes;
  if (dataOffset > 14 + dib.length) return undefined;
  const bmp = Buffer.allocUnsafe(14 + dib.length);
  bmp.write('BM', 0, 'ascii');
  bmp.writeUInt32LE(bmp.length, 2);
  bmp.writeUInt32LE(0, 6);
  bmp.writeUInt32LE(dataOffset, 10);
  dib.copy(bmp, 14);
  try {
    const decoded = decodeBitmap(bmp, MAX_EMBEDDED_DIB_PIXELS);
    const sharp = requireSharp({ stage: 'render' }, signal);
    const png = await sharp(decoded.pixels, {
      raw: { width: decoded.width, height: decoded.height, channels: 4 },
      limitInputPixels: MAX_EMBEDDED_DIB_PIXELS,
    }).png({ compressionLevel: 3 }).toBuffer();
    return `data:image/png;base64,${png.toString('base64')}`;
  } catch {
    return undefined;
  }
}

export class SvgFontResolver {
  private readonly cache = new Map<string, { cssFamily: string; report: MetafileFontEntryReport }>();
  private readonly warnings = new Set<string>();
  private readonly usedFaces = new Set<string>();

  constructor(private readonly catalog: FontCatalog = sharedFontCatalog()) {}

  async decodeRun(font: SvgFont, raw: Buffer | string): Promise<ReturnType<typeof decodeMetafileSymbolRun>> {
    if (typeof raw === 'string' || font.canonicalSymbol || font.charset !== GDI_CHARSET_SYMBOL) return decodeMetafileSymbolRun(font, raw);
    const face = font.faceName && await this.catalog.findExact(font.faceName, { symbolOnly: true, weight: font.weight, italic: font.italic });
    const cmap = face ? await this.catalog.cmapOf(face) : undefined;
    let text = '', unmappedCount = 0;
    for (const slot of raw) {
      if (slot < 0x20) continue;
      const code = cmap?.symbolRenderingCode(slot);
      if (code !== undefined) text += String.fromCodePoint(code);
      else { text += '\u25a1'; unmappedCount++; }
    }
    return { text, mappedCount: 0, unmappedCount };
  }

  async resolve(font: SvgFont, sampleText: string, options: { glyphIndex?: boolean; unmappedSymbols?: number; mapVersion?: string } = {}): Promise<string> {
    const key = `${font.faceName.toLowerCase()}\0${font.charset}\0${font.canonicalSymbol ?? ''}\0${font.weight}\0${Number(font.italic)}\0${options.glyphIndex ? 1 : 0}`;
    if (options.unmappedSymbols) this.warnings.add(`Metafile symbol font "${font.faceName}" contains unmapped glyph codes.`);
    const existing = this.cache.get(key);
    if (existing) return existing.cssFamily;
    const generic = genericFamilyForPitch(font.pitchAndFamily);
    const points = [...sampleText].map(ch => ch.codePointAt(0)!).filter(cp => cp > 0x20).slice(0, 64);
    const stack: string[] = [];
    const pushFamily = (name: string | undefined) => {
      if (!name) return;
      const clean = name.replace(/["'\\<>]/g, '').trim();
      if (clean && !stack.some(item => item.toLowerCase() === clean.toLowerCase())) stack.push(clean);
    };

    let status: MetafileFontEntryReport['status'] = 'missing';
    let resolved: string | undefined;
    let sourceSha256: string | undefined;
    let basis: string | undefined;

    if (font.canonicalSymbol) {
      const covering = await this.catalog.findCovering(points, { symbolMath: true });
      if (covering) {
        resolved = covering.families[0];
        pushFamily(resolved);
        this.usedFaces.add(`${covering.path}#${covering.faceIndex}`);
        status = 'symbol-unicode-fallback';
        basis = `metafile-svg-symbol-map:${options.mapVersion ?? font.canonicalSymbol}`;
      }
      for (const fallback of ['Cambria Math', 'STIX Two Math', 'Segoe UI Symbol', 'Apple Symbols', 'OpenSymbol', 'Noto Sans Math', 'DejaVu Sans']) {
        pushFamily(fallback);
      }
    } else {
      const exact = font.faceName ? await this.catalog.findExact(font.faceName, { weight: font.weight, italic: font.italic, symbolOnly: font.charset === GDI_CHARSET_SYMBOL }) : undefined;
      if (exact) {
        resolved = exact.families[0] ?? font.faceName;
        pushFamily(font.faceName);
        pushFamily(resolved);
        this.usedFaces.add(`${exact.path}#${exact.faceIndex}`);
        status = 'exact';
      } else {
        const alias = font.faceName ? await this.catalog.findAlias(font.faceName, { weight: font.weight, italic: font.italic }) : undefined;
        if (alias) {
          resolved = alias.families[0];
          pushFamily(resolved);
          this.usedFaces.add(`${alias.path}#${alias.faceIndex}`);
          status = 'substituted';
          basis = 'font-family-alias';
        }
        const covering = points.length ? await this.catalog.findCovering(points, { preferredFamilies: font.faceName ? fontFamilyAliases(font.faceName) : [] }) : undefined;
        if (covering) {
          const coverName = covering.families[0];
          pushFamily(coverName);
          this.usedFaces.add(`${covering.path}#${covering.faceIndex}`);
          if (!resolved) {
            resolved = coverName;
            status = 'substituted';
            basis = 'unicode-coverage-fallback';
          }
        }
        if (font.faceName) pushFamily(font.faceName);
        for (const candidate of fontFamilyAliases(font.faceName)) {
          if (candidate !== normalizeFontName(font.faceName)) pushFamily(candidate);
        }
      }
    }

    if (options.glyphIndex) {
      this.warnings.add(`Metafile text for "${font.faceName}" uses raw glyph indices; cross-platform SVG fallback cannot reliably map glyph indices.`);
    }

    stack.push(generic);
    const cssFamily = stack.map(item => (item === generic ? item : `'${escapeXml(item)}'`)).join(', ');
    const report: MetafileFontEntryReport = {
      requested: font.faceName || '(default)',
      charset: font.charset ?? GDI_CHARSET_DEFAULT,
      ...(resolved && { resolved }),
      status,
      ...(sourceSha256 && { sourceSha256 }),
      ...(basis && { basis }),
      ...(options.glyphIndex && { glyphIndexUsed: true }),
    };
    this.cache.set(key, { cssFamily, report });
    return cssFamily;
  }

  buildReport(unsupportedRecords: number): MetafileFontReport {
    const warnings = [...this.warnings];
    if (unsupportedRecords > 0) {
      warnings.push(`Cross-platform metafile renderer skipped ${unsupportedRecords} unsupported drawing record(s).`);
    }
    const envDigest = 'metafile-svg-v1-' + createHash('sha256').update([...this.usedFaces].sort().join('\n')).digest('hex').slice(0, 16);
    return {
      backend: 'metafile-svg',
      fontEnvironmentDigest: envDigest,
      fonts: [...this.cache.values()].map(entry => entry.report),
      warnings,
    };
  }
}

export class SvgDocumentBuilder {
  private readonly defs: string[] = [];
  private readonly body: string[] = [];
  private bytes = 0;
  private elements = 0;
  private clipId = 0;
  embeddedDibs = 0;
  unsupportedRecords = 0;

  readonly viewBox: [number, number, number, number];

  constructor(
    readonly width: number,
    readonly height: number,
    viewBox: readonly [number, number, number, number],
  ) {
    this.viewBox = [viewBox[0], viewBox[1], viewBox[2], viewBox[3]];
  }

  private account(fragment: string): void {
    this.elements++;
    this.bytes += Buffer.byteLength(fragment);
    if (this.elements > MAX_SVG_ELEMENTS || this.bytes > MAX_SVG_BYTES) {
      throw new DocumentError('DOCUMENT_TOO_LARGE', 'Cross-platform metafile SVG output exceeds its complexity budget.', { stage: 'render' });
    }
  }

  addDef(fragment: string): void {
    this.account(fragment);
    this.defs.push(fragment);
  }

  addElement(fragment: string): void {
    this.account(fragment);
    this.body.push(fragment);
  }

  nextClipId(): string {
    return `c${++this.clipId}`;
  }

  build(): string {
    const [vx, vy, vw, vh] = this.viewBox;
    const defsBlock = this.defs.length ? `<defs>${this.defs.join('')}</defs>` : '';
    return `<svg xmlns="http://www.w3.org/2000/svg" width="${this.width}" height="${this.height}" viewBox="${formatNum(vx)} ${formatNum(vy)} ${formatNum(vw)} ${formatNum(vh)}">${defsBlock}${this.body.join('')}</svg>`;
  }
}

export function collapseDxForRun(
  raw: Buffer | string,
  rawDx: readonly number[],
  decodedText: string,
  font: SvgFont,
): number[] | undefined {
  const scalars = [...decodedText];
  if (!scalars.length) return undefined;
  if (rawDx.length === scalars.length) return [...rawDx];
  if (typeof raw === 'string') {
    const out: number[] = [];
    let unit = 0;
    for (const ch of scalars) {
      const len = ch.length;
      if (unit + len > rawDx.length) return undefined;
      let sum = 0;
      for (let k = 0; k < len; k++) sum += rawDx[unit + k]!;
      out.push(sum);
      unit += len;
    }
    return out;
  }
  if (font.canonicalSymbol) {
    const out: number[] = [];
    for (let i = 0; i < raw.length && i < rawDx.length; i++) {
      if (raw[i]! >= 0x20) out.push(rawDx[i]!);
    }
    return out.length === scalars.length ? out : undefined;
  }
  const dbcs = font.charset === 128 || font.charset === 129 || font.charset === 130 || font.charset === 134 || font.charset === 136
    || cjkCharsetForFontName(font.faceName) !== undefined;
  if (dbcs) {
    const out: number[] = [];
    for (let i = 0; i < raw.length && i < rawDx.length;) {
      if (raw[i]! >= 0x80 && i + 1 < raw.length && i + 1 < rawDx.length) {
        out.push(rawDx[i]! + rawDx[i + 1]!);
        i += 2;
      } else {
        out.push(rawDx[i]!);
        i += 1;
      }
    }
    if (out.length === scalars.length) return out;
  }
  return undefined;
}

export function renderSvgTextElement(params: {
  x: number;
  y: number;
  text: string;
  font: SvgFont;
  cssFamily: string;
  color: string;
  textAlign: number;
  bkMode: number;
  bkColor: string;
  opaqueRect?: readonly [number, number, number, number];
  dx?: readonly number[];
  clipAttr: string;
  transform?: SvgTransform;
}): string {
  const { x, y, text, font, cssFamily, color, textAlign, bkMode, bkColor, opaqueRect, dx, clipAttr, transform } = params;
  const parts: string[] = [];
  if (opaqueRect) {
    const [rx, ry, rw, rh] = opaqueRect;
    if (rw > 0 && rh > 0) {
      parts.push(`<rect x="${formatNum(rx)}" y="${formatNum(ry)}" width="${formatNum(rw)}" height="${formatNum(rh)}" fill="${bkColor}"${clipAttr}/>`);
    }
  }
  const fontSize = Math.max(1, Math.abs(font.height) || 12);
  const horiz = textAlign & 0x06;
  const anchor = horiz === 0x06 ? 'middle' : horiz === 0x02 ? 'end' : 'start';
  const vert = textAlign & 0x18;
  const baselineOffset = vert === 0x18 ? 0 : vert === 0x08 ? -fontSize * 0.2 : fontSize * 0.82;
  const ty = y + baselineOffset;
  const attrs: string[] = [
    `font-family="${cssFamily}"`,
    `font-size="${formatNum(fontSize)}"`,
    `fill="${color}"`,
    `text-anchor="${anchor}"`,
    `xml:space="preserve"`,
  ];
  if (font.weight >= 600) attrs.push(`font-weight="${font.weight >= 700 ? 'bold' : font.weight}"`);
  if (font.italic) attrs.push('font-style="italic"');
  if (font.underline && font.strikeOut) attrs.push('text-decoration="underline line-through"');
  else if (font.underline) attrs.push('text-decoration="underline"');
  else if (font.strikeOut) attrs.push('text-decoration="line-through"');

  const transforms: string[] = [];
  if (transform && !isIdentityTransform(transform)) {
    transforms.push(`matrix(${formatNum(transform.a)} ${formatNum(transform.b)} ${formatNum(transform.c)} ${formatNum(transform.d)} ${formatNum(transform.e)} ${formatNum(transform.f)})`);
  }
  if (font.escapement) {
    const degrees = -(font.escapement / 10);
    transforms.push(`rotate(${formatNum(degrees)} ${formatNum(x)} ${formatNum(ty)})`);
  }
  if (transforms.length) attrs.push(`transform="${transforms.join(' ')}"`);
  if (bkMode === 2 && !opaqueRect) {
    attrs.push(`data-bk="${bkColor}"`);
  }

  const scalars = [...text];
  const hasPerCharDx = Boolean(dx && dx.length >= scalars.length && scalars.length > 1);
  if (hasPerCharDx) {
    const totalAdvance = dx!.slice(0, scalars.length).reduce((sum, value) => sum + value, 0);
    const startX = horiz === 0x06 ? x - totalAdvance / 2 : horiz === 0x02 ? x - totalAdvance : x;
    const adjustedAttrs = attrs.map(attr => attr.startsWith('text-anchor=') ? 'text-anchor="start"' : attr);
    adjustedAttrs.push(`y="${formatNum(ty)}"`);
    let cursor = startX;
    const spans: string[] = [];
    for (let i = 0; i < scalars.length; i++) {
      spans.push(`<tspan x="${formatNum(cursor)}">${escapeXml(scalars[i]!)}</tspan>`);
      cursor += dx![i]!;
    }
    parts.push(`<text ${adjustedAttrs.join(' ')}${clipAttr}>${spans.join('')}</text>`);
  } else {
    attrs.push(`x="${formatNum(x)}"`, `y="${formatNum(ty)}"`);
    parts.push(`<text ${attrs.join(' ')}${clipAttr}>${escapeXml(text)}</text>`);
  }
  return parts.join('');
}

export function strokeAttrs(pen: SvgPen): string {
  if ((pen.style & 0x0f) === 5) return 'stroke="none"';
  const width = Math.max(0.5, pen.width || 1);
  const dash = penDashArray(pen.style, width);
  return `stroke="${pen.color}" stroke-width="${formatNum(width)}" stroke-linecap="round" stroke-linejoin="round"${dash ? ` stroke-dasharray="${dash}"` : ''}`;
}

export function fillAttrs(brush: SvgBrush, polyFillMode: number): string {
  if (brush.style === 1) return 'fill="none"';
  return `fill="${brush.color}"${polyFillMode === 2 ? ' fill-rule="nonzero"' : ' fill-rule="evenodd"'}`;
}

export function normalizeCanonicalFont(faceName: string): string | undefined {
  return canonicalSymbolFont(faceName);
}
