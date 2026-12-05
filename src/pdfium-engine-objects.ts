import type { Ptr } from '@embedpdf/engine-runtime';
import type { PdfDeclarationPage, PdfDeclarationPaint } from './pdf-native-declaration-source.js';
import type { PdfiumCharacter } from './pdfium-engine.js';
import { rasterAlphaBounds, type PdfiumPaintVisitor, type PdfiumRasterPlacement } from './pdfium-engine-clip.js';
import type { PdfiumBox } from './pdfium-engine.js';
import { pdfiumBaseFont, pdfiumEmbeddedFontSha256 } from './pdfium-engine-font.js';
import { addPointer, type PdfiumRuntime } from './pdfium-engine-runtime.js';
import { requiresSimpleFontCheck } from './pdf-native-simple-font.js';

export interface ObjectCharacter { character: PdfiumCharacter; index: number }
export interface PdfiumPaint {
  handle: Ptr;
  type: number;
  ordinal: number;
  path: number[];
  fullyVisible: boolean;
  glyphs: ObjectCharacter[];
  raster?: PdfiumRasterPlacement;
}

export interface PdfiumMaskedPaint {
  bbox: PdfiumBox;
  objectPath: number[];
  objectId: string;
  streamId: string;
  offset: number;
  maskPixels: [number, number];
}

const paintTypes = { text: 1, path: 2, image: 3, shading: 4, form: 5 };
const sourceType = (paint: PdfDeclarationPaint) => paintTypes[paint.kind];
const structural = (type: number) => type === paintTypes.text || type === paintTypes.form;

export class PdfiumDeclarationObjects implements PdfiumPaintVisitor {
  readonly needsBounds: boolean;
  readonly needsRasterBounds: boolean;
  readonly shows: (PdfiumPaint | undefined)[] = [];
  readonly paintHolders = new Map<string, PdfiumPaint[]>();
  private readonly holders = new Map<Ptr, PdfiumPaint[]>();
  private readonly byHandle = new Map<Ptr, PdfiumPaint | undefined>();
  private readonly fontDigests = new Map<Ptr, string | undefined>();

  constructor(readonly runtime: PdfiumRuntime, readonly textPage: Ptr, readonly scratch: Ptr, readonly source: PdfDeclarationPage) {
    this.needsBounds = source.actualText.length > 0;
    this.needsRasterBounds = source.hasRasterMasks === true;
  }

  object(holder: Ptr, index: number, handle: Ptr, type: number, fullyVisible: boolean, raster?: PdfiumRasterPlacement) {
    let paints = this.holders.get(holder);
    if (!paints) this.holders.set(holder, paints = []);
    const record: PdfiumPaint = { handle, ordinal: index + 1, type, fullyVisible, path: [], glyphs: [], ...(raster && { raster }) };
    paints.push(record);
    this.byHandle.set(handle, this.byHandle.has(handle) ? undefined : record);
  }

  maskedPaints(): PdfiumMaskedPaint[] {
    const regions: PdfiumMaskedPaint[] = [];
    for (const [invocation, paints] of this.paintHolders) {
      const declarations = this.source.holders.get(invocation)!;
      for (const [index, paint] of paints.entries()) {
        const declaration = declarations[index];
        if (!paint.raster || declaration?.kind !== 'image' || !declaration.mask) continue;
        const { alphaBox, maskPixels, objectId, location: { streamId, offset } } = declaration.mask;
        const bbox = rasterAlphaBounds(alphaBox, paint.raster);
        if (bbox) regions.push({ bbox, objectPath: paint.path, objectId, streamId, offset, maskPixels });
        if (regions.length > 64) return [];
      }
    }
    return regions;
  }

  bind(page: Ptr) {
    const fonts = new Map<Ptr, string | undefined>();
    const stack = [{ handle: page, invocation: this.source.rootInvocation, parent: [] as number[] }];
    const forms: { item: PdfiumPaint; childInvocation: string }[] = [];
    while (stack.length) {
      const { handle, invocation, parent } = stack.pop()!;
      const all = this.holders.get(handle) ?? [];
      const paints = this.source.holders.get(invocation);
      if (!paints) continue;
      const native = all.filter(item => structural(item.type));
      const source = paints.filter(paint => structural(sourceType(paint)));
      if (source.length !== native.length || native.some((item, index) => item.type !== sourceType(source[index]!))) continue;
      for (const item of all) item.path = [...parent, item.ordinal];
      if (all.length === paints.length && all.every((item, index) => item.type === sourceType(paints[index]!) && this.byHandle.get(item.handle))) {
        this.paintHolders.set(invocation, all);
      }
      for (const [index, paint] of source.entries()) {
        const item = native[index]!;
        if (!this.byHandle.get(item.handle)) continue;
        if (paint.kind === 'form') {
          stack.push({ handle: item.handle, invocation: paint.childInvocation, parent: item.path });
          if (this.needsBounds) forms.push({ item, childInvocation: paint.childInvocation });
        } else if (paint.kind === 'text') {
          const show = this.source.shows[paint.showIndex]!;
          const declared = show.font?.baseFont;
          const font = this.runtime.api.FPDFTextObj_GetFont(item.handle);
          if (!font) continue;
          if (declared) {
            if (!fonts.has(font)) fonts.set(font, pdfiumBaseFont(this.runtime, font));
            const name = fonts.get(font);
            const strip = (value: string) => value.replace(/^[A-Z]{6}\+/, '')
              .replace(/-(?:Identity-[HV]|Uni[A-Za-z0-9_-]+|ETen[A-Za-z0-9_-]*|GB[A-Za-z0-9_-]*|KSC[A-Za-z0-9_-]*|90ms-[A-Za-z0-9_-]*|H|V)$/u, '');
            if (name !== declared && name !== declared.replace(/^[A-Z]{6}\+/, '') && (!name || strip(name) !== strip(declared))) continue;
          }
          this.shows[paint.showIndex] = item;
        }
      }
    }
    for (const { item, childInvocation } of forms.reverse()) {
      const children = this.paintHolders.get(childInvocation);
      item.fullyVisible &&= !!children?.length && children.every(child => child.fullyVisible);
    }
  }

  observe(handle: Ptr, character: PdfiumCharacter, index: number) {
    this.byHandle.get(handle)?.glyphs.push({ character, index });
  }

  markGlyphEvidenceRequirements() {
    for (const [index, show] of this.source.shows.entries()) {
      const font = show.font;
      if (!font?.unverifiedEncoding && !font?.simpleEncoding) continue;
      for (const { character } of this.shows[index]?.glyphs ?? []) {
        if (font.unverifiedEncoding) character.unverifiedFontId = font.id;
        if (font.simpleEncoding && character.font && requiresSimpleFontCheck(font.simpleEncoding, character.font.embedded)) {
          character.simpleLockedFontCheck = true;
        }
      }
    }
  }

  usesEmbeddedFont(object: PdfiumPaint) {
    const { api } = this.runtime;
    const font = api.FPDFTextObj_GetFont(object.handle);
    return !!font && api.FPDFFont_GetIsEmbedded(font) === 1;
  }

  embeddedFontSha256(object: PdfiumPaint) {
    const font = this.runtime.api.FPDFTextObj_GetFont(object.handle);
    if (!font) return;
    if (!this.fontDigests.has(font)) this.fontDigests.set(font, pdfiumEmbeddedFontSha256(this.runtime, font));
    return this.fontDigests.get(font);
  }

  origin(index: number): [number, number] | undefined {
    const { runtime, textPage, scratch } = this;
    if (!runtime.api.FPDFText_GetCharOrigin(textPage, index, scratch, addPointer(scratch, 8))) return;
    const view = runtime.view(scratch, 16);
    const x = view.getFloat64(0, true), y = view.getFloat64(8, true);
    if (Number.isFinite(x) && Number.isFinite(y)) return [x, y];
  }

  advanceAxis(index: number, vertical: boolean): [number, number] | undefined {
    const { runtime, textPage, scratch } = this;
    if (!runtime.api.FPDFText_GetMatrix(textPage, index, scratch)) return;
    const view = runtime.view(scratch, 24);
    const x = vertical ? -view.getFloat32(8, true) : view.getFloat32(0, true);
    const y = vertical ? -view.getFloat32(12, true) : view.getFloat32(4, true);
    if (Number.isFinite(x) && Number.isFinite(y) && (x || y)) return [x, y];
  }

  objectText(object: PdfiumPaint, limit: number): string | undefined {
    const { runtime, textPage } = this;
    const size = runtime.api.FPDFTextObj_GetText(object.handle, textPage, runtime.nullPointer, 0);
    if (size < 2 || size % 2 || size > 2 * (limit + 1)) return;
    const pointer = runtime.alloc(size);
    try {
      if (runtime.api.FPDFTextObj_GetText(object.handle, textPage, pointer, size) === size) {
        return Buffer.from(runtime.mem.readBytes(pointer, size - 2)).toString('utf16le');
      }
    } finally { runtime.free(pointer); }
  }
}
