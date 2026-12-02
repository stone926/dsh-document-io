import type { Ptr } from '@embedpdf/engine-runtime';
import type { PdfDeclarationPage, PdfDeclarationPaint } from './pdf-native-declaration-source.js';
import type { PdfiumCharacter } from './pdfium-engine.js';
import type { PdfiumPaintVisitor } from './pdfium-engine-clip.js';
import { pdfiumBaseFont } from './pdfium-engine-font.js';
import { addPointer, type PdfiumRuntime } from './pdfium-engine-runtime.js';

export interface ObjectCharacter { character: PdfiumCharacter; index: number }
export interface PdfiumPaint {
  handle: Ptr;
  type: number;
  ordinal: number;
  path: number[];
  fullyVisible: boolean;
  glyphs: ObjectCharacter[];
}

const paintTypes = { text: 1, path: 2, image: 3, shading: 4, form: 5 };
const sourceType = (paint: PdfDeclarationPaint) => paintTypes[paint.kind];
const structural = (type: number) => type === paintTypes.text || type === paintTypes.form;

export class PdfiumDeclarationObjects implements PdfiumPaintVisitor {
  readonly needsBounds: boolean;
  readonly shows: (PdfiumPaint | undefined)[] = [];
  readonly paintHolders = new Map<string, PdfiumPaint[]>();
  private readonly holders = new Map<Ptr, PdfiumPaint[]>();
  private readonly byHandle = new Map<Ptr, PdfiumPaint | undefined>();

  constructor(readonly runtime: PdfiumRuntime, readonly textPage: Ptr, readonly scratch: Ptr, readonly source: PdfDeclarationPage) {
    this.needsBounds = source.actualText.length > 0;
  }

  object(holder: Ptr, index: number, handle: Ptr, type: number, fullyVisible: boolean) {
    let paints = this.holders.get(holder);
    if (!paints) this.holders.set(holder, paints = []);
    const record: PdfiumPaint = { handle, ordinal: index + 1, type, fullyVisible, path: [], glyphs: [] };
    paints.push(record);
    this.byHandle.set(handle, this.byHandle.has(handle) ? undefined : record);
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
            if (name !== declared && name !== declared.replace(/^[A-Z]{6}\+/, '')) continue;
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
