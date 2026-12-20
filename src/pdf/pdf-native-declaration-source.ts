import { PDFArray, PDFDict, PDFNull, PDFRawStream, PDFRef, type PDFContext } from './pdf-native-declaration-library.js';
import { PdfContentLexer, unusablePdfSource } from './pdf-native-declaration-lex.js';
import type { PdfByteString, PdfContentToken } from './pdf-native-declaration-lex.js';
import { decodedDeclarationStream, decodePdfActualText, maxDecodedPage, PdfDeclarationFonts,
  pdfInteger, pdfName, preservePdfSourceFailure, readObject, readPdfActualText, resolveObject } from './pdf-native-declaration-objects.js';
import type { PdfDeclarationFont } from './pdf-native-declaration-objects.js';
import { parsePdfDeclarationObjects } from './pdf-native-declaration-xref.js';
import { indexPdfStructureText } from './pdf-native-declaration-structure.js';
import { readPdfStructure } from './pdf-native-structure.js';
import type { PdfNativeConfig } from './pdf-native-policy.js';
import type { PdfStructure } from './pdf-structure.js';
import { PdfRasterMasks, type PdfRasterMask } from './pdf-native-raster-mask.js';

export type { PdfDeclarationFont } from './pdf-native-declaration-objects.js';

interface PdfStreamLocation { streamId: string; invocation: string; offset: number }
type ShowOperator = 'Tj' | 'TJ' | "'" | '"';

export interface PdfDeclarationShow extends PdfStreamLocation {
  index: number;
  operator: ShowOperator;
  operatorEnd: number;
  conditional?: boolean;
  fontName?: string;
  font?: PdfDeclarationFont;
  strings: (PdfByteString & { streamId?: string })[];
}

export type PdfDeclarationPaint = { kind: 'text'; showIndex: number }
  | { kind: 'form'; childInvocation: string }
  | { kind: 'image'; mask?: PdfRasterMask & { objectId: string; location: PdfStreamLocation } }
  | { kind: 'path' | 'shading' };

interface PaintRange { invocation: string; start: number; end: number }
interface ShowRange { showStart: number; showEnd: number; nonTextPaint: boolean; ambiguous: boolean }
interface MarkedContentId { id: number; streamId: string; invocation: string }

export interface PdfActualTextSpan extends ShowRange {
  kind: 'marked-content' | 'structure-tree';
  location: PdfStreamLocation | { structureId: string };
  text: string;
  paintRange?: PaintRange;
  mcids?: MarkedContentId[];
}

export interface PdfMarkedContentRange extends ShowRange {
  location: PdfStreamLocation;
  owner: string;
  mcid?: number;
  paintRange: PaintRange;
}

export interface PdfDeclarationPage {
  pageId: string;
  rootInvocation: string;
  holders: Map<string, PdfDeclarationPaint[]>;
  shows: PdfDeclarationShow[];
  actualText: PdfActualTextSpan[];
  hasRasterMasks?: true;
  unboundStructureActualText?: number;
  structureInspectionUnavailable?: true;
}

export interface PdfImageSources { streams: Set<PDFRawStream>; hasInline?: true }

export interface PdfDeclarationSource {
  structure(config: PdfNativeConfig, attachments?: PDFRawStream[]): PdfStructure | undefined;
  pageCount: number;
  readPage(pageNumber: number, images?: PdfImageSources): PdfDeclarationPage | undefined;
}

interface Resources { id: string; dictionary?: PDFDict }
interface SourcePage { id: string; dictionary: PDFDict; resources: Resources }
interface Stream { id: string; data: PDFRawStream }
interface FontSelection { fontName?: string; font?: PdfDeclarationFont }
interface LocatedOperand { token: PdfContentToken; streamId: string }
interface MarkProperties { actual?: { text: string; invalid: boolean }; mcid?: number; conditional: boolean }
interface ActiveMark extends MarkProperties {
  location: PdfStreamLocation;
  showStart: number;
  paintStart: number;
  nonTextStart: number;
  ambiguous: boolean;
  artifact: boolean;
}

const pathStart = new Set(['m', 'l', 'c', 'v', 'y', 'h', 're']);
const pathPaint = new Set(['S', 's', 'f', 'F', 'f*', 'B', 'B*', 'b', 'b*']);
const otherOperators = new Set(('cm w J j M d ri i Tc Tw Tz TL Tr Ts Td TD Tm T* CS cs SC SCN sc scn G g RG rg K k W W* MP DP').split(' '));
const showOperators = new Set<string>(['Tj', 'TJ', "'", '"']);
const maximumActualTextUnits = 4 * 1024 ** 2;

function sourcePages(catalog: PDFDict): SourcePage[] {
  const pages: SourcePage[] = [];
  const seen = new Set<PDFDict>();
  function walk(ref: unknown, inherited?: Resources, depth = 0): void {
    if (!(ref instanceof PDFRef) || depth > 256 || seen.size >= 1_000_000) unusablePdfSource();
    const node = catalog.context.lookup(ref);
    if (!(node instanceof PDFDict) || seen.has(node)) unusablePdfSource();
    seen.add(node);
    const id = ref.toString();
    const resources = readResources(node, id) ?? inherited ?? { id };
    const type = pdfName(resolveObject(node, 'Type'));
    if (type === 'Page') {
      pages.push({ id, dictionary: node, resources });
    } else {
      const children = resolveObject(node, 'Kids');
      if (type !== 'Pages' || !(children instanceof PDFArray)) unusablePdfSource();
      for (let i = 0; i < children.size(); i++) walk(children.get(i), resources, depth + 1);
    }
  }
  walk(readObject(catalog, 'Pages'));
  return pages;
}

function readResources(owner: PDFDict, id: string): Resources | undefined {
  const raw = readObject(owner, 'Resources');
  if (raw === undefined || raw === PDFNull) return;
  const dictionary = owner.context.lookup(raw);
  if (!(dictionary instanceof PDFDict)) unusablePdfSource();
  return { id: raw instanceof PDFRef ? raw.toString() : `${id}/Resources`, dictionary };
}

function pageStreams(page: SourcePage): Stream[] {
  const raw = readObject(page.dictionary, 'Contents');
  if (raw === undefined || raw === PDFNull) return [];
  const context = page.dictionary.context;
  const contents = context.lookup(raw);
  if (contents instanceof PDFRawStream) return [{ id: raw instanceof PDFRef ? raw.toString() : `${page.id}/Contents`, data: contents }];
  if (!(contents instanceof PDFArray)) unusablePdfSource();
  const streams: Stream[] = [];
  for (let i = 0; i < contents.size(); i++) {
    const ref = contents.get(i);
    const stream = context.lookup(ref);
    if (!(stream instanceof PDFRawStream)) unusablePdfSource();
    streams.push({ id: ref instanceof PDFRef ? ref.toString() : `${page.id}/Contents/${i}`, data: stream });
  }
  return streams;
}

export async function openPdfDeclarationSource(bytes: Uint8Array): Promise<PdfDeclarationSource | undefined> {
  return (await preparePdfDeclarations(bytes))?.();
}

// Only immutable cross-reference, page and structure indexes are shared.
// Font/CMap budgets and page scans are local to each extraction.
export async function preparePdfDeclarations(bytes: Uint8Array): Promise<(() => PdfDeclarationSource) | undefined> {
  try {
    const context = await parsePdfDeclarationObjects(bytes);
    const catalog = context.lookup(context.trailerInfo.Root);
    if (!(catalog instanceof PDFDict)) return;
    const pages = sourcePages(catalog);
    const structure = indexPdfStructureText(catalog, new Set(pages.map(page => page.id)));
    return () => {
      const fonts = new PdfDeclarationFonts();
      return {
        pageCount: pages.length,
        structure: (config, attachments) => readPdfStructure(catalog, pages, config, attachments),
        readPage(pageNumber, images) {
          const page = pages[pageNumber - 1];
          if (!page) return;
          try {
            return new DeclarationScan(page, fonts, images).read(structure);
          } catch (error) {
            preservePdfSourceFailure(error);
          }
        },
      };
    };
  } catch (error) {
    preservePdfSourceFailure(error);
  }
}

class DeclarationScan {
  private readonly holders = new Map<string, PdfDeclarationPaint[]>();
  private readonly shows: PdfDeclarationShow[] = [];
  private readonly actualText: PdfActualTextSpan[] = [];
  private readonly markedRanges: PdfMarkedContentRange[] = [];
  private readonly marks: ActiveMark[] = [];
  private readonly forms = new Set<PDFRawStream>();
  private readonly decoded = new WeakMap<PDFRawStream, Uint8Array>();
  private readonly rasterMasks = new PdfRasterMasks();
  private readonly namedProperties = new WeakMap<PDFDict, MarkProperties>();
  private readonly context: PDFContext;
  private remainingBytes = maxDecodedPage;
  private remainingOperators = 1_000_000;
  private remainingActualText = maximumActualTextUnits;
  private nonTextCount = 0;
  private conditionalDepth = 0;
  private hasRasterMasks = false;

  constructor(private readonly page: SourcePage, private readonly fonts: PdfDeclarationFonts,
    private readonly images?: PdfImageSources) {
    this.context = page.dictionary.context;
  }

  read(structure: ReturnType<typeof indexPdfStructureText>): PdfDeclarationPage {
    const pageId = this.page.id;
    const rootInvocation = `page:${pageId}`;
    this.scan(pageStreams(this.page), this.page.resources, rootInvocation, this.page.id);
    const { spans, unbound, unavailable } = structure(pageId, this.markedRanges);
    for (const span of spans) this.recordActualText(span);
    return { pageId, rootInvocation, holders: this.holders, shows: this.shows, actualText: this.actualText,
      ...(this.hasRasterMasks && { hasRasterMasks: true }),
      ...(unbound && { unboundStructureActualText: unbound }), ...(unavailable && { structureInspectionUnavailable: unavailable }) };
  }

  private scan(streams: Stream[], resources: Resources, invocation: string, owner: string, inheritedFont?: FontSelection): void {
    const paints: PdfDeclarationPaint[] = [];
    this.holders.set(invocation, paints);
    const stack: (FontSelection | undefined)[] = [];
    const markBase = this.marks.length;
    let font = inheritedFont, path = false, inText = false, compatibility = 0;
    let operands: LocatedOperand[] = [];
    for (const stream of streams) {
      let bytes = this.decoded.get(stream.data);
      if (!bytes) {
        bytes = decodedDeclarationStream(stream.data, this.remainingBytes);
        this.decoded.set(stream.data, bytes);
      }
      this.remainingBytes -= bytes.length;
      if (this.remainingBytes < 0) unusablePdfSource();
      const lexer = new PdfContentLexer(bytes);
      for (;;) {
        lexer.skipSpace();
        const offset = lexer.position;
        const token = lexer.read();
        if (!token) break;
        if (token.kind !== 'operator') {
          operands.push({ token, streamId: stream.id });
          if (operands.length > 1024) unusablePdfSource();
          continue;
        }
        if (--this.remainingOperators < 0) unusablePdfSource();
        const op = token.value;
        const args = operands;
        operands = [];
        const location = { streamId: stream.id, invocation, offset };
        switch (op) {
          case 'q':
            if (stack.length >= 1024) unusablePdfSource();
            stack.push(font);
            break;
          case 'Q':
            if (!stack.length) unusablePdfSource();
            font = stack.pop();
            break;
          case 'BT':
            if (inText) unusablePdfSource();
            inText = true;
            break;
          case 'ET':
            if (!inText) unusablePdfSource();
            inText = false;
            break;
          case 'Tf': {
            const name = args[0]?.token;
            if (args.length !== 2 || name?.kind !== 'name' || args[1]?.token.kind !== 'number') unusablePdfSource();
            font = this.font(resources, name.value);
            break;
          }
          case 'gs':
            font = this.graphicsFont(resources, args) ?? font;
            break;
          case 'Do':
            this.xObject(resources, invocation, location, paints, args, font);
            break;
          case 'BDC':
          case 'BMC':
            this.beginMark(op, resources, args, location, paints.length);
            break;
          case 'EMC':
            if (args.length || this.marks.length === markBase) unusablePdfSource();
            this.endMark(owner, paints.length);
            break;
          case 'BI':
            if (args.length) unusablePdfSource();
            lexer.skipInlineImage();
            if (this.images) this.images.hasInline = true;
            this.paint(paints, 'image');
            break;
          case 'sh':
            this.paint(paints, 'shading');
            break;
          case 'BX':
            compatibility++;
            break;
          case 'EX':
            if (!compatibility--) unusablePdfSource();
            break;
          case 'n':
            path = false;
            break;
          default:
            if (showOperators.has(op)) {
              if (!inText) unusablePdfSource();
              this.show(op as ShowOperator, args, font, location, lexer.position, paints);
            } else if (pathStart.has(op)) {
              path = true;
            } else if (pathPaint.has(op)) {
              if (path) this.paint(paints, 'path');
              path = false;
            } else if (!otherOperators.has(op) && !compatibility) {
              unusablePdfSource();
            }
        }
      }
    }
    if (operands.length || inText || this.marks.length !== markBase || compatibility) unusablePdfSource();
  }

  private font(resources: Resources, fontName: string): FontSelection {
    const fonts = resources.dictionary && resolveObject(resources.dictionary, 'Font');
    const raw = fonts instanceof PDFDict ? readObject(fonts, fontName) : undefined;
    return { fontName, font: this.fonts.read(this.context, raw, `${resources.id}/Font/${fontName}`) };
  }

  private graphicsFont(resources: Resources, args: LocatedOperand[]): FontSelection | undefined {
    const name = args[0]?.token;
    if (args.length !== 1 || name?.kind !== 'name') unusablePdfSource();
    const states = resources.dictionary && resolveObject(resources.dictionary, 'ExtGState');
    const state = states instanceof PDFDict && resolveObject(states, name.value);
    if (!(state instanceof PDFDict)) unusablePdfSource();
    const raw = readObject(state, 'Font');
    if (raw === undefined || raw === PDFNull) return;
    const setting = this.context.lookup(raw);
    if (!(setting instanceof PDFArray) || setting.size() !== 2) unusablePdfSource();
    return { font: this.fonts.read(this.context, setting.get(0), `${resources.id}/ExtGState/${name.value}/Font/0`) };
  }

  private xObject(resources: Resources, parent: string, location: PdfStreamLocation, paints: PdfDeclarationPaint[],
    args: LocatedOperand[], font?: FontSelection): void {
    const name = args[0]?.token;
    if (args.length !== 1 || name?.kind !== 'name') unusablePdfSource();
    const objects = resources.dictionary && resolveObject(resources.dictionary, 'XObject');
    const raw = objects instanceof PDFDict ? readObject(objects, name.value) : undefined;
    const object = this.context.lookup(raw);
    if (!(object instanceof PDFRawStream)) unusablePdfSource();
    const subtype = pdfName(resolveObject(object.dict, 'Subtype'));
    const conditional = !!readObject(object.dict, 'OC');
    if (subtype === 'Image') {
      this.images?.streams.add(object);
      const mask = !conditional && !this.conditionalDepth && !this.marks.some(mark => mark.actual || mark.artifact)
        ? this.rasterMasks.read(object) : undefined;
      if (mask && raw instanceof PDFRef) {
        this.hasRasterMasks = true;
        this.nonTextCount++;
        paints.push({ kind: 'image', mask: { ...mask, objectId: raw.toString(), location } });
      } else this.paint(paints, 'image', conditional);
    } else if (subtype === 'Form') {
      if (this.forms.size >= 32 || this.forms.has(object) || readObject(object.dict, 'Ref')) unusablePdfSource();
      const childInvocation = `${parent}/${paints.length}`;
      const id = raw instanceof PDFRef ? raw.toString() : `${location.streamId}/Do/${location.offset}`;
      paints.push({ kind: 'form', childInvocation });
      this.forms.add(object);
      if (conditional) this.conditionalDepth++;
      this.noticeConditionalPaint();
      this.scan([{ id, data: object }], readResources(object.dict, id) ?? this.page.resources, childInvocation, id, font);
      if (conditional) this.conditionalDepth--;
      this.forms.delete(object);
    } else {
      unusablePdfSource();
    }
  }

  private show(operator: ShowOperator, args: LocatedOperand[], font: FontSelection | undefined,
    location: PdfStreamLocation, operatorEnd: number, paints: PdfDeclarationPaint[]): void {
    const token = args.at(-1)?.token;
    if (!token || args.length !== (operator === '"' ? 3 : 1) ||
        operator === '"' && (args[0]?.token.kind !== 'number' || args[1]?.token.kind !== 'number')) unusablePdfSource();
    const strings: PdfDeclarationShow['strings'] = [];
    const streamId = args.at(-1)!.streamId;
    const addString = (value: PdfByteString) => strings.push(streamId === location.streamId ? value : { ...value, streamId });
    if (operator === 'TJ') {
      if (token.kind !== 'array') unusablePdfSource();
      for (const entry of token.value) {
        if (entry.kind === 'string') addString(entry.value);
        else if (entry.kind !== 'number') unusablePdfSource();
      }
    } else {
      if (token.kind !== 'string') unusablePdfSource();
      addString(token.value);
    }
    if (!strings.some(string => string.bytes.length)) return;
    this.noticeConditionalPaint();
    const index = this.shows.length;
    paints.push({ kind: 'text', showIndex: index });
    this.shows.push({ ...location, index, operator, operatorEnd, ...font, strings, conditional: this.conditionalDepth > 0 || undefined });
  }

  private paint(objects: PdfDeclarationPaint[], kind: 'path' | 'image' | 'shading', conditional = false): void {
    this.noticeConditionalPaint(conditional);
    this.nonTextCount++;
    objects.push({ kind });
  }

  private noticeConditionalPaint(conditional = false): void {
    if (conditional || this.conditionalDepth > 0) {
      for (const mark of this.marks) mark.ambiguous = true;
    }
  }

  private beginMark(operator: 'BDC' | 'BMC', resources: Resources, args: LocatedOperand[],
    location: PdfStreamLocation, paintStart: number): void {
    const tag = args[0]?.token;
    if (tag?.kind !== 'name' || args.length !== (operator === 'BDC' ? 2 : 1) || this.marks.length >= 128) unusablePdfSource();
    const property = args[1]?.token;
    const data = this.markProperties(resources, property);
    const conditional = tag.value === 'OC' || data.conditional;
    let ambiguous = conditional || this.conditionalDepth > 0 || !!data.actual?.invalid;
    if (data.actual) {
      for (const parent of this.marks) {
        if (!parent.actual) continue;
        parent.ambiguous = true;
        ambiguous = true;
      }
    }
    this.marks.push({ ...data, conditional, artifact: tag.value === 'Artifact', location, showStart: this.shows.length, paintStart,
      nonTextStart: this.nonTextCount, ambiguous });
    if (conditional) this.conditionalDepth++;
  }

  private markProperties(resources: Resources, token: PdfContentToken | undefined): MarkProperties {
    if (token === undefined) return { conditional: false };
    if (token.kind === 'dictionary') {
      const raw = token.value.get('ActualText');
      const mcid = token.value.get('MCID');
      const text = raw?.kind === 'string' ? decodePdfActualText(raw.value.bytes) : undefined;
      return { actual: raw === undefined ? undefined : { text: text ?? '', invalid: text === undefined },
        mcid: mcid?.kind === 'number' && Number.isSafeInteger(mcid.value) && mcid.value >= 0 ? mcid.value : undefined,
        conditional: token.value.has('OC') };
    }
    if (token.kind !== 'name') unusablePdfSource();
    const properties = resources.dictionary && resolveObject(resources.dictionary, 'Properties');
    const dictionary = properties instanceof PDFDict && resolveObject(properties, token.value);
    if (!(dictionary instanceof PDFDict)) return { actual: { text: '', invalid: true }, conditional: true };
    const cached = this.namedProperties.get(dictionary);
    if (cached) return cached;
    const raw = readObject(dictionary, 'ActualText');
    const text = readPdfActualText(this.context.lookup(raw));
    const mcid = pdfInteger(resolveObject(dictionary, 'MCID'));
    const result = { actual: raw === undefined ? undefined : { text: text ?? '', invalid: text === undefined },
      mcid: mcid !== undefined && mcid >= 0 ? mcid : undefined,
      conditional: !!readObject(dictionary, 'OC') };
    this.namedProperties.set(dictionary, result);
    return result;
  }

  private endMark(owner: string, paintEnd: number): void {
    const mark = this.marks.pop()!;
    if (mark.conditional) this.conditionalDepth--;
    const range = { location: mark.location, showStart: mark.showStart, showEnd: this.shows.length,
      nonTextPaint: this.nonTextCount > mark.nonTextStart, ambiguous: mark.ambiguous,
      paintRange: { invocation: mark.location.invocation, start: mark.paintStart, end: paintEnd } };
    if (mark.mcid !== undefined) this.markedRanges.push({ ...range, owner, mcid: mark.mcid });
    if (mark.actual) {
      const mcids = mark.mcid === undefined ? undefined
        : [{ id: mark.mcid, streamId: mark.location.streamId, invocation: mark.location.invocation }];
      this.recordActualText({ ...range, kind: 'marked-content', text: mark.actual.text, mcids });
    }
  }

  private recordActualText(span: PdfActualTextSpan): void {
    this.remainingActualText -= span.text.length + 1;
    if (this.remainingActualText < 0) unusablePdfSource();
    this.actualText.push(span);
  }
}
