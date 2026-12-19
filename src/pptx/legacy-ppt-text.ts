import { hash } from 'node:crypto';
import type { CfbStream } from '../cfb/cfb-file.js';
import { GDI_CHARSET_SYMBOL } from '../font/font-charset.js';
import { createFontPuaResolver, FONT_PUA_MAX_BYTES } from '../font/font-pua.js';
import { readPptTextRuns, type PptTextRunEvidence } from './legacy-ppt-text-style.js';
import type { PptChildren, PptLiveSlideReader, PptRecord, PptRecordRange, SlideIdentity } from './legacy-ppt.js';
import { pptEmbeddedOpenType } from './pptx-fonts.js';
import { canonicalSymbolFont, decodeSymbol, isPuaCode, symbolMarker, type EmbeddedSymbolSource } from '../font/symbol-maps.js';

const MAX_BODY_BYTES = 1024 * 1024;
const MAX_EVIDENCE_BYTES = 32 * 1024 * 1024;
const MAX_BODIES = 32_000;
const MAX_RUNS = 128_000;
const MAX_SLIDES = 32_000;
const MAX_AUDIT_FINDINGS = 4096;
const RT_ENVIRONMENT = 0x03f2;
const RT_FONT_COLLECTION = 0x07d5;
const RT_FONT_ENTITY = 0x0fb7;
const RT_FONT_EMBED = 0x0fb8;
const RT_DRAWING = 0x040c;
const RT_ROUNDTRIP_SHAPE_ID = 0x041f;
const RT_OUTLINE_TEXT_REF = 0x0f9e;
const RT_TEXT_HEADER = 0x0f9f;
const RT_TEXT_CHARS = 0x0fa0;
const RT_TEXT_STYLE = 0x0fa1;
const RT_TEXT_BYTES = 0x0fa8;
const ART_DRAWING = 0xf002;
const ART_GROUP = 0xf003;
const ART_SHAPE = 0xf004;
const ART_FSPGR = 0xf009;
const ART_SHAPE_PROPERTIES = 0xf00a;
const ART_CLIENT_TEXTBOX = 0xf00d;
const ART_CHILD_ANCHOR = 0xf00f;
const ART_CLIENT_ANCHOR = 0xf010;
const ART_CLIENT_DATA = 0xf011;
const UTF16 = new TextDecoder('utf-16le', { fatal: true, ignoreBOM: true });

export interface PptSourceByteRange { offset: number; bytes: number }
type RecordRange = PptSourceByteRange;
export type PptBounds = readonly [left: number, top: number, right: number, bottom: number];
export interface PptFontEvidence {
  index: number;
  name: string;
  charset: number;
  record: RecordRange;
  embeddedFaces?: Partial<Record<number, RecordRange | null>>;
}
const embeddedPrograms = new WeakMap<PptFontEvidence, Map<number, EmbeddedSymbolSource>>();
interface ShapeEvidence {
  id: number;
  record: RecordRange;
  roundTripId?: number;
  outlineRef?: RecordRange;
  anchor?: { bounds: PptBounds; record: RecordRange };
}
export interface PptTextBodyEvidence {
  text: string;
  textType: number;
  storage: 'TextCharsAtom' | 'TextBytesAtom';
  record: RecordRange;
  style?: RecordRange;
  runs?: PptTextRunEvidence[];
  paragraphs?: import('./legacy-ppt-text-style.js').PptParagraph[];
  outlineIndex?: number;
  slideNumber?: true;
  shape?: ShapeEvidence;
}
export interface PptSlideTextEvidence extends SlideIdentity {
  record: RecordRange;
  bodies: PptTextBodyEvidence[];
}
export interface PptTextEvidence {
  stream: 'PowerPoint Document';
  document: RecordRange;
  sourceSha256: string;
  status: 'complete' | 'partial';
  issues: string[];
  liveSlideCount: number;
  fonts: PptFontEvidence[];
  slides: PptSlideTextEvidence[];
}

export function originalPptTextBytes(body: PptTextBodyEvidence, start: number, end: number): RecordRange {
  const unit = body.storage === 'TextCharsAtom' ? 2 : 1;
  return { offset: body.record.offset + 8 + start * unit, bytes: (end - start) * unit };
}

export function originalPptSymbolFont(
  run: PptTextRunEvidence, fonts: ReadonlyMap<number, PptFontEvidence>,
): PptFontEvidence | undefined {
  const refs = run.fonts;
  if (refs.symbolFontRef !== undefined) {
    return fonts.get(refs.symbolFontRef);
  }
  const direct = [refs.fontRef, refs.ansiFontRef].filter((index): index is number => index !== undefined);
  const candidates = direct.map(index => fonts.get(index));
  const font = candidates[0];
  const canonical = canonicalSymbolFont(font?.name);
  if (font && canonical && candidates.every(candidate => candidate?.charset === GDI_CHARSET_SYMBOL &&
    canonicalSymbolFont(candidate.name) === canonical)) return font;
}

export function decodeOriginalPptSymbol(font: PptFontEvidence, run: PptTextRunEvidence, hex: string): ReturnType<typeof decodeSymbol> {
  if (!font.embeddedFaces) return decodeSymbol(font.name, hex);
  const face = run.fontFace;
  const program = face === undefined ? undefined : embeddedPrograms.get(font)?.get(face);
  if (program) return decodeSymbol(font.name, hex, program);
  return [undefined, { font: font.name, sourceCode: hex, fontFace: face,
    embeddedFontStatus: face === undefined ? 'ambiguous-face' : 'font-unavailable',
    ...(face !== undefined && { fontRecord: font.embeddedFaces[face] }) }];
}

export function summarizeOriginalPptTextEvidence(evidence: PptTextEvidence) {
  const { slides, fonts, stream, document, sourceSha256, status, issues, liveSlideCount } = evidence;
  const byIndex = new Map(fonts.map(font => [font.index, font]));
  const findings = [];
  let findingCount = 0, textBodyCount = 0, explicitStyleBodyCount = 0;
  for (const slide of slides) {
    for (const body of slide.bodies) {
      textBodyCount++;
      if (body.runs) explicitStyleBodyCount++;
      const runs = body.runs ?? [];
      let offset = 0, runIndex = 0;
      let candidate = runs[runIndex];
      let font = candidate && originalPptSymbolFont(candidate, byIndex);
      for (const scalar of body.text) {
        const at = offset;
        offset += scalar.length;
        const code = scalar.codePointAt(0)!;
        while (candidate && candidate.end <= at) {
          candidate = runs[++runIndex];
          font = candidate && originalPptSymbolFont(candidate, byIndex);
        }
        const run = candidate && at >= candidate.start && offset <= candidate.end ? candidate : undefined;
        const activeFont = run && font;
        if (!isPuaCode(code)) continue;
        findingCount++;
        if (findings.length >= MAX_AUDIT_FINDINGS) continue;
        const codePoint = symbolMarker(code).slice(1, -1);
        const [decoded, mapping] = activeFont && run ? decodeOriginalPptSymbol(activeFont, run, codePoint.slice(2)) : [];
        findings.push({
          slide: slide.order, slideId: slide.slideId, persistId: slide.persistId,
          ...(body.shape && { shape: body.shape }), ...(body.outlineIndex !== undefined && { outlineIndex: body.outlineIndex }),
          storage: body.storage, record: body.record, ...(body.style && { style: body.style }),
          start: at, end: offset, sourceBytes: originalPptTextBytes(body, at, offset),
          codePoint, ...(run && { run }), ...(activeFont && { fontIndex: activeFont.index }),
          ...(decoded && { decoded }), ...(mapping && { mapping }),
        });
      }
    }
  }
  return {
    stream, document, sourceSha256, status, issues, liveSlideCount, fonts,
    inspectedSlideCount: slides.length, textBodyCount, explicitStyleBodyCount,
    findingCount, omittedFindingCount: findingCount - findings.length, findings,
  };
}

export function pptSourceRange(atom: PptRecord): RecordRange {
  return { offset: atom.body - 8, bytes: atom.end - atom.body + 8 };
}

export function pptSingletonRecord(records: Iterable<PptRecord>, kind: number): PptRecord | null | undefined {
  let selected: PptRecord | undefined;
  for (const atom of records) {
    if (atom.kind !== kind) continue;
    if (selected) return null;
    selected = atom;
  }
  return selected;
}

export function fixedPptAtom(atom: PptRecord, bytes: number, version = 0): boolean {
  return (atom.flags & 0xf) === version && atom.end - atom.body === bytes;
}

export interface PptGroupTransform {
  group: PptBounds;
  outer: PptBounds;
}

export interface PptDrawingShapeEntry {
  shape: PptRecord;
  groupOffset?: number;
  parentGroupOffset?: number;
  transform?: PptGroupTransform | null;
}

function mapChildBounds(child: PptBounds, transform: PptGroupTransform): PptBounds | undefined {
  const [gx0, gy0, gx1, gy1] = transform.group;
  const [px0, py0, px1, py1] = transform.outer;
  const gw = gx1 - gx0, gh = gy1 - gy0;
  if (gw <= 0 || gh <= 0 || px1 <= px0 || py1 <= py0) return;
  const mapX = (x: number) => px0 + ((x - gx0) / gw) * (px1 - px0);
  const mapY = (y: number) => py0 + ((y - gy0) / gh) * (py1 - py0);
  const left = mapX(child[0]), top = mapY(child[1]), right = mapX(child[2]), bottom = mapY(child[3]);
  if ([left, top, right, bottom].every(Number.isFinite) && left < right && top < bottom) {
    return [left, top, right, bottom];
  }
}

function readClientAnchorBounds(stream: CfbStream, shape: PptRecord, children: PptChildren): ShapeEvidence['anchor'] {
  const atom = pptSingletonRecord(children(shape), ART_CLIENT_ANCHOR);
  if (!atom || atom.flags) return;
  if (fixedPptAtom(atom, 8)) {
    const rect = stream.read(atom.body, 8);
    const top = rect.readInt16LE(0), left = rect.readInt16LE(2);
    const right = rect.readInt16LE(4), bottom = rect.readInt16LE(6);
    if (left < right && top < bottom) return { bounds: [left, top, right, bottom], record: pptSourceRange(atom) };
    return;
  }
  if (fixedPptAtom(atom, 16)) {
    const rect = stream.read(atom.body, 16);
    const top = rect.readInt32LE(0), left = rect.readInt32LE(4);
    const right = rect.readInt32LE(8), bottom = rect.readInt32LE(12);
    if (left < right && top < bottom) return { bounds: [left, top, right, bottom], record: pptSourceRange(atom) };
  }
}

function readChildAnchorBounds(
  stream: CfbStream, shape: PptRecord, children: PptChildren, transform: PptGroupTransform,
): ShapeEvidence['anchor'] {
  const atom = pptSingletonRecord(children(shape), ART_CHILD_ANCHOR);
  if (!atom || atom.flags || !fixedPptAtom(atom, 16)) return;
  const rect = stream.read(atom.body, 16);
  const left = rect.readInt32LE(0), top = rect.readInt32LE(4);
  const right = rect.readInt32LE(8), bottom = rect.readInt32LE(12);
  if (left >= right || top >= bottom) return;
  const mapped = mapChildBounds([left, top, right, bottom], transform);
  if (mapped) return { bounds: mapped, record: pptSourceRange(atom) };
}

export function pptSmallShapeAnchor(
  stream: CfbStream, shape: PptRecord, children: PptChildren, flags: number,
  transform?: PptGroupTransform | null,
): ShapeEvidence['anchor'] {
  if (!(flags & 0x200) || (flags & 0xcd)) return;
  if (flags & 0x02) {
    if (!transform) return;
    return readChildAnchorBounds(stream, shape, children, transform);
  }
  return readClientAnchorBounds(stream, shape, children);
}

function groupTransform(
  stream: CfbStream, group: PptRecord, children: PptChildren, parent?: PptGroupTransform | null,
): PptGroupTransform | null | undefined {
  let header: PptRecord | undefined;
  for (const atom of children(group)) {
    if (atom.flags === 0xf && atom.kind === ART_SHAPE) {
      header = atom;
      break;
    }
  }
  if (!header) return null;
  const fsp = pptSingletonRecord(children(header), ART_SHAPE_PROPERTIES);
  if (!fsp || !fixedPptAtom(fsp, 8, 2)) return null;
  const flags = stream.read(fsp.body + 4, 4).readUInt32LE(0);
  if (flags & 0x04) return undefined;
  if (!(flags & 0x01) || (flags & 0xc8) || parent === null) return null;
  const fspgr = pptSingletonRecord(children(header), ART_FSPGR);
  if (!fspgr || !fixedPptAtom(fspgr, 16, 1)) return null;
  const raw = stream.read(fspgr.body, 16);
  const gx0 = raw.readInt32LE(0), gy0 = raw.readInt32LE(4);
  const gx1 = raw.readInt32LE(8), gy1 = raw.readInt32LE(12);
  if (gx0 >= gx1 || gy0 >= gy1) return null;
  const outer = (flags & 0x02)
    ? (parent ? readChildAnchorBounds(stream, header, children, parent)?.bounds : undefined)
    : readClientAnchorBounds(stream, header, children)?.bounds;
  return outer ? { group: [gx0, gy0, gx1, gy1], outer } : null;
}

export function* pptDrawingShapeEntries(
  stream: CfbStream, drawing: PptRecord, children: PptChildren, truncated: () => void,
  depth = 0, transform?: PptGroupTransform | null, parentGroupOffset?: number,
): Generator<PptDrawingShapeEntry> {
  if (depth > 256) {
    truncated();
    return;
  }
  for (const atom of children(drawing)) {
    if (atom.flags !== 0xf) continue;
    if (atom.kind === ART_SHAPE) yield { shape: atom, transform, groupOffset: drawing.body - 8, parentGroupOffset };
    if (atom.kind === ART_GROUP) {
      const next = groupTransform(stream, atom, children, transform);
      yield* pptDrawingShapeEntries(stream, atom, children, truncated, depth + 1, next, drawing.body - 8);
    }
  }
}

export function* pptDrawingShapes(drawing: PptRecord, children: PptChildren, truncated: () => void, depth = 0): Generator<PptRecord> {
  if (depth > 256) {
    truncated();
    return;
  }
  for (const atom of children(drawing)) {
    if (atom.flags !== 0xf) continue;
    if (atom.kind === ART_SHAPE) yield atom;
    if (atom.kind === ART_GROUP) yield* pptDrawingShapes(atom, children, truncated, depth + 1);
  }
}

export function pptSlideDrawing(slide: PptRecord, children: PptChildren): PptRecord | undefined {
  const drawing = pptSingletonRecord(children(slide), RT_DRAWING);
  const container = drawing?.flags === 0xf ? pptSingletonRecord(children(drawing), ART_DRAWING) : undefined;
  if (container?.flags === 0xf) return container;
}

interface TextAtoms { slideNumber?: true; header: PptRecord; chars?: PptRecord; style?: PptRecord; invalid?: boolean }

function* textBodies(records: Iterable<PptRecord>): Generator<TextAtoms> {
  let body: TextAtoms | undefined;
  let endedPrefix = false;
  for (const atom of records) {
    if (atom.kind === RT_TEXT_HEADER) {
      if (body) yield body;
      body = { header: atom };
      endedPrefix = false;
    } else if (body) {
      if (atom.kind === RT_TEXT_CHARS || atom.kind === RT_TEXT_BYTES) {
        if (body.chars || body.style || endedPrefix) body.invalid = true;
        body.chars = atom;
      } else if (atom.kind === RT_TEXT_STYLE) {
        if (body.style || endedPrefix) body.invalid = true;
        body.style = atom;
      } else {
        if (atom.kind === 0xfd8 && fixedPptAtom(atom, 4)) body.slideNumber = true;
        endedPrefix = true;
      }
    }
  }
  if (body) yield body;
}

export class PptTextEvidenceReader implements PptLiveSlideReader {
  readonly fonts: PptFontEvidence[] = [];
  readonly slides: PptSlideTextEvidence[] = [];
  readonly issues = new Set<string>();
  documentRecord?: RecordRange;
  private bytes = 0;
  private bodies = 0;
  private runs = 0;
  private fontBytes = 0;
  private readonly wanted?: ReadonlySet<number>;

  constructor(private readonly stream: CfbStream, pages?: readonly number[]) {
    if (pages !== undefined) this.wanted = new Set(pages);
  }

  document(document: PptRecord, children: PptChildren): void {
    this.documentRecord = pptSourceRange(document);
    const environment = pptSingletonRecord(children(document), RT_ENVIRONMENT);
    if (!environment || environment.flags !== 0xf) {
      this.issues.add('font-environment-unavailable');
      return;
    }
    const collection = pptSingletonRecord(children(environment), RT_FONT_COLLECTION);
    if (!collection || collection.flags !== 0xf) {
      this.issues.add('font-table-unavailable');
      return;
    }
    let index = 0;
    let currentFont: PptFontEvidence | undefined;
    for (const atom of children(collection)) {
      if (atom.kind === RT_FONT_ENTITY) {
        const font = this.font(atom, index++);
        if (font) {
          this.fonts.push(font);
          currentFont = font;
        }
        else {
          this.issues.add('invalid-font-entry');
          this.fonts.length = 0;
          break;
        }
      } else if (atom.kind === RT_FONT_EMBED && currentFont) {
        this.fontProgram(atom, currentFont);
      } else {
        this.issues.add('invalid-font-table');
        this.fonts.length = 0;
        break;
      }
    }
  }

  private fontProgram(atom: PptRecord, font: PptFontEvidence): void {
    const face = atom.flags >>> 4;
    const faces = font.embeddedFaces ??= {};
    const programs = embeddedPrograms.get(font) ?? new Map<number, EmbeddedSymbolSource>();
    embeddedPrograms.set(font, programs);
    if (faces[face] !== undefined) {
      faces[face] = null;
      programs.delete(face);
      return;
    }
    const record = faces[face] = pptSourceRange(atom);
    const size = atom.end - atom.body;
    if ((atom.flags & 0xf) !== 0 || face > 3 || size > FONT_PUA_MAX_BYTES || this.fontBytes + size > MAX_EVIDENCE_BYTES) return;
    this.fontBytes += size;
    const bytes = this.stream.read(atom.body, size), program = pptEmbeddedOpenType(bytes);
    const resolver = program && createFontPuaResolver(program);
    if (resolver) programs.set(face, { resolver, fontFace: face, fontRecord: record, embeddedFontSha256: hash('sha256', bytes) });
  }

  private font(atom: PptRecord, index: number): PptFontEvidence | undefined {
    if (index > 128 || !fixedPptAtom(atom, 68) || atom.flags >>> 4 !== index) return;
    const bytes = this.stream.read(atom.body, 68);
    let end = 0;
    while (end < 64 && bytes.readUInt16LE(end)) end += 2;
    if (!end || end === 64) return;
    try {
      const name = UTF16.decode(bytes.subarray(0, end));
      return { index, name, charset: bytes[64]!, record: pptSourceRange(atom) };
    } catch { return; }
  }

  private payload(atom: PptRecord): Buffer | undefined {
    const length = atom.end - atom.body;
    if (length > MAX_BODY_BYTES || length > MAX_EVIDENCE_BYTES - this.bytes) {
      this.issues.add('text-byte-budget');
      return;
    }
    this.bytes += length;
    return this.stream.read(atom.body, length);
  }

  private body(atoms: TextAtoms, outlineIndex?: number): PptTextBodyEvidence | undefined {
    const { header, chars, style } = atoms;
    if (!fixedPptAtom(header, 4) || header.flags >>> 4 > (outlineIndex === undefined ? 0 : 7) ||
      atoms.invalid || chars && (chars.flags || chars.kind === RT_TEXT_CHARS && (chars.end - chars.body) % 2)) {
      this.issues.add('invalid-text-body');
      return;
    }
    if (!chars) return;
    if (++this.bodies > MAX_BODIES) {
      this.issues.add('text-body-budget');
      return;
    }
    const bytes = this.payload(chars);
    if (!bytes) return;
    const unicode = chars.kind === RT_TEXT_CHARS;
    let text: string;
    try {
      text = unicode ? UTF16.decode(bytes) : bytes.toString('latin1');
      if (text.includes('\0')) throw new Error();
    } catch {
      this.issues.add('invalid-text-code-units');
      return;
    }
    const result: PptTextBodyEvidence = {
      text, ...(atoms.slideNumber && { slideNumber: true }), textType: this.stream.read(header.body, 4).readUInt32LE(), record: pptSourceRange(chars),
      storage: unicode ? 'TextCharsAtom' : 'TextBytesAtom', ...(outlineIndex !== undefined && { outlineIndex }),
    };
    if (style) {
      result.style = pptSourceRange(style);
      const data = !style.flags ? this.payload(style) : undefined;
      const paragraphs: NonNullable<PptTextBodyEvidence['paragraphs']> = [];
      const runs = data && readPptTextRuns(data, text.length, style.body, () => ++this.runs <= MAX_RUNS, paragraphs);
      if (runs) { result.runs = runs; result.paragraphs = paragraphs; }
      else this.issues.add(this.runs > MAX_RUNS ? 'text-run-budget' : 'unverified-style-runs');
    }
    return result;
  }

  private shape(shape: PptRecord, children: PptChildren, transform?: PptGroupTransform | null): ShapeEvidence | undefined {
    const fsp = pptSingletonRecord(children(shape), ART_SHAPE_PROPERTIES);
    if (!fsp || !fixedPptAtom(fsp, 8, 2)) return;
    const properties = this.stream.read(fsp.body, 8);
    const id = properties.readUInt32LE(0);
    const flags = properties.readUInt32LE(4);
    if (!id || flags & 8) return;
    const data = pptSingletonRecord(children(shape), ART_CLIENT_DATA);
    const candidate = data?.flags === 0xf ? pptSingletonRecord(children(data), RT_ROUNDTRIP_SHAPE_ID) : undefined;
    const roundTripId = candidate && !candidate.flags && fixedPptAtom(candidate, 4) ?
      this.stream.read(candidate.body, 4).readUInt32LE() : undefined;
    const anchor = pptSmallShapeAnchor(this.stream, shape, children, flags, transform);
    return { id, record: pptSourceRange(shape), ...(roundTripId && { roundTripId }), ...(anchor && { anchor }) };
  }

  slide(identity: SlideIdentity, slide: PptRecord, outline: PptRecordRange, children: PptChildren): void {
    if (this.wanted && !this.wanted.has(identity.order)) return;
    if (this.slides.length >= MAX_SLIDES) {
      this.issues.add('slide-budget');
      return;
    }
    const headings: (PptTextBodyEvidence | undefined)[] = [];
    const bodies: PptTextBodyEvidence[] = [];
    for (const atoms of textBodies(children(outline))) {
      if (headings.length === 8) {
        this.issues.add('invalid-outline');
        headings.length = 0;
        break;
      }
      const body = this.body(atoms, headings.length);
      headings.push(body);
      if (body) bodies.push(body);
    }
    this.slides.push({ ...identity, record: pptSourceRange(slide), bodies });
    const container = pptSlideDrawing(slide, children);
    if (!container) {
      this.issues.add('slide-drawing-unavailable');
      return;
    }
    const ids = new Set<number>(), ambiguous = new Set<number>(), outlines = new Set<number>();
    for (const { shape: record, transform } of pptDrawingShapeEntries(this.stream, container, children, () => this.issues.add('drawing-depth-budget'))) {
      const shape = this.shape(record, children, transform);
      if (shape) {
        if (ids.has(shape.id)) ambiguous.add(shape.id);
        ids.add(shape.id);
      }
      const textbox = pptSingletonRecord(children(record), ART_CLIENT_TEXTBOX);
      if (textbox === undefined) continue;
      if (!textbox || textbox.flags !== 0xf) {
        this.issues.add('invalid-textbox');
        continue;
      }
      const ref = pptSingletonRecord(children(textbox), RT_OUTLINE_TEXT_REF);
      const entries = textBodies(children(textbox));
      const first = entries.next().value as TextAtoms | undefined;
      if (ref !== undefined) {
        if (!ref || ref.flags || !fixedPptAtom(ref, 4) || first) {
          this.issues.add('invalid-outline-reference');
          continue;
        }
        const index = this.stream.read(ref.body, 4).readInt32LE();
        if (index < 0 || index >= headings.length) {
          this.issues.add('invalid-outline-reference');
          continue;
        }
        const heading = headings[index];
        if (heading) {
          if (outlines.has(index)) {
            heading.shape = undefined;
            this.issues.add('ambiguous-outline-reference');
          } else if (shape) heading.shape = { ...shape, outlineRef: pptSourceRange(ref) };
          outlines.add(index);
        }
      } else if (first) {
        if (!entries.next().done) {
          this.issues.add('invalid-textbox');
          continue;
        }
        const body = this.body(first);
        if (body) {
          if (shape) body.shape = shape;
          bodies.push(body);
        }
      }
    }
    if (ambiguous.size) {
      this.issues.add('ambiguous-shape-id');
      for (const body of bodies) if (body.shape && ambiguous.has(body.shape.id)) body.shape = undefined;
    }
  }
}
