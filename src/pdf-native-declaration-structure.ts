import { PDFArray, PDFDict, PDFNull, PDFRawStream, PDFRef } from '@cantoo/pdf-lib';
import type { PDFContext, PDFObject } from '@cantoo/pdf-lib';
import { pdfInteger, pdfName, preservePdfSourceFailure, readObject, readPdfActualText, resolveObject } from './pdf-native-declaration-objects.js';
import { unusablePdfSource } from './pdf-native-declaration-lex.js';
import type { PdfActualTextSpan, PdfMarkedContentRange } from './pdf-native-declaration-source.js';

interface ContentItem { page?: string; pageRun: number; mcid?: number; stream?: string; streamOwner?: string }
interface StructureClaim { id: string; text: string; first: number; end: number }
interface StructureCoverage { spans: PdfActualTextSpan[]; unbound: number; unavailable?: true }
type RangeIndex = Map<string, PdfMarkedContentRange | null>;
const anchorKey = (id: string, mcid: number) => `${id}\0${mcid}`;

function indexAnchor(index: RangeIndex, key: string, range: PdfMarkedContentRange): void {
  index.set(key, index.has(key) ? null : range);
}

export function indexPdfStructureText(catalog: PDFDict, pages: Set<string>): (page: string, ranges: PdfMarkedContentRange[]) => StructureCoverage {
  const context = catalog.context;
  const rawRoot = readObject(catalog, 'StructTreeRoot');
  const root = context.lookup(rawRoot);
  const index = new StructureIndex(context, pages);
  try {
    if (root instanceof PDFDict) {
      index.walk(readObject(root, 'K'), undefined, rawRoot instanceof PDFRef ? rawRoot.toString() : 'StructTreeRoot');
    } else if (rawRoot !== undefined && root !== PDFNull) {
      index.unavailable = true;
    }
  } catch (error) {
    preservePdfSourceFailure(error);
    return () => ({ spans: [], unbound: 0, unavailable: true });
  }
  return (page, ranges) => {
    const { items, claims, unbound, unavailable } = index;
    const coverage: StructureCoverage = { spans: [], unbound: unbound.get(page) ?? 0, ...(unavailable && { unavailable }) };
    const pageClaims = claims.get(page);
    if (!pageClaims) return coverage;
    const byOwner: RangeIndex = new Map();
    const byStream: RangeIndex = new Map();
    for (const range of ranges) {
      if (range.mcid === undefined) continue;
      indexAnchor(byOwner, anchorKey(range.owner, range.mcid), range);
      indexAnchor(byStream, anchorKey(range.location.streamId, range.mcid), range);
    }
    let remaining = 1_000_000;
    for (const claim of pageClaims) {
      remaining -= claim.end - claim.first;
      if (remaining < 0) return { spans: [], unbound: (unbound.get(page) ?? 0) + pageClaims.length, unavailable: true };
      const anchors = findAnchors(items, claim, byOwner, byStream);
      if (!anchors) {
        coverage.unbound++;
        continue;
      }
      const [first, last] = [anchors[0]!, anchors.at(-1)!];
      coverage.spans.push({ kind: 'structure-tree', location: { structureId: claim.id }, text: claim.text,
        showStart: first.showStart, showEnd: last.showEnd, nonTextPaint: anchors.some(anchor => anchor.nonTextPaint),
        ambiguous: anchors.some(anchor => anchor.ambiguous),
        paintRange: { invocation: first.location.invocation, start: first.paintRange.start, end: last.paintRange.end },
        mcids: anchors.map(anchor => ({ id: anchor.mcid!, streamId: anchor.location.streamId, invocation: anchor.location.invocation })) });
    }
    return coverage;
  };
}

class StructureIndex {
  readonly claims = new Map<string, StructureClaim[]>();
  readonly items: ContentItem[] = [];
  readonly unbound = new Map<string, number>();
  unavailable?: true;
  private readonly seen = new Set<PDFDict | PDFArray>();
  private readonly texts = new WeakMap<PDFObject, string | undefined>();
  private remaining = 1_000_000;
  private remainingText = 16 * 1024 ** 2;

  constructor(private readonly context: PDFContext, private readonly pages: Set<string>) {}

  walk(raw: PDFObject | undefined, inheritedPage: string | undefined, path: string, depth = 0): void {
    if (depth > 96 || --this.remaining < 0) unusablePdfSource();
    const object = this.context.lookup(raw);
    const numeric = pdfInteger(object);
    if (numeric !== undefined) return this.addItem(inheritedPage, numeric);
    if (object === PDFNull || raw === undefined) return;
    if (!(object instanceof PDFDict || object instanceof PDFArray)) {
      if (object === undefined) this.unavailable = true;
      return this.addItem(inheritedPage);
    }
    if (object instanceof PDFArray) {
      this.visit(object);
      for (let i = 0; i < object.size(); i++) {
        this.walk(object.get(i), inheritedPage, `${path}/${i}`, depth + 1);
      }
      return;
    }

    const pageRef = readObject(object, 'Pg');
    const pageId = pageRef instanceof PDFRef ? pageRef.toString() : undefined;
    const page = pageId && this.pages.has(pageId) ? pageId : pageRef === undefined ? inheritedPage : undefined;
    const rawType = readObject(object, 'Type');
    const type = pdfName(this.context.lookup(rawType));
    if (type === 'MCR') {
      const mcid = pdfInteger(resolveObject(object, 'MCID'));
      const stream = readObject(object, 'Stm');
      const owner = readObject(object, 'StmOwn');
      if (stream !== undefined && (!(stream instanceof PDFRef) || !(this.context.lookup(stream) instanceof PDFRawStream)) ||
          owner !== undefined && (!(owner instanceof PDFRef) || stream === undefined)) return this.addItem(page);
      return this.addItem(page, mcid, stream?.toString(), owner?.toString());
    }
    if (type === 'OBJR') return this.addItem(page);
    if (type !== 'StructElem' && (rawType !== undefined || !pdfName(resolveObject(object, 'S')))) {
      this.unavailable = true;
      return this.addItem(page);
    }
    this.visit(object);
    const id = raw instanceof PDFRef ? raw.toString() : path;
    const first = this.items.length;
    this.walk(readObject(object, 'K'), page, `${id}/K`, depth + 1);
    const rawText = readObject(object, 'ActualText');
    if (rawText === undefined) return;
    const anchor = this.items[first];
    if (!anchor?.page || this.items.at(-1)?.pageRun !== anchor.pageRun) return this.rejectClaim(first, page);
    const text = this.actualText(this.context.lookup(rawText));
    if (text === undefined) return this.rejectClaim(first, page);
    this.remainingText -= text.length + 1;
    if (this.remainingText < 0) unusablePdfSource();
    const claim = { id, text, first, end: this.items.length };
    const list = this.claims.get(anchor.page);
    if (list) list.push(claim);
    else this.claims.set(anchor.page, [claim]);
  }

  private visit(object: PDFDict | PDFArray): void {
    if (this.seen.has(object)) unusablePdfSource();
    this.seen.add(object);
  }

  private rejectClaim(first: number, page: string | undefined): void {
    const pages = new Set<string | undefined>();
    if (first === this.items.length) pages.add(page);
    for (let i = first; i < this.items.length; i++) {
      if (--this.remaining < 0) unusablePdfSource();
      pages.add(this.items[i]!.page);
    }
    for (const id of pages) {
      if (id === undefined) this.unavailable = true;
      else this.unbound.set(id, (this.unbound.get(id) ?? 0) + 1);
    }
  }

  private addItem(page: string | undefined, mcid?: number, stream?: string, streamOwner?: string): void {
    const previous = this.items.at(-1);
    const pageRun = (previous?.pageRun ?? 0) + Number(previous?.page !== page);
    this.items.push({ page, pageRun, mcid: mcid !== undefined && mcid >= 0 ? mcid : undefined, stream, streamOwner });
  }

  private actualText(object: PDFObject | undefined): string | undefined {
    if (!object) return;
    if (!this.texts.has(object)) this.texts.set(object, readPdfActualText(object));
    return this.texts.get(object);
  }
}

function findAnchors(items: ContentItem[], claim: StructureClaim, byOwner: RangeIndex, byStream: RangeIndex): PdfMarkedContentRange[] | undefined {
  const anchors: PdfMarkedContentRange[] = [];
  const used = new Set<PdfMarkedContentRange>();
  for (let i = claim.first; i < claim.end; i++) {
    const item = items[i]!;
    if (item.page === undefined || item.mcid === undefined) return;
    const key = anchorKey(item.stream ?? item.page, item.mcid);
    const anchor = (item.stream === undefined ? byOwner : byStream).get(key);
    if (!anchor || item.streamOwner !== undefined && item.streamOwner !== anchor.owner) return;
    if (used.has(anchor)) return;
    const previous = anchors.at(-1);
    if (previous && (anchor.location.invocation !== previous.location.invocation ||
        anchor.paintRange.start !== previous.paintRange.end || anchor.showStart !== previous.showEnd)) return;
    used.add(anchor);
    anchors.push(anchor);
  }
  return anchors;
}
