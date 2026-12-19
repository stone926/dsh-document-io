import { createHash } from 'node:crypto';
import { constants, inflateSync } from 'node:zlib';
import { hasCfbSignature, openCfb, type CfbStream } from '../cfb/cfb-file.js';
import { DocumentError, isSourceFailure } from '../errors.js';
import { fixedPptAtom, pptDrawingShapeEntries, pptSingletonRecord, pptSlideDrawing, pptSmallShapeAnchor, pptSourceRange } from './legacy-ppt-text.js';
import type { PptBounds, PptGroupTransform, PptSourceByteRange } from './legacy-ppt-text.js';
import type { PptChildren, PptLiveSlideReader, PptPersistLookup, PptRecord, PptRecordRange, SlideIdentity } from './legacy-ppt.js';
import { compoundPackagePayload } from './pptx-ole-native.js';

const OBJECT_LIMIT = 4096;
const OBJECT_TABLE_LIMIT = 32_768;
const OBJECT_BYTES = 64 * 1024 ** 2;
const TOTAL_BYTES = 256 * 1024 ** 2;
const RT_EX_OBJECT_LIST = 0x0409;
const RT_EX_OBJECT_REF = 0x0bc1;
const RT_EX_OLE_OBJECT = 0x0fc3;
const RT_EX_OLE_EMBED = 0x0fcc;
const RT_EX_OLE_STORAGE = 0x1011;
const RT_CSTRING = 0x0fba;
const ART_SHAPE_PROPERTIES = 0xf00a;
const ART_CLIENT_DATA = 0xf011;
const UTF16 = new TextDecoder('utf-16le', { fatal: true, ignoreBOM: true });

interface ObjectRecord {
  id: number;
  persistId: number;
  program: string;
  subtype: number;
  record: PptSourceByteRange;
}

export interface OriginalPptOlePlacement extends ObjectRecord {
  sourceId: string;
  slide: SlideIdentity;
  shapeId: number;
  shapeRecord: PptSourceByteRange;
  reference: PptSourceByteRange;
  bounds?: PptBounds;
  anchor?: PptSourceByteRange;
  storage?: PptSourceByteRange;
  compression?: 'sync-flush';
  data?: Buffer;
  issue?: string;
}

export interface OriginalPptOleName {
  sourceId: string;
  originalFilename: string;
  sha256: string;
}

export interface OriginalPptOleNames {
  complete: boolean;
  placements: ReadonlyMap<string, OriginalPptOleName>;
}

interface StorageBudget { used: number }
interface DeferredSlide { identity: SlideIdentity; slide: PptRecord; children: PptChildren }

interface ObjectBinding {
  shape: PptRecord;
  shapeId: number;
  flags: number;
  ref: PptRecord;
  record: ObjectRecord | null;
  transform?: PptGroupTransform | null;
}

export class PptOleEvidenceReader implements PptLiveSlideReader {
  readonly placements: OriginalPptOlePlacement[] = [];
  readonly issues = new Set<string>();
  private readonly objects = new Map<number, ObjectRecord | null>();
  private readonly selected?: ReadonlySet<number>;
  private readonly readingBudget: StorageBudget = { used: 0 };
  private readonly deferredSlides: DeferredSlide[] = [];
  private persist?: PptPersistLookup;

  constructor(private readonly stream: CfbStream, private readonly maxBytes: number, pages?: readonly number[],
    private readonly discoverNames = false) {
    if (pages !== undefined) this.selected = new Set(pages);
  }

  document(document: PptRecord, children: PptChildren, persisted: PptPersistLookup): void {
    this.persist = persisted;
    const list = pptSingletonRecord(children(document), RT_EX_OBJECT_LIST);
    if (list === undefined) return;
    if (!list || list.flags !== 0xf) {
      this.issues.add('invalid-external-object-list');
      return;
    }
    let count = 0;
    for (const object of children(list)) {
      if (object.kind !== RT_EX_OLE_EMBED) continue;
      if (++count > OBJECT_TABLE_LIMIT) {
        this.objects.clear();
        this.issues.add('external-object-list-budget');
        return;
      }
      const atom = object.flags === 0xf ? pptSingletonRecord(children(object), RT_EX_OLE_OBJECT) : null;
      if (!atom || atom.flags !== 1 || !fixedPptAtom(atom, 24, 1)) {
        this.issues.add('invalid-external-ole-object');
        continue;
      }
      const data = this.stream.read(atom.body, 24);
      if (data.readUInt32LE(4) !== 0) continue;
      const id = data.readUInt32LE(8), persistId = data.readUInt32LE(16);
      if (!id || !persistId) continue;
      if (this.objects.has(id)) {
        this.issues.add('ambiguous-ole-object-id');
        this.objects.set(id, null);
      } else {
        this.objects.set(id, { id, persistId, program: this.program(object, children), subtype: data.readUInt32LE(12),
          record: pptSourceRange(atom) });
      }
    }
  }

  private program(object: PptRecord, children: PptChildren): string {
    let program: PptRecord | undefined;
    for (const atom of children(object)) {
      if (atom.kind !== RT_CSTRING || atom.flags !== 0x20) continue;
      if (program || atom.end - atom.body > 256 || (atom.end - atom.body) % 2) return '';
      program = atom;
    }
    if (!program) return '';
    try {
      const name = UTF16.decode(this.stream.read(program.body, program.end - program.body)).replace(/\u0000+$/u, '');
      return /^[\w.]+$/u.test(name) ? name : '';
    } catch { return ''; }
  }

  private storage(placement: OriginalPptOlePlacement, budget: StorageBudget): void {
    const atom = this.persist?.(placement.persistId);
    if (!atom || atom.kind !== RT_EX_OLE_STORAGE || atom.flags !== 0 && atom.flags !== 0x10) {
      placement.issue = 'ole-storage-unavailable';
      return;
    }
    placement.storage = pptSourceRange(atom);
    const compressed = atom.flags === 0x10;
    const packedBytes = atom.end - atom.body;
    if (packedBytes < (compressed ? 5 : 8) || packedBytes > OBJECT_BYTES) {
      placement.issue = 'ole-storage-byte-budget';
      return;
    }
    const size = compressed ? this.stream.read(atom.body, 4).readUInt32LE() : packedBytes;
    const outputLimit = Math.min(TOTAL_BYTES, this.maxBytes);
    if (size < 8 || size > OBJECT_BYTES || Math.max(packedBytes, size) > outputLimit - budget.used) {
      placement.issue = 'ole-storage-byte-budget';
      return;
    }
    budget.used += Math.max(packedBytes, size);
    try {
      let data: Buffer;
      if (compressed) {
        const input = this.stream.read(atom.body + 4, packedBytes - 4);
        // Some Office writers end a bounded storage with a sync flush,
        // without the zlib trailer. Require the flush block, declared size
        // and a complete CFB allocation graph before using that representation.
        const sync = input.length >= 6 && input.readUInt32BE(input.length - 4) === 0x0000ffff;
        const inflated = inflateSync(input, { maxOutputLength: size, info: true,
          ...(sync && { finishFlush: constants.Z_SYNC_FLUSH }) }) as unknown as {
          buffer: Buffer; engine: { bytesWritten: number };
        };
        if (sync) {
          if (inflated.buffer.length !== size || !hasCfbSignature(inflated.buffer)) {
            placement.issue = 'invalid-ole-storage';
            return;
          }
          try { openCfb(inflated.buffer, { maxInputBytes: size }).close(); }
          catch (error) {
            if (!(error instanceof DocumentError)) throw error;
            placement.issue = 'invalid-ole-storage';
            return;
          }
          placement.compression = 'sync-flush';
        }
        if (inflated.engine.bytesWritten !== input.length) {
          placement.issue = 'invalid-ole-storage';
          return;
        }
        data = inflated.buffer;
      } else data = this.stream.read(atom.body, packedBytes);
      if (data.length !== size || !hasCfbSignature(data)) {
        placement.issue = 'invalid-ole-storage';
        return;
      }
      placement.data = data;
    } catch (error) {
      if (!(error instanceof Error) || !/^Z_|^ERR_BUFFER_TOO_LARGE$/u.test(String((error as NodeJS.ErrnoException).code))) throw error;
      placement.issue = 'invalid-ole-storage';
    }
  }

  private filename(sourceId: string, data: Buffer): OriginalPptOleName | undefined {
    const file = openCfb(data);
    try {
      const payload = compoundPackagePayload(file);
      if (payload?.originalFilename) return { sourceId, originalFilename: payload.originalFilename,
        sha256: createHash('sha256').update(payload.data).digest('hex') };
    } finally { file.close(); }
  }

  names(allSlidesRead: boolean): OriginalPptOleNames {
    const placements = new Map<string, OriginalPptOleName>();
    let complete = allSlidesRead && !this.issues.size;
    const budget: StorageBudget = { used: 0 };
    for (const placement of this.placements) {
      if (!placement.data) { complete = false; continue; }
      try {
        const filename = this.filename(placement.sourceId, placement.data);
        if (filename) placements.set(placement.sourceId, filename);
      } catch (error) {
        if (!(error instanceof DocumentError) || !isSourceFailure(error.code, error.reason)) throw error;
        complete = false;
      }
    }
    if (!placements.size && this.deferredSlides.length) complete = false;
    if (placements.size) {
      const otherPlacements: OriginalPptOlePlacement[] = [];
      try {
        for (const { identity, slide, children } of this.deferredSlides) this.collectSlide(identity, slide, children, otherPlacements);
      } catch (error) {
        if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_PAGE_MAPPING_UNAVAILABLE') throw error;
        complete = false;
      }
      if (this.issues.size) complete = false;
      for (const placement of otherPlacements) {
        try {
          this.storage(placement, budget);
          if (!placement.data) { complete = false; continue; }
          const filename = this.filename(placement.sourceId, placement.data);
          if (filename) placements.set(placement.sourceId, filename);
        } catch (error) {
          if (!(error instanceof DocumentError) || !isSourceFailure(error.code, error.reason)) throw error;
          complete = false;
          if (error.code === 'DOCUMENT_PAGE_MAPPING_UNAVAILABLE') break;
        } finally { placement.data = undefined; }
      }
    }
    return { complete, placements };
  }

  private binding(shape: PptRecord, children: PptChildren, seen: Set<number>, duplicates: Set<number>): ObjectBinding | undefined {
    const fsp = pptSingletonRecord(children(shape), ART_SHAPE_PROPERTIES);
    if (!fsp || !fixedPptAtom(fsp, 8, 2)) return;
    const prop = this.stream.read(fsp.body, 8);
    const shapeId = prop.readUInt32LE(0), flags = prop.readUInt32LE(4);
    if (!shapeId || flags & 8) return;
    if (seen.has(shapeId)) duplicates.add(shapeId);
    seen.add(shapeId);
    if (!(flags & 0x10)) return;
    const client = pptSingletonRecord(children(shape), ART_CLIENT_DATA);
    const ref = client?.flags === 0xf ? pptSingletonRecord(children(client), RT_EX_OBJECT_REF) : undefined;
    if (!ref || ref.flags || !fixedPptAtom(ref, 4)) {
      this.issues.add('invalid-ole-shape-reference');
      return;
    }
    const record = this.objects.get(this.stream.read(ref.body, 4).readUInt32LE());
    if (record) return { shape, shapeId, flags, ref, record };
  }

  slide(identity: SlideIdentity, slide: PptRecord, _outline: PptRecordRange, children: PptChildren): void {
    if (!this.objects.size) return;
    if (this.selected && !this.selected.has(identity.order)) {
      if (this.discoverNames) this.deferredSlides.push({ identity, slide, children });
      return;
    }
    this.collectSlide(identity, slide, children, this.placements, this.readingBudget);
  }

  private collectSlide(identity: SlideIdentity, slide: PptRecord, children: PptChildren,
    output: OriginalPptOlePlacement[], budget?: StorageBudget): void {
    if (output.length >= OBJECT_LIMIT) {
      this.issues.add('ole-placement-budget');
      return;
    }
    const drawing = pptSlideDrawing(slide, children);
    if (!drawing) return;
    const seen = new Set<number>(), duplicates = new Set<number>(), byObject = new Map<number, ObjectBinding | null>();
    for (const { shape, transform } of pptDrawingShapeEntries(this.stream, drawing, children, () => this.issues.add('ole-drawing-depth-budget'))) {
      const binding = this.binding(shape, children, seen, duplicates);
      if (!binding?.record) continue;
      binding.transform = transform;
      const { id } = binding.record;
      if (byObject.has(id)) this.issues.add('ambiguous-ole-shape-reference');
      if (byObject.size < OBJECT_LIMIT || byObject.has(id)) byObject.set(id, byObject.has(id) ? null : binding);
      else this.issues.add('ole-placement-budget');
    }
    for (const binding of byObject.values()) {
      if (!binding?.record || duplicates.has(binding.shapeId)) continue;
      if (output.length >= OBJECT_LIMIT) {
        this.issues.add('ole-placement-budget');
        break;
      }
      const { shape, shapeId, flags, ref, record, transform } = binding;
      const anchor = pptSmallShapeAnchor(this.stream, shape, children, flags, transform);
      const placement: OriginalPptOlePlacement = {
        ...record, slide: identity, shapeId, shapeRecord: pptSourceRange(shape), reference: pptSourceRange(ref),
        sourceId: `PowerPoint Document#slide-${identity.slideId}/shape-${shapeId}/object-${record.id}`,
        ...(anchor && { bounds: anchor.bounds, anchor: anchor.record }),
      };
      if (budget) this.storage(placement, budget);
      output.push(placement);
    }
  }
}
