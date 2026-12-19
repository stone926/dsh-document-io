import type { CfbStream } from '../cfb/cfb-file.js';
import { cfbBudget } from '../cfb/cfb-source.js';
import { corruptLegacy, encryptedLegacy, rejectLegacy } from '../office/legacy-office-errors.js';

export const PPT_COMPLETE_SLIDE_BUDGET = 100_000;
const MAX_RECORDS = 1_000_000;
const PACKAGE_ATOM = 0x0428;
const ENCRYPTION_ATOM = 0x2f14;

export function pptMappingUnavailable(): never {
  return rejectLegacy('page-mapping-unavailable', 'Live PPT slide order or hidden-slide metadata could not be verified.',
    'DOCUMENT_PAGE_MAPPING_UNAVAILABLE');
}

export interface PptRecord {
  flags: number;
  kind: number;
  body: number;
  end: number;
}

function record(
  stream: CfbStream, offset: number, parentEnd: number, fail: (message: string) => never, expected?: number,
): PptRecord {
  if (offset < 0 || offset + 8 > parentEnd) fail('PPT record header is truncated.');
  const header = stream.read(offset, 8);
  const flags = header.readUInt16LE(0);
  const kind = header.readUInt16LE(2);
  const body = offset + 8;
  const end = body + header.readUInt32LE(4);
  if (end > parentEnd) fail('PPT record length is invalid.');
  if (expected !== undefined && kind !== expected) fail('PPT record type is unexpected.');
  return { flags, kind, body, end };
}

export function inspectPptRecords(stream: CfbStream, current?: CfbStream): void {
  if (current && current.size >= 16 && current.read(12, 4).readUInt32LE(0) === 0xf3d1c4df) {
    encryptedLegacy('Encrypted PowerPoint files are unsupported.');
  }
  let count = 0;
  const container = (start: number, end: number, depth: number) => {
    if (depth > 256) cfbBudget('PPT record nesting exceeds its depth budget.');
    for (let offset = start; offset < end;) {
      const atom = record(stream, offset, end, corruptLegacy);
      if (++count > MAX_RECORDS) cfbBudget('PPT records exceed their count budget.');
      if (atom.kind === ENCRYPTION_ATOM) encryptedLegacy('Encrypted PowerPoint files are unsupported.');
      if ((atom.flags & 0xf) === 0xf && atom.kind !== PACKAGE_ATOM) container(atom.body, atom.end, depth + 1);
      offset = atom.end;
    }
  };
  container(0, stream.size, 0);
  if (!count) corruptLegacy('PowerPoint record stream is empty.');
}

export interface SlideIdentity {
  order: number;
  slideId: number;
  persistId: number;
  hidden: boolean;
}

export interface PptSlideMapping {
  slideCount: number;
  pageCount: number;
  hiddenSlides: number[];
  liveSlideCount: number;
  truncatedSlideCount: number;
  pageMapping: 'truncated' | 'source-order-verified';
  sourceSlideOrder?: SlideIdentity[];
  knownLosses?: { code: string; knownLoss: true; severity: 'warning'; message: string; details: Record<string, number> }[];
}

export type PptRecordRange = Pick<PptRecord, 'body' | 'end'>;
export type PptChildren = (parent: PptRecordRange) => Iterable<PptRecord>;

// ProgTags hold version-specific pairs of a UTF-16 identifier and binary data.
export function* pptTagRecords(stream: CfbStream, parent: PptRecord, children: PptChildren, name: '___PPT9' | '___PPT10') {
  for (const tags of children(parent)) {
    if (tags.kind !== 0x1388 || tags.flags !== 15) continue;
    for (const tag of children(tags)) {
      if (tag.kind !== 0x138a || tag.flags !== 15) continue;
      let named = false;
      for (const item of children(tag)) {
        if (item.kind === 0xfba) named = item.end - item.body === name.length * 2
          && stream.read(item.body, name.length * 2).toString('utf16le') === name;
        else if (named && item.kind === 0x138b) yield* children(item);
      }
    }
  }
}

export type PptPersistLookup = (id: number) => PptRecord | undefined;

export interface PptLiveSlideReader {
  document(document: PptRecord, children: PptChildren, persisted: PptPersistLookup): void;
  slide(identity: SlideIdentity, slide: PptRecord, outline: PptRecordRange, children: PptChildren): void;
}

function livePersistDirectory(
  current: CfbStream, stream: CfbStream, read: (offset: number, end: number, expected?: number) => PptRecord,
): Map<number, number> {
  const user = record(current, 0, current.size, pptMappingUnavailable, 0x0ff6);
  if (user.flags || user.end - user.body < 20) pptMappingUnavailable();
  const currentAtom = current.read(user.body, 12);
  if (currentAtom.readUInt32LE(0) !== 20 || currentAtom.readUInt32LE(4) !== 0xe391c05f) pptMappingUnavailable();
  const directory = new Map<number, number>();
  let edit = currentAtom.readUInt32LE(8);
  let references = 0;
  for (let edits = 0; edits < 4096; edits++) {
    const record = read(edit, stream.size, 0x0ff5);
    const length = record.end - record.body;
    if (record.flags || length !== 28 && length !== 32) pptMappingUnavailable();
    const atom = stream.read(record.body, length);
    const previous = atom.readUInt32LE(8);
    const persist = atom.readUInt32LE(12);
    if (atom.readUInt32LE(16) !== 1 || previous >= persist || persist >= edit || length === 32 && atom.readUInt32LE(28)) {
      pptMappingUnavailable();
    }
    const directoryAtom = read(persist, stream.size, 0x1772);
    if (directoryAtom.flags || directoryAtom.end > edit) pptMappingUnavailable();
    const perEdit = new Set<number>();
    for (let offset = directoryAtom.body; offset < directoryAtom.end;) {
      if (offset + 4 > directoryAtom.end) pptMappingUnavailable();
      const packed = stream.read(offset, 4).readUInt32LE(0);
      const ident = packed & 0xfffff;
      const count = packed >>> 20;
      offset += 4;
      if (!ident || !count || ident + count - 1 > 0xffffe || offset + count * 4 > directoryAtom.end) pptMappingUnavailable();
      references += count;
      if (references > MAX_RECORDS) pptMappingUnavailable();
      const offsets = stream.read(offset, count * 4);
      for (let index = 0; index < count; index++) {
        const target = offsets.readUInt32LE(index * 4);
        const id = ident + index;
        if (perEdit.has(id) || target < previous || target >= persist) pptMappingUnavailable();
        perEdit.add(id);
        if (!directory.has(id)) directory.set(id, target);
        if (directory.size > 100_000) pptMappingUnavailable();
      }
      offset += offsets.length;
    }
    if (!previous) return directory;
    edit = previous;
  }
  return pptMappingUnavailable();
}

export function readPptSlideMapping(
  stream: CfbStream, current: CfbStream | undefined, maxSlides: number, includeOrder: boolean, hiddenOffsets?: number[],
  live?: PptLiveSlideReader,
): PptSlideMapping {
  if (!current) pptMappingUnavailable();
  let readCount = 0;
  const read = (offset: number, end: number, expected?: number) => {
    if (++readCount > MAX_RECORDS) pptMappingUnavailable();
    return record(stream, offset, end, pptMappingUnavailable, expected);
  };
  const children = function* (parent: PptRecordRange) {
    for (let offset = parent.body; offset < parent.end;) {
      const child = read(offset, parent.end);
      yield child;
      offset = child.end;
    }
  };
  const directory = livePersistDirectory(current, stream, read);
  const documentOffset = directory.get(1);
  if (documentOffset === undefined) pptMappingUnavailable();
  const document = read(documentOffset, stream.size, 0x03e8);
  if (document.flags !== 0xf) pptMappingUnavailable();
  let list: PptRecord | undefined;
  for (const child of children(document)) {
    if (child.kind === 0x0ff0 && child.flags === 0xf) {
      if (list) pptMappingUnavailable();
      list = child;
    }
  }
  if (!list) pptMappingUnavailable();
  live?.document(document, children, id => {
    const offset = directory.get(id);
    if (offset !== undefined) return read(offset, stream.size);
  });

  const ids = new Set<number>();
  const persisted = new Set<number>();
  const slideOffsets = new Set<number>();
  const hiddenSlides: number[] = [];
  const sourceSlideOrder: SlideIdentity[] = [];
  let slideCount = 0;
  let previous: { identity: SlideIdentity; slide: PptRecord; start: number } | undefined;
  const emit = (end: number) => {
    if (!previous) return;
    live?.slide(previous.identity, previous.slide, { body: previous.start, end }, children);
  };
  for (const atom of children(list)) {
    if (atom.kind !== 0x03f3) continue;
    emit(atom.body - 8);
    previous = undefined;
    if (atom.flags || atom.end - atom.body !== 20) pptMappingUnavailable();
    const reference = stream.read(atom.body, 16);
    const persistId = reference.readUInt32LE(0);
    const slideId = reference.readUInt32LE(12);
    const offset = directory.get(persistId);
    if (offset === undefined || ids.has(slideId) || persisted.has(persistId) || slideOffsets.has(offset)) pptMappingUnavailable();
    ids.add(slideId);
    persisted.add(persistId);
    slideOffsets.add(offset);
    if (slideCount >= maxSlides) continue;
    const slide = read(offset, stream.size, 0x03ee);
    if (slide.flags !== 0xf) pptMappingUnavailable();
    let info: PptRecord | undefined;
    for (const child of children(slide)) {
      if (child.kind === 0x03f9) {
        if (info || child.flags || child.end - child.body !== 16) pptMappingUnavailable();
        info = child;
      }
    }
    ++slideCount;
    const hidden = info !== undefined && Boolean(stream.read(info.body + 10, 2).readUInt16LE(0) & 4);
    const identity = { order: slideCount, slideId, persistId, hidden };
    if (includeOrder) sourceSlideOrder.push(identity);
    if (live) previous = { identity, slide, start: atom.end };
    if (hidden && info) {
      hiddenSlides.push(slideCount);
      hiddenOffsets?.push(info.body + 10);
    }
  }
  emit(list.end);
  if (!slideCount) pptMappingUnavailable();
  const liveSlideCount = ids.size;
  const truncatedSlideCount = liveSlideCount - slideCount;
  const result: PptSlideMapping = {
    slideCount, pageCount: slideCount, hiddenSlides, liveSlideCount, truncatedSlideCount,
    pageMapping: truncatedSlideCount ? 'truncated' : 'source-order-verified',
  };
  if (includeOrder) result.sourceSlideOrder = sourceSlideOrder;
  if (truncatedSlideCount) {
    result.knownLosses = [{
      code: 'DOCUMENT_PAGE_MAPPING_TRUNCATED', knownLoss: true, severity: 'warning',
      message: `Live persist directory lists ${liveSlideCount} slides; the first ${slideCount} are recorded in source order and ${truncatedSlideCount} are omitted.`,
      details: { recordedSlideCount: slideCount, omittedSlideCount: truncatedSlideCount, liveSlideCount, slideBudget: maxSlides },
    }];
  }
  return result;
}
