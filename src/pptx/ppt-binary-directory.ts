import type { CfbFile, CfbStream } from '../cfb/cfb-file.js';
import { DocumentError } from '../errors.js';
import { BinaryMedia } from './ppt-binary-media.js';
import { BinaryPictures } from '../office/binary-art.js';
import { corruptLegacy, encryptedLegacy } from '../office/legacy-office-errors.js';
import type { DocumentConfig } from '../service-types.js';
import { readPptSlideMapping, type PptChildren, type PptPersistLookup, type PptRecord, type PptRecordRange, type SlideIdentity } from './legacy-ppt.js';
import { PptTextEvidenceReader, pptSingletonRecord } from './legacy-ppt-text.js';
import { PptOleEvidenceReader } from './legacy-ppt-ole.js';
import { readPptMasterLevels, type PptParagraph } from './legacy-ppt-text-style.js';

export const toEmu = (value: number) => Math.round(value * (914400 / 576));

interface BinaryPage {
  identity: SlideIdentity;
  record: PptRecord;
  outline: PptRecordRange;
}

export type MasterLevels = Map<number, Map<number, PptParagraph>>;

function referenceTable(stream: CfbStream, list: PptRecord, children: PptChildren) {
  const refs = new Map<number, number | null>();
  for (const atom of children(list)) {
    if (atom.kind !== 0x3f3 || atom.end - atom.body !== 20) continue;
    const bytes = stream.read(atom.body, 16);
    const id = bytes.readUInt32LE(12);
    refs.set(id, refs.has(id) ? null : bytes.readUInt32LE(0));
  }
  return refs;
}

export function binaryDirectory(file: CfbFile, config: DocumentConfig, selected?: number[]) {
  const stream = file.stream('PowerPoint Document'), current = file.stream('Current User');
  if (!stream) corruptLegacy('PowerPoint record stream is missing.');
  if (current && current.size >= 16 && current.read(12, 4).readUInt32LE(0) === 0xf3d1c4df) {
    encryptedLegacy('Encrypted PowerPoint files are unsupported.');
  }
  const media = new BinaryMedia(stream, Math.min(config.maxInputBytes, config.maxArtifactBytes, config.maxUncompressedBytes));
  const figures = new BinaryPictures(config.maxUncompressedBytes);
  const pictures = file.stream('Pictures');
  const text = new PptTextEvidenceReader(stream, selected);
  const notes = new PptTextEvidenceReader(stream, selected);
  const ole = new PptOleEvidenceReader(stream, Math.min(config.maxArtifactBytes, config.maxUncompressedBytes), selected, true);
  const pages = new Map<number, BinaryPage>();
  const cache = new Map<number, MasterLevels>();
  let notesRefs: Map<number, number | null> | undefined, masters: Map<number, number | null> | undefined;
  let children!: PptChildren, persisted!: PptPersistLookup;
  let size: { width: number; height: number } | undefined;
  const mapping = readPptSlideMapping(stream, current, config.maxDocumentPages, false, undefined, {
    document(document, descend, lookup) {
      children = descend;
      persisted = lookup;
      text.document(document, descend);
      ole.document(document, descend, lookup);
      for (const entry of descend(document)) {
        media.collect(entry, descend);
        if (entry.kind === 0x3e9 && entry.end - entry.body >= 8) {
          const dims = stream.read(entry.body, 8);
          const width = toEmu(dims.readInt32LE(0)), height = toEmu(dims.readInt32LE(4));
          if (width > 0 && height > 0) size = { width, height };
        } else if (entry.kind === 0xff0 && entry.flags === 0x2f) notesRefs = referenceTable(stream, entry, descend);
        else if (entry.kind === 0xff0 && entry.flags === 0x1f) masters = referenceTable(stream, entry, descend);
        else if (entry.kind === 0x40b && entry.flags === 15) {
          const group = pptSingletonRecord(descend(entry), 0xf000);
          const store = group && pptSingletonRecord(descend(group), 0xf001);
          if (store) for (const ref of descend(store)) figures.register(stream, ref, pictures);
        }
      }
    },
    slide(identity, record, outline, descend) {
      pages.set(identity.order, { identity, record, outline });
      ole.slide(identity, record, outline, descend);
    },
  });

  function styles(id: number) {
    const known = cache.get(id);
    if (known) return known;
    const levels: MasterLevels = new Map();
    const ref = masters?.get(id), master = ref && persisted(ref);
    if (master && master.kind === 0x3f8) {
      for (const atom of children(master)) {
        if (atom.kind !== 0xfa3 || atom.end - atom.body > 65536) continue;
        const type = atom.flags >>> 4;
        levels.set(type, readPptMasterLevels(stream!.read(atom.body, atom.end - atom.body), type));
      }
    }
    cache.set(id, levels);
    return levels;
  }

  function page(number: number) {
    const selected = pages.get(number);
    if (!selected) throw new DocumentError('DOCUMENT_PAGE_OUT_OF_RANGE', 'Slide is outside the active slide directory.');
    const { record, outline, identity } = selected;
    const atom = pptSingletonRecord(children(record), 0x3ef);
    const bytes = atom && atom.end - atom.body >= 20 && stream!.read(atom.body, 20);
    const master = bytes ? styles(bytes.readUInt32LE(12)) : undefined;
    const notesId = bytes && bytes.readUInt32LE(16);
    text.slide(identity, record, outline, children);
    const body = text.slides.pop();
    let speaker;
    if (notesId) {
      const ref = notesRefs?.get(notesId), entry = ref && persisted(ref);
      if (entry && entry.kind === 0x3f0) {
        const binding = pptSingletonRecord(children(entry), 0x3f1);
        if (binding && binding.end - binding.body >= 4 && stream!.read(binding.body, 4).readUInt32LE(0) === identity.slideId) {
          notes.slide(identity, entry, { body: entry.body, end: entry.body }, children);
          speaker = notes.slides.pop();
        }
      }
    }
    return { ...selected, master, body, speaker, notesUnverified: !!notesId && !speaker };
  }
  return { stream, figures, media, children, mapping, text, notes, ole, size, page };
}

export type BinaryDirectory = ReturnType<typeof binaryDirectory>;
