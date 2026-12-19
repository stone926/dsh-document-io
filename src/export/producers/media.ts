import { createHash } from 'node:crypto';
import { openOfficeCompound } from '../../office/legacy-container.js';
import { isPresentation } from '../../document-formats.js';
import { EbookArchive } from '../../ebook/ebook-archive.js';
import { basename } from 'node:path';
import type { DocumentResources } from '../../document-resources.js';
import { checkedExportBytes } from '../../export-options.js';
import { matchesMediaContainer, mediaOriginalRoute, type MediaPart } from '../../image/media-containers.js';
import { fail } from '../../resource-projection-utils.js';
import type { BoundResource, PublishedResource } from '../../resource-types.js';
import { XlsxZip } from '../../xlsx/xlsx-zip.js';
import { safeExportStem } from '../capabilities.js';

export async function originalPackageMedia(owner: Pick<DocumentResources, 'config' | 'registry' | 'word' | 'ensureSlide' | 'ensureUnit'>,
  bound: BoundResource, route: string) {
  const { registry, config } = owner;
  const { state, args: { signal } } = bound;
  const match = mediaOriginalRoute.exec(route)!;
  const [, slide, , extension] = match;
  let resource: PublishedResource | undefined;
  if (slide && isPresentation(state.format)) {
    const selected = state.resources[route] ? state : await owner.ensureSlide(bound, Number(slide), signal);
    resource = selected.resources[route];
    registry.verify(resource);
  } else if (!slide && state.format === 'epub') {
    const selected = state.resources[route] ? state : await owner.ensureUnit(bound, signal);
    resource = selected.resources[route];
    registry.verify(resource);
  } else if (!slide && state.format === 'docx') {
    resource = (await owner.word.resource(bound, route)).resource;
  }
  const item = resource?.type === 'text' && resource.representation === 'embedded-media-original'
    ? resource.raw as MediaPart | undefined : undefined;
  if (!item || item.unavailable || item.extension !== extension || state.format !== 'epub' && !item.part.toLowerCase().endsWith('.' + extension)) {
    fail('RESOURCE_NOT_FOUND', 'No verified audio or video container at this address.');
  }
  checkedExportBytes(item.bytes, Math.min(config.maxArtifactBytes, config.maxInputBytes, config.maxUncompressedBytes));
  if (state.format === 'ppt') {
    const file = openOfficeCompound(await registry.bytes(state, 'source.bin'), config);
    try {
      const stream = file.stream('PowerPoint Document'), at = item.soundRecord?.offset;
      if (!stream || at === undefined || !Number.isSafeInteger(at) || at < 0 || at + 8 + item.bytes > stream.size) {
        fail('RESOURCE_REPRODUCTION_MISMATCH', 'Saved PPT sound location is unavailable.');
      }
      const header = stream.read(at, 8);
      if (header.readUInt32LE() !== 0x07e70000 || header.readUInt32LE(4) !== item.bytes) {
        fail('RESOURCE_REPRODUCTION_MISMATCH', 'Saved PPT sound record does not match its source.');
      }
      const data = stream.read(at + 8, item.bytes);
      if (!matchesMediaContainer(data, item.extension) || createHash('sha256').update(data).digest('hex') !== item.sha256) {
        fail('RESOURCE_REPRODUCTION_MISMATCH', 'PPT audio bytes differ from the verified source.');
      }
      return { data, fileName: safeExportStem(basename(item.part)) + '.' + extension, part: item.part };
    } finally { file.close(); }
  }
  if (state.format === 'epub') {
    const archive = new EbookArchive(await registry.bytes(state, 'source.bin'), config);
    const entry = archive.byName.get(item.part);
    if (!entry || entry.name !== item.part || entry.size !== item.bytes) {
      fail('RESOURCE_REPRODUCTION_MISMATCH', 'Media part does not match the frozen EPUB inventory.');
    }
    const data = archive.read(entry, item.bytes);
    if (!matchesMediaContainer(data, item.extension) || createHash('sha256').update(data).digest('hex') !== item.sha256) {
      fail('RESOURCE_REPRODUCTION_MISMATCH', 'EPUB media bytes differ from the verified source.');
    }
    return { data, fileName: safeExportStem(basename(item.part)) + '.' + extension, part: item.part };
  }
  const archive = await XlsxZip.open(await registry.bytes(state, 'source.bin'), config, signal);
  if (archive.physicalName(item.part) !== item.part || archive.size(item.part) !== item.bytes) {
    fail('RESOURCE_REPRODUCTION_MISMATCH', 'Media part does not match the frozen package inventory.');
  }
  const data = Buffer.allocUnsafe(item.bytes);
  let at = 0;
  for await (const chunk of archive.read(item.part, item.bytes)) at += chunk.copy(data, at);
  if (at !== item.bytes || !matchesMediaContainer(data, item.extension)) {
    fail('RESOURCE_UNAVAILABLE', 'The saved media does not match the declared container. Inspect the original document.');
  }
  return { data, fileName: safeExportStem(basename(item.part)) + '.' + extension, part: item.part };
}
