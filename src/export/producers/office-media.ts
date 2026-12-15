import { basename } from 'node:path';
import type { DocumentResources } from '../../document-resources.js';
import { checkedExportBytes } from '../../export-options.js';
import { matchesMediaContainer, type MediaPart } from '../../image/media-containers.js';
import { mediaOriginalRoute } from '../../office/ooxml-media.js';
import { fail } from '../../resource-projection-utils.js';
import type { BoundResource, PublishedResource } from '../../resource-types.js';
import { XlsxZip } from '../../xlsx/xlsx-zip.js';
import { safeExportStem } from '../capabilities.js';

export async function originalOfficeMedia(owner: Pick<DocumentResources, 'config' | 'registry' | 'word' | 'ensureSlide'>,
  bound: BoundResource, route: string) {
  const { registry, config } = owner;
  const { state, args: { signal } } = bound;
  const match = mediaOriginalRoute.exec(route)!;
  const [, slide, , extension] = match;
  let resource: PublishedResource | undefined;
  if (slide && state.format === 'pptx') {
    const selected = state.resources[route] ? state : await owner.ensureSlide(bound, Number(slide), signal);
    resource = selected.resources[route];
    registry.verify(resource);
  } else if (!slide && state.format === 'docx') {
    resource = (await owner.word.resource(bound, route)).resource;
  }
  const item = resource?.type === 'text' && resource.representation === 'office-media-original-v1'
    ? resource.raw as MediaPart | undefined : undefined;
  if (!item || item.extension !== extension || !item.part.toLowerCase().endsWith('.' + extension)) {
    fail('RESOURCE_NOT_FOUND', 'Select the exact audio or video resource from media/index.txt.');
  }
  checkedExportBytes(item.bytes, Math.min(config.maxArtifactBytes, config.maxInputBytes, config.maxUncompressedBytes));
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
