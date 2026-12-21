import { basename } from 'node:path';
import type { ImageAttachmentLimits } from '@deepseek-ai/dsh-attachment';
import type { DocumentService } from '../document-service.js';
import type {
  ImageLabel, ResourceRenderBatchResult, ResourceRenderResult, SourceDto,
} from '../resource-types.js';
import { attachmentMediaType } from '../image/image-delivery.js';
import { HostDocumentError } from './errors.js';

/** Merged batch handed to the program-binding overview encoder. */
export type ImageOverviewBatch = ResourceRenderBatchResult & { sources?: readonly SourceDto[] };

function caption(label: ImageLabel, index: number) {
  if (label.unitKind === 'sheet') return [label.sheet, label.range].filter(Boolean).join('!') || `Sheet ${index + 1}`;
  const unit = label.unitKind === 'slide' ? 'Slide' : 'Page';
  return `${unit} ${label.index ?? index + 1}`;
}

function panelPrefixes(sources: readonly SourceDto[]): Map<string, string> {
  const byKey = new Map<string, string>();
  const names = sources.map(source => source.displayPath);
  const counts = new Map<string, number>();
  for (const name of names) counts.set(name, (counts.get(name) ?? 0) + 1);
  const baseCounts = new Map<string, number>();
  for (const source of sources) {
    const base = basename(source.displayPath.replaceAll('\\', '/'));
    baseCounts.set(base, (baseCounts.get(base) ?? 0) + 1);
  }
  for (const source of sources) {
    const base = basename(source.displayPath.replaceAll('\\', '/'));
    const uniqueBase = baseCounts.get(base) === 1;
    const name = (counts.get(source.displayPath) ?? 0) > 1
      ? `${source.displayPath} (v${source.version ?? '?'})`
      : uniqueBase ? base : source.displayPath;
    byKey.set(`${source.mount}\u0000${source.version ?? ''}\u0000${source.displayPath}`, name);
  }
  return byKey;
}

// The program binding returns a single Image. Preserve every selected item,
// including automatic worksheet splits, in the order the renderer supplied.
export async function imageOverview(service: DocumentService, batch: ImageOverviewBatch,
  limits: ImageAttachmentLimits, maxBytes: number, signal: AbortSignal) {
  const mimeType = attachmentMediaType('image/png', limits.mediaTypes);
  if (!mimeType) throw new HostDocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'No supported overview image format.');
  const prefixes = batch.sources && batch.sources.length > 1 ? panelPrefixes(batch.sources) : undefined;
  const panels = batch.items.map(({ resourceUri, label, source }, i) => {
    const text = caption(label, i);
    const prefix = prefixes && source
      ? prefixes.get(`${source.mount}\u0000${source.version ?? ''}\u0000${source.displayPath}`)
      : undefined;
    return { resourceUri, caption: prefix ? `${prefix} · ${text}` : text };
  });
  const { image, width, height } = await service.encodeAttachmentImage({
    panels: panels.map(({ caption }, index) => ({ caption, image: batch.items[index]!.image })),
    maxImageDimension: limits.maxImageDimension,
    maxImagePixels: Math.min(limits.maxImagePixels, service.config.maxImagePixels),
    maxImageBytes: maxBytes,
  }, mimeType, signal);
  const item: ResourceRenderResult = {
    image, width, height, mimeType, source: batch.source, mount: batch.source.mount, resourceUri: batch.root,
    label: { format: batch.source.format, evidence: 'overview' },
    representation: 'overview', evidenceKind: 'overview', selectionLabel: `overview of ${panels.length} images`,
  };
  return { item, panels };
}
