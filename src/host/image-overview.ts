import type { ImageAttachmentLimits } from '@deepseek-ai/dsh-attachment';
import type { DocumentService } from '../document-service.js';
import type { ImageLabel, ResourceRenderBatchResult, ResourceRenderResult } from '../resource-types.js';
import { attachmentMediaType } from '../image/image-delivery.js';
import { HostDocumentError } from './errors.js';

function caption(label: ImageLabel, index: number) {
  if (label.unitKind === 'sheet') return [label.sheet, label.range].filter(Boolean).join('!') || `Sheet ${index + 1}`;
  const unit = label.unitKind === 'slide' ? 'Slide' : 'Page';
  return `${unit} ${label.index ?? index + 1}`;
}

// The program binding returns a single Image. Preserve every selected item,
// including automatic worksheet splits, in the order the renderer supplied.
export async function imageOverview(service: DocumentService, batch: ResourceRenderBatchResult,
  limits: ImageAttachmentLimits, maxBytes: number, signal: AbortSignal) {
  const mimeType = attachmentMediaType('image/png', limits.mediaTypes);
  if (!mimeType) throw new HostDocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'No supported overview image format.');
  const panels = batch.items.map(({ resourceUri, label }, i) => ({ resourceUri, caption: caption(label, i) }));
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
