import type { ImageMediaType } from '@deepseek-ai/dsh-attachment';
export type { ImageMediaType } from '@deepseek-ai/dsh-attachment';

const extensions = { 'image/png': 'png', 'image/webp': 'webp', 'image/jpeg': 'jpg', 'image/gif': 'gif' } as const satisfies Record<ImageMediaType, string>;

export function isImageMediaType(value: unknown): value is ImageMediaType {
  return typeof value === 'string' && Object.hasOwn(extensions, value);
}

export function imageExtension(mediaType: ImageMediaType) {
  return extensions[mediaType];
}

export function attachmentMediaType(source: ImageMediaType, accepted?: readonly ImageMediaType[]) {
  if (!accepted || accepted.includes(source)) return source;
  return Object.keys(extensions).filter(isImageMediaType).find(type => accepted.includes(type));
}
