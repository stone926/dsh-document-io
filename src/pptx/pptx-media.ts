import { captionedMarker } from '../office/object-caption.js';
import type { PptxText } from './pptx-types.js';

export function mediaMarker(media: NonNullable<PptxText['media']>, width?: number): string {
  const head = media.route ? `${media.kind} ${media.route} · export only`
    : `${media.kind} · ${media.external ? 'external' : media.unavailable ?? 'original unavailable'}`;
  return captionedMarker(head, media.caption, width);
}
