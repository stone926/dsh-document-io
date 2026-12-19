import type { PptxText } from './pptx-types.js';

export function mediaMarker(media: NonNullable<PptxText['media']>): string {
  return media.route ? `[${media.kind} ${media.route} · export only]`
    : `[${media.kind} · ${media.external ? 'external' : media.unavailable ?? 'original unavailable'}]`;
}
