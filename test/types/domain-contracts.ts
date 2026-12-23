import type { ImageReadResult, PublishedResource, ResourceReference, PreparedPicture } from '../../src/resource-types.js';

import type { DocioTextValue } from '../../src/read-window-types.js';
type ReadResult = DocioTextValue | ImageReadResult;
declare const text: DocioTextValue;
declare const image: ImageReadResult;
const reads: ReadResult[] = [text, image];
for (const read of reads) {
  const version: number | undefined = read.source.version;
  void version;
  if (read.kind === 'docio-text') {
    read.window.next?.file_path;
    read.window.next?.lines;
    // @ts-expect-error Text windows cannot claim delivered image attachments.
    read.images;
  } else {
    read.images[0]?.image.attachmentRef;
    // @ts-expect-error Image results cannot expose text continuation windows.
    read.window;
  }
}

const continuationFields: Record<keyof NonNullable<DocioTextValue['window']['next']>, true> = { file_path: true, lines: true, limit: true, view: true, find: true, cells: true };
void continuationFields;

const recipe: PublishedResource = { type: 'image', page: 1, selection: 'physical PDF page 1' };
void recipe;

// @ts-expect-error Image recipes cannot carry text resource lines.
const mixedResource: PublishedResource = { type: 'image', selection: 'image', lines: [] };
// @ts-expect-error Available references must carry an actionable resource URI.
const unavailableUri: ResourceReference = { label: 'image', kind: 'image', status: 'available', uri: null, reason: null };
// @ts-expect-error Unavailable references cannot claim an available URI.
const availableUri: ResourceReference = { label: 'image', kind: 'image', status: 'unavailable', uri: 'docio://r_000000000000000000000000/reading.txt', reason: 'unavailable' };
// @ts-expect-error Embedded evidence must include verified image dimensions.
const missingDimensions: PreparedPicture = { pictureIndex: 0, evidenceKind: 'embedded-asset', image: Buffer.alloc(0) };
// @ts-expect-error A delivered image attachment must include observed dimensions and bytes.
const incompleteAttachment: ImageReadResult['images'][number]['image'] = { attachmentRef: 'image-1', mimeType: 'image/png' };
void [mixedResource, unavailableUri, availableUri, missingDimensions, incompleteAttachment];
