import type { ContentBlock } from '@deepseek-ai/dsh-llm';
import { AttachmentId } from '@deepseek-ai/dsh-attachment';
import type { ImageReadItem, ImageReadResult } from '../resource-types.js';
import { escapeLine, quote } from './escape.js';
import { noteText } from './notes.js';
import { displayResourceRoot, sourceChangeNotes } from './header.js';

function relativeResource(uri: string, root: string): string {
  const prefix = root.endsWith('/') ? root : `${root}/`;
  return uri.startsWith(prefix) ? uri.slice(prefix.length) : uri;
}

function itemDescription(item: ImageReadItem, includeFormat: boolean, dpi?: number, locationUri?: string): string {
  const { label, image } = item;
  const parts: string[] = [];
  if (includeFormat) parts.push(escapeLine(label.format));
  if (label.unitKind) parts.push(label.unitKind);
  if (label.index !== undefined) parts.push(String(label.index));
  if (label.total !== undefined) parts.push('of', String(label.total));
  if (label.sheet !== undefined) parts.push(quote(label.sheet, 60));
  if (label.range !== undefined) parts.push('range', escapeLine(label.range));
  const dimensions = `${image.width}x${image.height} px${dpi !== undefined ? ` at ${dpi} DPI` : ''}`;
  const location = locationUri ?? item.resourceUri;
  return `(${parts.join(' ')}, ${label.evidence}, ${dimensions}; ${escapeLine(location)})`;
}

function unitTotalLabel(value: ImageReadResult): string {
  if (value.unitTotal === undefined) return '';
  const firstKind = value.images[0]?.label.unitKind;
  if (firstKind === 'slide') return ` of ${value.unitTotal} slide${value.unitTotal === 1 ? '' : 's'}`;
  if (firstKind === 'sheet') return ` across ${value.unitTotal} visible sheet${value.unitTotal === 1 ? '' : 's'}`;
  return ` of ${value.unitTotal} page${value.unitTotal === 1 ? '' : 's'}`;
}

function docioImageHeaderText(value: ImageReadResult): string {
  const header = value.images.length === 1
    ? itemDescription(value.images[0]!, true, value.dpi)
    : `(${escapeLine(value.source.format)} rendered ${value.images.length} images${unitTotalLabel(value)}${value.dpi !== undefined ? ` at ${value.dpi} DPI` : ''}; root ${displayResourceRoot(value)})`;
  const notes = value.notes.flatMap(note => {
    const text = noteText(note);
    return text ? ['(Note: ' + escapeLine(text) + ')'] : [];
  });
  const envelope = [
    '<path>' + escapeLine(value.source.displayPath, { embedded: true }) + '</path>', '<type>image</type>',
    '<content>', ...sourceChangeNotes(value), header, ...notes, '</content>',
  ];
  if (envelope.some(line => /[\r\n\u2028\u2029]/u.test(line))) {
    throw new TypeError('Image presentation contains an unescaped line boundary.');
  }
  return envelope.join('\n');
}

function imageBlock(item: ImageReadItem): ContentBlock {
  const { image } = item;
  return {
    type: 'image',
    attachment: {
      attachmentId: AttachmentId(image.attachmentRef),
      mediaType: image.mimeType,
      bytes: image.bytes,
      width: image.width,
      height: image.height,
      ...(image.name ? { name: image.name } : {}),
      ...(image.originalDimensions ? { originalDimensions: image.originalDimensions } : {}),
    },
  };
}

export function docioImageContent(value: ImageReadResult): ContentBlock[] {
  const blocks: ContentBlock[] = [{ type: 'text', text: docioImageHeaderText(value) }];
  if (value.images.length === 1) {
    blocks.push(imageBlock(value.images[0]!));
    return blocks;
  }
  for (const item of value.images) {
    const line = itemDescription(item, false, undefined, relativeResource(item.resourceUri, value.root));
    if (/[\r\n\u2028\u2029]/u.test(line)) {
      throw new TypeError('Image presentation contains an unescaped line boundary.');
    }
    blocks.push({ type: 'text', text: line });
    blocks.push(imageBlock(item));
  }
  return blocks;
}
