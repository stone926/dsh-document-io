import type { ContentBlock } from '@deepseek-ai/dsh-llm';
import { AttachmentId } from '@deepseek-ai/dsh-attachment';
import type { ImageReadItem, ImageReadResult } from '../resource-types.js';
import { escapeLine, quote } from './escape.js';
import { formatNoteLines } from './note-lines.js';
import { displayRoute, parseResourceUri, resourceUri } from '../resource-uri.js';
import { displayResourceRoot, sourceChangeNotes } from './header.js';

function location(value: ImageReadResult, item: ImageReadItem, relative = false) {
  try {
    const parsed = parseResourceUri(item.resourceUri, { preferImage: true });
    if (parsed.mount !== value.source.mount || parsed.version && parsed.version !== value.source.version) return item.resourceUri;
    const path = displayRoute(parsed.route, 'read_image');
    if (relative) return path;
    return resourceUri(parsed.mount, '', parsed.version ?? value.source.version) + '/' + path;
  } catch { return item.resourceUri; }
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
  const background = label.background ? ' on ' + label.background + ' background' : '';
  return `(${parts.join(' ')}, ${label.evidence}${background}, ${dimensions}; ${escapeLine(location)})`;
}

function unitTotalLabel(value: ImageReadResult): string {
  if (value.unitTotal === undefined) return '';
  const firstKind = value.images[0]?.label.unitKind;
  if (firstKind === 'slide') return ` of ${value.unitTotal} slide${value.unitTotal === 1 ? '' : 's'}`;
  if (firstKind === 'sheet') return ` across ${value.unitTotal} sheet${value.unitTotal === 1 ? '' : 's'}`;
  return ` of ${value.unitTotal} page${value.unitTotal === 1 ? '' : 's'}`;
}

// Uniform page batches describe their shared provenance and size once.
function pageBatch(value: ImageReadResult) {
  const first = value.images[0];
  if (value.images.length < 2 || !first || !value.unitTotal) return;
  const { unitKind } = first.label;
  if (unitKind !== 'page' && unitKind !== 'slide') return;
  if (!value.images.every(({ label }) => label.unitKind === unitKind && label.evidence === 'rendered page'
    && label.total === value.unitTotal && label.index !== undefined && !label.range && !label.sheet)) return;
  const { width, height } = first.image;
  const uniform = value.images.every(({ image }) => image.width === width && image.height === height);
  return { unitKind, dimensions: uniform ? `, ${width}x${height} px each` : '' };
}

function docioImageHeaderText(value: ImageReadResult, batch: ReturnType<typeof pageBatch>): string {
  const header = value.images.length === 1
    ? itemDescription(value.images[0]!, true, value.dpi, location(value, value.images[0]!))
    : `(${escapeLine(value.source.format)} rendered ${value.images.length}${batch ? '' : ' images'}${unitTotalLabel(value)}${batch?.dimensions ?? ''}${value.dpi !== undefined ? ` at ${value.dpi} DPI` : ''}; root ${displayResourceRoot(value)})`;
  const notes = formatNoteLines(value.notes, { image: true }).map(line => escapeLine(line));
  if (value.panels) notes.push(`(Overview: ${value.panels.length} panels in reading order. Request one page or smaller range for detail)`);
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
  const batch = pageBatch(value);
  const blocks: ContentBlock[] = [{ type: 'text', text: docioImageHeaderText(value, batch) }];
  if (value.images.length === 1) {
    blocks.push(imageBlock(value.images[0]!));
    return blocks;
  }
  for (const item of value.images) {
    const route = location(value, item, true);
    const size = batch && !batch.dimensions ? `, ${item.image.width}x${item.image.height} px` : '';
    const line = batch ? `(${batch.unitKind} ${item.label.index}${size}; ${escapeLine(route)})`
      : itemDescription(item, false, undefined, route);
    if (/[\r\n\u2028\u2029]/u.test(line)) {
      throw new TypeError('Image presentation contains an unescaped line boundary.');
    }
    blocks.push({ type: 'text', text: line });
    blocks.push(imageBlock(item));
  }
  return blocks;
}
