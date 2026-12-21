import type { ContentBlock } from '@deepseek-ai/dsh-llm';
import { AttachmentId } from '@deepseek-ai/dsh-attachment';
import type { ImageReadItem, ImageReadResult, SourceDto } from '../resource-types.js';
import { escapeLine, quote } from './escape.js';
import { formatNoteLines } from './note-lines.js';
import { displayRoute, parseResourceUri, resourceUri } from '../resource-uri.js';
import { displayResourceRoot, sourceChangeNotes, SOURCE_CHANGE_NOTE } from './header.js';

/** Short, escaped source summary for a multi-source image batch. */
export function imagePathSummary(sources: readonly SourceDto[]): string {
  const counts = new Map<string, number>();
  for (const source of sources) counts.set(source.displayPath, (counts.get(source.displayPath) ?? 0) + 1);
  const labels: string[] = [];
  for (const source of sources) {
    const label = (counts.get(source.displayPath) ?? 0) > 1
      ? `${source.displayPath} (v${source.version ?? '?'})` : source.displayPath;
    if (!labels.includes(label)) labels.push(label);
  }
  if (labels.length <= 4) return labels.join('; ');
  return labels.slice(0, 4).join('; ') + '; (+' + (labels.length - 4) + ' more)';
}

function isMultiSource(value: ImageReadResult): boolean {
  return Boolean(value.sources && value.sources.length > 1);
}

function location(value: ImageReadResult, item: ImageReadItem, relative = false) {
  try {
    const parsed = parseResourceUri(item.resourceUri, { preferImage: true });
    if (parsed.mount !== value.source.mount || parsed.version && parsed.version !== value.source.version) return item.resourceUri;
    const path = displayRoute(parsed.route, 'read_image');
    if (relative) return path;
    return resourceUri(parsed.mount, '', parsed.version ?? value.source.version) + '/' + path;
  } catch { return item.resourceUri; }
}

// A multi-source batch has no single Base. Name the matched source's version
// explicitly so every item location stays unambiguous.
function pinnedLocation(value: ImageReadResult, item: ImageReadItem): string {
  try {
    const parsed = parseResourceUri(item.resourceUri, { preferImage: true });
    const source = value.sources?.find(candidate => candidate.mount === parsed.mount
      && (parsed.version === undefined || candidate.version === parsed.version));
    if (!source || source.mount !== parsed.mount) return item.resourceUri;
    const path = displayRoute(parsed.route, 'read_image');
    const version = parsed.version ?? source.version;
    return version !== undefined ? resourceUri(parsed.mount, '', version) + '/' + path : resourceUri(parsed.mount, '') + '/' + path;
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
  if (isMultiSource(value)) return undefined;
  const first = value.images[0];
  if (value.images.length < 2 || !first || !value.unitTotal) return undefined;
  const { unitKind } = first.label;
  if (unitKind !== 'page' && unitKind !== 'slide') return undefined;
  if (!value.images.every(({ label }) => label.unitKind === unitKind && label.evidence === 'rendered page'
    && label.total === value.unitTotal && label.index !== undefined && !label.range && !label.sheet)) return undefined;
  const { width, height } = first.image;
  const uniform = value.images.every(({ image }) => image.width === width && image.height === height);
  return { unitKind, dimensions: uniform ? `, ${width}x${height} px each` : '' };
}

function imageChangeNotes(value: ImageReadResult): string[] {
  if (!isMultiSource(value)) return sourceChangeNotes(value);
  const notes: string[] = [];
  if (value.sourceChanged) {
    notes.push(SOURCE_CHANGE_NOTE);
    if (value.versionHistoryHelp) {
      for (const source of value.sources ?? []) {
        const history = quote(resourceUri(source.mount, 'versions'));
        notes.push(`(List versions with query=${history}. Append /N to that URI to read version N)`);
      }
    }
  }
  return notes;
}

function docioImageHeaderText(value: ImageReadResult, batch: ReturnType<typeof pageBatch>): string {
  const multi = isMultiSource(value);
  const header = value.images.length === 1
    ? itemDescription(value.images[0]!, true, value.dpi, multi ? pinnedLocation(value, value.images[0]!) : location(value, value.images[0]!))
    : multi
      ? `(${escapeLine([...new Set((value.sources ?? []).map(source => source.format))].join(', '))} rendered ${value.images.length} images from ${value.sources!.length} sources${value.dpi !== undefined ? ` at ${value.dpi} DPI` : ''}; root ${displayResourceRoot(value)})`
      : `(${escapeLine(value.source.format)} rendered ${value.images.length}${batch ? '' : ' images'}${unitTotalLabel(value)}${batch?.dimensions ?? ''}${value.dpi !== undefined ? ` at ${value.dpi} DPI` : ''}; root ${displayResourceRoot(value)})`;
  const notes = formatNoteLines(value.notes, { image: true }).map(line => escapeLine(line));
  if (value.panels) notes.push(`(Overview: ${value.panels.length} panels in reading order. Request one page or smaller range for detail)`);
  const envelope = [
    '<path>' + escapeLine(multi ? imagePathSummary(value.sources!) : value.source.displayPath, { embedded: true }) + '</path>',
    '<type>image</type>',
    '<content>', ...imageChangeNotes(value), header, ...notes, '</content>',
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
  const multi = isMultiSource(value);
  const blocks: ContentBlock[] = [{ type: 'text', text: docioImageHeaderText(value, batch) }];
  if (value.images.length === 1) {
    blocks.push(imageBlock(value.images[0]!));
    return blocks;
  }
  for (const item of value.images) {
    if (multi) {
      // A multi-source batch has no single Base root, so every item carries its
      // own source-qualified, version-pinned location and its own format.
      const line = itemDescription(item, true, undefined, pinnedLocation(value, item));
      if (/[\r\n\u2028\u2029]/u.test(line)) {
        throw new TypeError('Image presentation contains an unescaped line boundary.');
      }
      blocks.push({ type: 'text', text: line });
      blocks.push(imageBlock(item));
      continue;
    }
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
