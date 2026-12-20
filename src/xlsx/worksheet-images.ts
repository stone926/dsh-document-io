import type { WorkbookCell, WorksheetDrawingPicture } from '../grid-types.js';
import { captionedMarker, pictureCaption, type PictureCaption } from '../office/object-caption.js';
import { displayRoute } from '../resource-uri.js';
import { escapeHtml } from '../resource-projection-utils.js';

export interface SheetImage {
  route?: string;
  caption?: PictureCaption;
  position?: string;
}

export interface WorksheetImageLine {
  line: number;
  route: string;
  label: string;
  inline: boolean;
}

export function cellPicture(cell?: WorkbookCell): SheetImage | undefined {
  const image = cell?.richImage;
  if (!image || !cell || (cell.kind !== 'blank' && cell.kind !== 'missing' && cell.kind !== 'error' && Object.hasOwn(cell, 'value'))) return;
  return { route: image.route, caption: pictureCaption({ description: image.alt }) };
}

// Group only repeated placements of the same bound resource with the
// same description. Keep an individual record for each unavailable asset.
export function drawingPictures(pictures: WorksheetDrawingPicture[]) {
  const groups = new Map<string, { image: SheetImage; sources: WorksheetDrawingPicture[] }>();
  for (const [i, item] of pictures.entries()) {
    const caption = pictureCaption(item), route = item.figureRoute;
    const key = route ? JSON.stringify([route, caption, !!item.hidden]) : String(i);
    const entry = groups.get(key) ?? { image: { route, caption }, sources: [] };
    entry.sources.push(item);
    groups.set(key, entry);
  }
  for (const { image, sources } of groups.values()) {
    const areas = sources.slice(0, 6).map(item => item.range ?? (item.anchor === 'absolute' ? 'absolute position' : 'position unknown'));
    const extra = sources.length - areas.length;
    image.position = areas.join(', ') + (extra ? ' (+' + extra + ' more)' : '') + (sources[0]!.hidden ? ' · hidden' : '');
  }
  return groups.values();
}

export function worksheetImageMarker(image: SheetImage, width = Infinity) {
  const address = image.route && displayRoute(image.route, 'read_image');
  const head = address ? 'image ' + address : 'image';
  const location = image.position;
  const marker = captionedMarker([head, location].filter(Boolean).join(' · '), image.caption, width);
  if (marker.length <= width) return marker;
  const plain = '[' + head + ']';
  if (plain.length <= width) return plain;
  if (location && location.length + 8 <= width) return '[image ' + location + ']';
  return '[image]';
}

export function worksheetImageLine(image: SheetImage, line: number, text: string): WorksheetImageLine | undefined {
  const route = image.route;
  if (!route) return;
  return { line, route, label: image.caption?.text ?? image.position ?? 'cell image', inline: text.includes(displayRoute(route, 'read_image')) };
}

function safe(value: string) {
  return escapeHtml(value).replaceAll('|', '&#124;');
}

// A selected worksheet can place the same PNG more than once. Asset
// collection is by route, while rendering is by occurrence and cell.
export function portablePicture(image: SheetImage, assets?: ReadonlyMap<string, string>, format: 'html' | 'markdown' = 'html') {
  const asset = image.route && assets?.get(image.route);
  if (!asset) {
    const summary = safe(worksheetImageMarker(image));
    return format === 'html' ? summary : summary.replace(/[\[\]`*_\\]/gu, token => '\\' + token);
  }
  const label = safe(image.caption?.text ?? 'image');
  const file = safe(asset);
  if (format === 'markdown') {
    const alt = label.replace(/[\\`\[\]]/gu, token => '\\' + token);
    return (image.position ? safe(image.position) + ' · ' : '') + `![${alt}](${file})`;
  }
  const picture = `<img src="${file}" alt="${label}">`;
  return image.position ? `<figure>${picture}<figcaption>${safe(image.position)}</figcaption></figure>` : picture;
}
