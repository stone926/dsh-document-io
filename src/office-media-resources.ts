import type { MediaPart } from './media-containers.js';
import { posix } from 'node:path';
import { mediaPath } from './ooxml-media.js';
import type { PptxStructure } from './pptx-types.js';
import { ref, safeLines, linesByteLength, fail } from './resource-projection-utils.js';
import type { ResourceReference, TextResource } from './resource-types.js';

type MediaFile = { item: MediaPart; path: string; slides?: number[] };
type Limits = { lineWidth: number; maxViewBytes: number };
type Uri = (route: string) => string;
type Resource = [string, TextResource];

function summary({ item, slides }: MediaFile) {
  const name = posix.basename(item.part).replace(/[\u0000-\u001f\u007f-\u009f\u061c\u200e\u200f\u2028-\u202e\u2066-\u2069]+/gu, ' ');
  const location = slides?.length ? (slides.length === 1 ? 'Slide ' : 'Slides ') + slides.join(', ') + ' · ' : '';
  return location + item.kind + ' ' + JSON.stringify(name) + ' (' + item.bytes + ' bytes)';
}

const common = { type: 'text', sealed: true, processedUnits: 1, totalUnits: 1 } as const;
function catalog(files: MediaFile[], uri: Uri, limits: Limits): TextResource {
  const references: ResourceReference[] = [];
  const rows = ['[Use export with format="original" on the listed media resource.]'];
  for (const file of files) {
    const line = rows.push(summary(file) + ' — ' + file.path);
    references.push(ref(uri(file.path), file.item.kind + ' file', 'text', line));
  }
  const { lines } = safeLines(rows, limits.lineWidth, [], { located: references });
  if (linesByteLength(lines) > limits.maxViewBytes) fail('TOO_LARGE', 'Media inventory exceeds the reading budget.');
  return { ...common, alerts: [], lines, references, representation: 'office-media-inventory-v1', selection: 'Embedded media' };
}

function handle(file: MediaFile, limits: Limits): TextResource {
  const lines = safeLines([summary(file), 'Use export with format="original" on this resource to save the media file.'], limits.lineWidth).lines;
  return { ...common, alerts: [], lines, references: [], representation: 'office-media-original-v1', selection: file.path, raw: file.item };
}

export function wordMediaResource(items: MediaPart[], route: string, uri: Uri, limits: Limits) {
  if (!items.length) return;
  const files = items.map((item, i) => ({ item, path: mediaPath(item, i + 1) }));
  if (route === 'media/index.txt') return catalog(files, uri, limits);
  const file = files.find(entry => entry.path === route);
  return file && handle(file, limits);
}

export function presentationMediaResources(raw: PptxStructure, uri: Uri, limits: Limits, page?: number): Resource[] {
  const resources: Resource[] = [];
  const byPart = new Map<string, MediaFile>();
  for (const slide of Object.values(raw.pages ?? {})) {
    if (!slide.media?.length) continue;
    const number = slide.page_no;
    const files = slide.media.map((item, i) => ({ item, path: mediaPath(item, i + 1, number), slides: [number] }));
    for (const file of files) {
      resources.push([file.path, handle(file, limits)]);
      const known = byPart.get(file.item.part);
      if (known) known.slides!.push(number);
      else byPart.set(file.item.part, { ...file, slides: [number] });
    }
    resources.push(['slides/' + number + '/media/index.txt', catalog(files, uri, limits)]);
  }
  if (page === undefined && byPart.size) resources.push(['media/index.txt', catalog([...byPart.values()], uri, limits)]);
  return resources;
}
