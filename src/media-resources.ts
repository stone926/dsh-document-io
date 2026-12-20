import type { MediaPart } from './image/media-containers.js';
import { objectCaption, shortCaption } from './office/object-caption.js';
import { posix } from 'node:path';
import { mediaPath } from './image/media-containers.js';
import type { PptxStructure } from './pptx/pptx-types.js';
import { EXPORT_ORIGINAL, ref, safeLines, linesByteLength, fail } from './resource-projection-utils.js';
import type { ResourceReference, TextResource } from './resource-types.js';

type MediaFile = { item: MediaPart; path: string; slides?: number[]; caption?: string };
type Limits = { lineWidth: number; maxViewBytes: number };
type Uri = (route: string) => string;
type Resource = [string, TextResource];

function summary({ item, slides, caption }: MediaFile) {
  const base = posix.basename(item.part);
  const stem = base.slice(0, -(item.extension.length + 1));
  const name = caption ?? (/^(?:audio|video|media|sound)$/iu.test(stem) ? undefined : objectCaption(stem));
  const location = slides?.length ? (slides.length === 1 ? 'Slide ' : 'Slides ') + slides.join(', ') + ' · ' : '';
  return location + item.kind + (name ? ' ' + JSON.stringify(shortCaption(name, 240)) : '') + ' (' + item.bytes + ' bytes)';
}

const common = { type: 'text', sealed: true, processedUnits: 1, totalUnits: 1 } as const;
function catalog(files: MediaFile[], uri: Uri, limits: Limits): TextResource {
  const references: ResourceReference[] = [];
  const rows: string[] = files.some(file => !file.item.unavailable) ? [`[${EXPORT_ORIGINAL} on a listed file]`] : [];
  for (const file of files) {
    if (file.item.unavailable) {
      rows.push(summary(file) + ' · ' + file.item.unavailable);
      continue;
    }
    const line = rows.push(summary(file) + ' — ' + file.path);
    references.push(ref(uri(file.path), file.item.kind + ' file', 'text', line));
  }
  const { lines } = safeLines(rows, limits.lineWidth, [], { located: references });
  if (linesByteLength(lines) > limits.maxViewBytes) fail('TOO_LARGE', 'Media inventory exceeds the reading budget.');
  return { ...common, alerts: [], lines, references, itemCount: files.length, representation: 'embedded-media-inventory', selection: 'Embedded media' };
}

function handle(file: MediaFile, limits: Limits): TextResource {
  const lines = safeLines([summary(file) + ' · ' + EXPORT_ORIGINAL], limits.lineWidth).lines;
  return { ...common, alerts: [], lines, references: [], representation: 'embedded-media-original', selection: file.path, raw: file.item };
}

class MediaCaptions {
  private readonly captions = new Map<string, string | null>();

  add(route: unknown, value: unknown) {
    if (typeof route !== 'string' || !route || typeof value !== 'string' || !value) return;
    this.captions.set(route, this.captions.has(route) && this.captions.get(route) !== value ? null : value);
  }

  file(item: MediaPart, index: number, slide?: number): MediaFile {
    const path = mediaPath(item, index, slide);
    return { item, path, ...(slide && { slides: [slide] }), caption: this.captions.get(path) ?? undefined };
  }
}

export function packageMediaResources(items: MediaPart[], uri: Uri, limits: Limits, pictures: Record<string, unknown>[]): Resource[] {
  if (!items.length) return [];
  const captions = new MediaCaptions();
  for (const picture of pictures) captions.add(picture.mediaRoute, picture.mediaCaption);
  const files = items.map((item, i) => captions.file(item, i + 1));
  return [['media/index.txt', catalog(files, uri, limits)], ...files.filter(file => !file.item.unavailable).map((file): Resource => [file.path, handle(file, limits)])];
}

export function wordMediaResource(items: MediaPart[], route: string, uri: Uri, limits: Limits) {
  if (!items.length) return;
  const files = items.map((item, i) => ({ item, path: mediaPath(item, i + 1) }));
  if (route === 'media/index.txt') return catalog(files, uri, limits);
  const file = files.find(entry => entry.path === route);
  return file && !file.item.unavailable ? handle(file, limits) : undefined;
}

export function presentationMediaResources(raw: PptxStructure, uri: Uri, limits: Limits, page?: number): Resource[] {
  const resources: Resource[] = [];
  const byPart = new Map<string, MediaFile>();
  const captions = new MediaCaptions();
  for (const { media, content_layer } of raw.texts ?? []) {
    if (content_layer === 'body') captions.add(media?.route, media?.caption?.text);
  }
  for (const slide of Object.values(raw.pages ?? {})) {
    if (!slide.media?.length) continue;
    const number = slide.page_no;
    const files = slide.media.map((item, i) => captions.file(item, i + 1, number));
    for (const file of files) {
      if (!file.item.unavailable) resources.push([file.path, handle(file, limits)]);
      const known = byPart.get(file.item.part);
      if (known) {
        known.slides!.push(number);
        if (known.caption !== file.caption) delete known.caption;
      } else byPart.set(file.item.part, { ...file, slides: [number] });
    }
  }
  if (page === undefined && byPart.size) resources.push(['media/index.txt', catalog([...byPart.values()], uri, limits)]);
  return resources;
}
