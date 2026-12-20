import { wordObjectPath } from './word-routes.js';
import { IMAGE_RESOURCE_LEAF, IMAGE_RESOURCE_LEAF_PATTERN } from '../resource-uri.js';
import type { WordGraph } from './word-types.js';
import type { ReadingLine } from '../read-window-types.js';

type ImageOwner = { route: string; attributes: Record<string, unknown> };

export function wordFigureKey(object: ImageOwner) {
  // A shape with a structured reading owns its image as well. Plain
  // pictures and image-only objects still use the story's figure sequence.
  const { binaryDiagram, vectorLayout, canvas, chart, diagram } = object.attributes;
  if (binaryDiagram || vectorLayout || canvas || chart || diagram) return object.route;
  return object.route.replace(/\/(?:objects|drawings|oles)\/([^/]+)$/u,
    (_, ordinal: string) => '/figures/' + String(object.attributes.figureIndex ?? ordinal));
}

export function wordObjectForKey(graph: WordGraph, key: string) {
  const direct = graph.objects.find(object => object.route === key);
  if (direct || !key.includes('/figures/')) return direct;
  return graph.objects.find(object => wordFigureKey(object) === key);
}

export const wordObjectImageRoute = (object: ImageOwner) => `${wordObjectPath(wordFigureKey(object))}/${IMAGE_RESOURCE_LEAF}`;

export const wordLayoutImageRoute = (page: number) => `layout/pages/${page}/${IMAGE_RESOURCE_LEAF}`;

export function wordLayoutPageIntro(page: number, native: boolean) {
  const layer = native ? 'native text in extractor order' : 'text layer of the rendered page';
  return `Derived Office layout page ${page}; ${layer}; source-object mapping unknown`;
}

export function wordLayoutTextPage(route: string) {
  const match = /^(?:meta\/)?layout\/pages\/([1-9]\d*)\/(reading\.txt|native\.txt|report\.json)$/u.exec(route);
  if (!match) return;
  return { page: Number(match[1]), native: match[2] === 'native.txt', diagnostics: match[2] === 'report.json' };
}

export function needsWordLayoutNote(route: string, first?: ReadingLine | string): boolean {
  const target = wordLayoutTextPage(route);
  return !!target && !target.diagnostics && (typeof first === 'string' || first?.number !== 1
    || first.text !== wordLayoutPageIntro(target.page, target.native));
}

const layoutImageRoute = new RegExp(String.raw`^layout/pages/([1-9]\d*)/${IMAGE_RESOURCE_LEAF_PATTERN}$`);

export function wordLayoutImagePage(route: string) {
  const match = layoutImageRoute.exec(route);
  return match ? Number(match[1]) : undefined;
}
