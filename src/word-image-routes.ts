import { IMAGE_RESOURCE_LEAF, IMAGE_RESOURCE_LEAF_PATTERN } from './resource-uri.js';
import type { ReadingLine } from './read-window-types.js';

export const wordObjectImageRoute = (objectRoute: string) => `${objectRoute}/${IMAGE_RESOURCE_LEAF}`;

export const wordLayoutImageRoute = (page: number) => `layout/pages/${page}/${IMAGE_RESOURCE_LEAF}`;

export function wordLayoutPageIntro(page: number, native: boolean) {
  const layer = native ? 'native text in extractor order' : 'text layer of the rendered page';
  return `Derived Office layout page ${page}; ${layer}; source-object mapping unknown.`;
}

export function needsWordLayoutNote(route: string, first?: ReadingLine | string): boolean {
  const page = /^layout\/pages\/([1-9]\d*)\/(reading|native)\.txt$/u.exec(route);
  return !!page && (typeof first === 'string' || first?.number !== 1
    || first.text !== wordLayoutPageIntro(Number(page[1]), page[2] === 'native'));
}

const layoutImageRoute = new RegExp(String.raw`^layout/pages/([1-9]\d*)/${IMAGE_RESOURCE_LEAF_PATTERN}$`);

export function wordLayoutImagePage(route: string) {
  const match = layoutImageRoute.exec(route);
  return match ? Number(match[1]) : undefined;
}
