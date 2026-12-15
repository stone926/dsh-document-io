import { IMAGE_RESOURCE_LEAF, IMAGE_RESOURCE_LEAF_PATTERN } from '../resource-uri.js';
import type { ReadingLine } from '../read-window-types.js';

export const wordObjectImageRoute = (objectRoute: string) => `${objectRoute}/${IMAGE_RESOURCE_LEAF}`;

export const wordLayoutImageRoute = (page: number) => `layout/pages/${page}/${IMAGE_RESOURCE_LEAF}`;

export function wordLayoutPageIntro(page: number, native: boolean) {
  const layer = native ? 'native text in extractor order' : 'text layer of the rendered page';
  return `Derived Office layout page ${page}; ${layer}; source-object mapping unknown`;
}

export function wordLayoutTextPage(route: string) {
  const match = /^layout\/pages\/([1-9]\d*)\/(reading\.txt|native\.txt|diagnostics\.json)$/u.exec(route);
  if (!match) return;
  return { page: Number(match[1]), native: match[2] === 'native.txt', diagnostics: match[2] === 'diagnostics.json' };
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
