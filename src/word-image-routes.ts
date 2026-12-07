import { IMAGE_RESOURCE_LEAF, IMAGE_RESOURCE_LEAF_PATTERN } from './resource-uri.js';

export const wordObjectImageRoute = (objectRoute: string) => `${objectRoute}/${IMAGE_RESOURCE_LEAF}`;

export const wordLayoutImageRoute = (page: number) => `layout/pages/${page}/${IMAGE_RESOURCE_LEAF}`;

const layoutImageRoute = new RegExp(String.raw`^layout/pages/([1-9]\d*)/(?:renders/[1-9]\d*/)?${IMAGE_RESOURCE_LEAF_PATTERN}$`);

export function wordLayoutImagePage(route: string) {
  const match = layoutImageRoute.exec(route);
  return match ? Number(match[1]) : undefined;
}
