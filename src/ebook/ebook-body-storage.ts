import { isReadingHeading } from '../reading-navigation.js';
import { tableContextNumbers } from '../resource-window.js';
import { loadLines, loadContextLines, sliceStoredLines, storeLines } from '../stored-lines.js';
import type { ResourceRegistry } from '../resource-registry.js';
import type { PublishedResource, ResourceState, TextResource } from '../resource-types.js';

function keepReadingBoundaries(resource: TextResource) {
  resource.blocks = (resource.blocks ?? []).flatMap(block => {
    const heading = isReadingHeading(block);
    const table = block.mapping?.startsWith('source-table-');
    const marked = Boolean(block.generated && block.marker);
    return heading || table || marked ? [{ startLine: block.startLine, endLine: block.endLine,
      ...(heading && { heading: true }),
      ...(marked && { generated: true, marker: block.marker }),
      ...(table && { mapping: block.mapping, ...(block.tableWindow && { tableWindow: block.tableWindow }) }) }] : [];
  });
}

export async function freezeEbookBody(registry: ResourceRegistry, state: ResourceState, root: TextResource,
  resources: [string, PublishedResource][], signal?: AbortSignal) {
  if (root.lines.length < 1024 && (root.blocks?.length ?? 0) < 1024 &&
    root.lines.reduce((sum, line) => sum + line.length, 0) <= 128 * 1024) return;
  const index = await storeLines(registry, state, root.lines, signal);
  const starts = new Map<number, number>();
  for (const block of root.blocks ?? []) for (const location of block.locations ?? []) {
    if (location.section !== undefined && !starts.has(location.section)) starts.set(location.section, block.startLine);
  }
  for (const [route, resource] of resources) {
    const section = /^sections\/(\d+)\/reading\.txt$/.exec(route);
    if (!section || resource.type !== 'text') continue;
    const start = starts.get(Number(section[1]));
    if (start !== undefined) {
      resource.storedLines = sliceStoredLines(index, start, resource.lines.length);
      resource.lines = [];
    }
    keepReadingBoundaries(resource);
  }
  root.storedLines = index;
  root.lines = [];
  keepReadingBoundaries(root);
}

export async function materializeEbookBody(registry: ResourceRegistry, state: ResourceState, resource: TextResource,
  window?: { offset: number; limit: number; maxBytes?: number }, signal?: AbortSignal): Promise<TextResource> {
  const index = resource.storedLines;
  if (!index) return resource;
  const lines = await loadLines(registry, state, index, window?.offset, window?.limit, signal, window?.maxBytes);
  if (!window) return { ...resource, lines };
  const numbers = tableContextNumbers(resource, window.offset, index.total);
  const context = await loadContextLines(registry, state, index, numbers, signal);
  return { ...resource, lines, lineWindow: { start: window.offset, total: index.total,
    ...(context.length && { context }) } };
}
