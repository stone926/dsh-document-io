import { CONTINUATION_PREFIX } from '../inline-markup.js';
import { slideFieldRoute } from '../office/shape-labels.js';
import type { ResourceState, TextResource } from '../resource-types.js';
import { diagramHeader } from './pptx-timing-reading.js';

// Each field block owns one complete logical row. A split row in a narrow
// view must count once when skipping the prefix already on the slide.
function fieldRows(source: TextResource, skip: number) {
  const rows: string[] = [];
  const blocks = source.blocks ?? [];
  for (let i = skip; i < blocks.length; i++) {
    const { startLine, endLine } = blocks[i]!;
    let row = source.lines[startLine - 1]!;
    for (let j = startLine; j < endLine; j++) {
      const next = source.lines[j]!;
      row += next.startsWith(CONTINUATION_PREFIX) ? next.slice(CONTINUATION_PREFIX.length) : next;
    }
    rows.push(row);
  }
  return rows;
}

// Only a typed marker from the slide reader can introduce another field.
// An authored address (even a verbatim copy of a marker) stays literal.
export function* slideDetails(state: ResourceState, resource: TextResource) {
  const expanded = new Set<number>();
  for (const block of resource.blocks ?? []) {
    if (block.previewLabelOffset) {
      const startLine = block.startLine + block.previewLabelOffset, rows: string[] = [];
      for (const line of resource.lines.slice(startLine - 1, block.endLine)) {
        if (rows.length && line.startsWith(CONTINUATION_PREFIX)) rows[rows.length - 1] += line.slice(CONTINUATION_PREFIX.length);
        else rows.push(line);
      }
      if (rows.length) yield { block: { ...block, startLine }, field: 'inline' as const, rows };
      continue;
    }
    if (block.slideDiagram === 'inline') {
      yield { block, field: 'inline' as const, rows: resource.lines.slice(block.startLine - 1, block.endLine) };
      continue;
    }
    const detail = block.slideDetail, page = block.locations?.[0]?.page;
    if (!detail || !page || !block.generated || block.label !== 'object_marker') continue;
    const source = state.resources[slideFieldRoute(page, detail.field)];
    if (!source || source.type === 'image' || source.representation !== 'document-fields') continue;
    const rows = fieldRows(source, detail.field === 'relations' ? detail.inlineRows : 0);
    if (detail.field === 'timing') {
      // Animation targets refer to the graph in this very slide.
      const i = rows.indexOf(diagramHeader(slideFieldRoute(page, 'relations')));
      if (i >= 0) rows.splice(i, 1);
    }
    if (!rows.length) continue;
    if (detail.field === 'relations') expanded.add(page);
    yield { block, field: detail.field, rows };
  }
  if (!expanded.size) return;
  for (const block of resource.blocks ?? []) {
    const page = block.locations?.[0]?.page;
    if (!page || !expanded.has(page) || block.slideDiagram !== 'label') continue;
    yield { block, field: 'covered' as const, rows: [] };
  }
}
