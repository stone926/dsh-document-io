import type { ShapeGraph } from '../office/shape-graph.js';
import type { PptxStructure } from './pptx-types.js';

// Local figure ordinals are shared with the page. The embedded object
// and its optional poster can have different identities in the package.
export function nameGraphFigures(graph: ShapeGraph, structure: PptxStructure) {
  const hidden = new Set(structure.texts.map(item => item.media?.previewPicture).filter(Boolean));
  const byOwner = new Map<string, number | undefined>();
  for (const picture of structure.pictures) {
    if (picture.content_layer !== 'body' || picture.equationPreview || hidden.has(picture.self_ref)) continue;
    const key = picture.sourceObject;
    byOwner.set(key, byOwner.has(key) ? undefined : picture.sourceOrdinal);
  }
  for (const node of graph.nodes) {
    const figure = byOwner.get(node.sourceObject);
    if (figure && !node.text && !node.hidden) node.figure = figure;
  }
}
