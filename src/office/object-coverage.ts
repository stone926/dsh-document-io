import type { PptxShapeNode, PptxPage } from '../pptx/pptx-types.js';
import type { WorkbookIR } from '../grid-types.js';
import type { WordGraph } from '../word/word-types.js';
import type { XmlNode } from '../word/word-xml.js';

type Frequencies = Record<string, number>;
type Relationship = { id: string; type: string; external: boolean; part?: string };
const visualRelationships = new Set(['image', 'video', 'audio', 'media', 'chart', 'chartEx', 'chartUserShapes',
  'drawing', 'vmlDrawing', 'diagramData', 'diagramDrawing', 'oleObject', 'package', 'ink', 'customXml', 'model3d',
  'pivotTable', 'pivotCacheDefinition', 'slicer', 'slicerCache', 'Timeline', 'TimelineCache']);

export function countKind(counts: Frequencies, key: string, amount = 1) {
  if (amount) Object.defineProperty(counts, key, { value: (Object.hasOwn(counts, key) ? counts[key]! : 0) + amount,
    enumerable: true, configurable: true, writable: true });
}

// Existence in an archive, use by the selected branch and successful
// extraction are separate facts. External targets remain opaque.
export function relationshipEvidence(relations: Iterable<Relationship>, used: ReadonlySet<string>, exists: (part: string) => boolean) {
  const result: { id: string; kind: string; state: string; part?: string; referenced: boolean }[] = [];
  const seen = new Set<string>();
  for (const { id, type, part, external } of relations) {
    const kind = type.slice(type.lastIndexOf('/') + 1);
    seen.add(id);
    if (!visualRelationships.has(kind)) continue;
    const referenced = used.has(id);
    const state = external ? 'external' : !part || !exists(part) ? 'missing-part' : referenced ? 'referenced' : 'unclaimed';
    result.push({ id, kind, state, referenced, ...(!external && part && { part }) });
  }
  for (const id of used) if (!seen.has(id)) result.push({ id, kind: 'unknown', state: 'missing-relationship', referenced: true });
  return result;
}

export type RelationEvidence = ReturnType<typeof relationshipEvidence>;

interface ShapeEvidence {
  order: number;
  id: number;
  kind: string;
  parent?: number;
  hidden?: true;
  viewport: 'inside' | 'partial' | 'outside' | 'unknown';
  bounds?: PptxShapeNode['box'];
  references?: string[];
}

export interface SlideInventory {
  shapes: ShapeEvidence[];
  relationships: RelationEvidence;
}

function referenceIds(element: XmlNode, ids: Set<string>) {
  for (let i = 0; i < element.attrs.length; i += 2) {
    const attr = element.attrs[i]!, colon = attr.indexOf(':');
    if (colon <= 0 || !element.scope.get(attr.slice(0, colon))?.endsWith('/relationships')) continue;
    const id = element.attrs[i + 1];
    if (id) ids.add(id);
  }
  for (const child of element.children) referenceIds(child, ids);
}

export function visibility(shape: Pick<PptxShapeNode, 'box'>, size: PptxPage['size']): ShapeEvidence['viewport'] {
  if (!shape.box || !size || !(size.width > 0 && size.height > 0) || !shape.box.every(Number.isFinite)) return 'unknown';
  const [l, t, r, b] = shape.box;
  if (l >= r || t >= b) return 'unknown';
  if (r <= 0 || b <= 0 || l >= size.width || t >= size.height) return 'outside';
  return l < 0 || t < 0 || r > size.width || b > size.height ? 'partial' : 'inside';
}

export function slideInventory(shapes: PptxShapeNode[], size: PptxPage['size'], relations: Iterable<Relationship>,
  exists: (part: string) => boolean, alternateSource?: (element: XmlNode) => string | undefined): SlideInventory {
  const used = new Set<string>();
  const instances: ShapeEvidence[] = [];
  const visit = (items: readonly PptxShapeNode[], parent?: number) => {
    for (const shape of items) {
      const refs = new Set<string>();
      if (!shape.isGroup) referenceIds(shape.element, refs);
      const source = alternateSource?.(shape.element);
      if (source) refs.add(source);
      for (const id of refs) used.add(id);
      const order = instances.length + 1;
      instances.push({ order, id: shape.shapeId, kind: shape.element.local, parent, hidden: shape.hidden,
        viewport: visibility(shape, size), ...(shape.box && { bounds: shape.box }), ...(refs.size && { references: [...refs] }) });
      if (shape.children.length) visit(shape.children, order);
    }
  };
  visit(shapes);
  return { shapes: instances, relationships: relationshipEvidence(relations, used, exists) };
}

function containerSummary(total: number, checked: number, basis: string) {
  return {
    basis, containers: { total, checked, unexpanded: Math.max(0, total - checked) },
    instances: 0, hidden: 0, kinds: {} as Frequencies, relationships: {} as Frequencies,
  };
}

export function presentationCoverage(pages: readonly PptxPage[], total: number) {
  const checked = pages.filter(page => page.inventory);
  const summary = containerSummary(total, checked.length, 'selected slide shape trees');
  const viewport: Frequencies = {};
  let timingNodes = 0, linked = 0, unresolved = 0;
  for (const page of checked) {
    timingNodes += page.timing?.nodes.length ?? 0;
    linked += page.shapeGraph?.edges.filter(e => !e.inferred).length ?? 0;
    unresolved += page.shapeGraph?.unresolved.length ?? 0;
    for (const item of page.inventory!.shapes) {
      countKind(summary.kinds, item.kind);
      countKind(viewport, item.viewport);
      summary.instances++;
      if (item.hidden || page.hidden) summary.hidden++;
    }
    for (const rel of page.inventory!.relationships) countKind(summary.relationships, rel.state);
  }
  return { ...summary, viewport, timingNodes, linked, unresolved };
}

export function workbookObjectCoverage(book: WorkbookIR, total = book.sheets.length) {
  const checked = book.sheets.filter(sheet => sheet.expanded);
  const summary = containerSummary(total, checked.length, 'drawing anchors and sheet objects in expanded sheets');
  const dispositions: Frequencies = {};
  let outsideSelection = 0;
  for (const sheet of checked) {
    for (const item of sheet.objects ?? []) {
      countKind(dispositions, item.coverage);
      const drawing = item.drawing?.inventory;
      if (!drawing) {
        summary.instances++;
        countKind(summary.kinds, item.type);
        continue;
      }
      outsideSelection += drawing.outsideSelection;
      for (const [kind, amount] of Object.entries(drawing.kinds)) {
        summary.instances += amount;
        countKind(summary.kinds, kind, amount);
      }
      summary.hidden += sheet.state && sheet.state !== 'visible' ? Object.values(drawing.kinds).reduce((sum, n) => sum + n, 0) : drawing.hidden;
      for (const rel of drawing.relationships) countKind(summary.relationships, rel.state);
    }
  }
  return { ...summary, dispositions, outsideSelection };
}

export function wordObjectCoverage(graph: WordGraph) {
  const summary = containerSummary(graph.stories.length, graph.stories.length, 'indexed Word stories and drawing objects');
  const disposition: Frequencies = {};
  const kinds = new Set(['drawing', 'picture', 'object', 'ole', 'equation', 'textbox', 'table']);
  let inkTraces = 0, connectors = 0, shapes = 0;
  for (const object of graph.objects) {
    if (!kinds.has(object.kind)) continue;
    summary.instances++;
    countKind(summary.kinds, object.kind);
    if (object.attributes.hidden || object.attributes.excludedFromDefault) summary.hidden++;
    const ink = object.attributes.ink as { traces?: number } | undefined;
    const canvas = object.attributes.canvas as { nodes: unknown[]; connectors: unknown[] } | undefined;
    inkTraces += ink?.traces ?? 0;
    connectors += canvas?.connectors.length ?? 0;
    shapes += canvas?.nodes.length ?? 0;
    countKind(disposition, String(object.attributes.disposition ?? 'indexed'));
  }
  const inventory = graph.inventory as { parts?: { name: string; disposition: string }[]; relationships?: Relationship[];
    branches?: unknown[] } | undefined;
  const parts: Frequencies = {};
  const known = new Set(inventory?.parts?.map(part => part.name));
  for (const part of inventory?.parts ?? []) countKind(parts, part.disposition);
  for (const rel of inventory?.relationships ?? []) {
    if (!visualRelationships.has(rel.type.slice(rel.type.lastIndexOf('/') + 1))) continue;
    countKind(summary.relationships, rel.external ? 'external' : rel.part && known.has(rel.part) ? 'internal' : 'missing-part');
  }
  return { ...summary, disposition, inkTraces, canvas: { shapes, connectors },
    ...(inventory && { parts, compatibilityBlocks: inventory.branches?.length }) };

}
