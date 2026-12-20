import { arrowRelation, type ShapeConnector, type ShapeEdge } from '../office/shape-graph.js';
import { dashed } from '../office/shape-connections.js';
import { diagramKeys, hasSlideRelations, shapeName } from '../office/shape-reading.js';
import type { SlideTiming, TimingSubject } from './pptx-timing.js';
import type { PptxPage } from './pptx-types.js';

function freeStroke(edge: ShapeConnector, position?: string) {
  const relation = arrowRelation(edge.head, edge.tail);
  const type = relation === '--' ? 'line' : relation === '<->' ? 'two-way arrow' : 'arrow';
  let angle: string | undefined;
  if (edge.segment && (relation === '->' || relation === '<-')) {
    const [x, y, u, v] = edge.segment, dx = (u - x) * (relation === '<-' ? -1 : 1), dy = (v - y) * (relation === '<-' ? -1 : 1);
    if (dx || dy) angle = '→↘↓↙←↖↑↗'[(Math.round(Math.atan2(dy, dx) * 4 / Math.PI) + 8) % 8];
  }
  return [position, edge.stroke, dashed(edge) && 'dashed', type, angle].filter(Boolean).join(' ');
}

// Timing and the relations leaf use the same local keys even when a
// narrow view changes the presentation from Mermaid to a row legend.
export function bindDiagramTiming(timing: SlideTiming, page: PptxPage, subjects: Record<string, TimingSubject>, width: number,
  locate: (key: string) => TimingSubject | undefined) {
  const graph = page.shapeGraph;
  if (!graph) return;
  const bound = (edge: ShapeConnector | ShapeEdge) => locate(edge.sourceObject)?.kind === 'connector';
  if (!graph.edges.some(bound) && !graph.unresolved.some(bound)
    && !graph.nodes.some(node => !node.text && subjects[node.id])) return;
  const keys = hasSlideRelations(graph) ? diagramKeys(graph, width, page.page_no) : new Map<number, string>();
  const names = new Map<number, string | undefined>();
  const use = (id: number) => {
    const key = keys.get(id);
    if (key) timing.diagramRoute = `slides/${page.page_no}/relations.txt`;
    return key;
  };
  for (const n of graph.nodes) {
    const subject = subjects[n.id];
    if (subject && !subject.unresolved && !subject.hidden && !subject.label && !subject.name && !subject.mediaRoute) {
      subject.diagramKey = use(n.id);
      if (subject.kind === 'shape') subject.kind = shapeName(n);
    }
    names.set(n.id, names.has(n.id) || n.hidden || !n.text || n.text.length > 28 ? undefined : n.text);
  }
  const describe = (id?: number) => {
    if (!id) return '?';
    const key = use(id);
    if (key) return key;
    const label = names.get(id);
    return label ? JSON.stringify(label) : '?';
  };
  const groups: readonly (readonly (ShapeEdge | ShapeConnector)[])[] = [graph.edges, graph.unresolved];
  for (const list of groups) for (const edge of list) {
    if (edge.hidden) continue;
    const subject = locate(edge.sourceObject);
    if (!subject || subject.kind !== 'connector') continue;
    if (!edge.start && !edge.end && !('fromShape' in edge)) {
      subject.line = freeStroke(edge, subject.position);
      continue;
    }
    const explicit = 'fromShape' in edge;
    const first = describe(explicit ? edge.fromShape : edge.start?.id);
    const last = describe(explicit ? edge.toShape : edge.end?.id);
    const relation = explicit ? edge.relation : arrowRelation(edge.head, edge.tail);
    const line = relation === '<-' ? last + '→' + first : first + ({ '->': '→', '<->': '↔', '--': '–' })[relation] + last;
    subject.line = [explicit && edge.inferred && 'inferred', edge.stroke, dashed(edge) && 'dashed', line].filter(Boolean).join(' ');
  }

  // A click may introduce an entire network. Only uniquely bound, visible
  // subjects participate. Free strokes on the same slide are separate.
  if (!timing.diagramRoute || graph.unresolved.some(edge => edge.start || edge.end)) return;
  const links = new Set<string>(), nodes = new Set<string>();
  const ids = new Map(Object.entries(subjects).map(([id, subject]) => [subject, id]));
  for (const edge of graph.edges) {
    if (edge.hidden || edge.inferred || edge.labelShape || edge.inferredLabel) return;
    const line = locate(edge.sourceObject);
    const id = line && ids.get(line);
    if (!id || !line?.line || links.has(id)) return;
    links.add(id);
    for (const endpoint of [edge.fromShape, edge.toShape]) {
      const node = subjects[endpoint];
      if (!node || node.hidden || node.unresolved || !keys.has(endpoint)) return;
      nodes.add(String(endpoint));
    }
  }
  if (nodes.size >= 3) timing.network = { members: [...nodes, ...links], nodes: nodes.size };
}
