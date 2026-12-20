import { gridComponent } from './shape-grid.js';
import { nearbyText, nodeLayout } from './shape-layout.js';
import { shapePanels } from './shape-panels.js';
import { captionedRows } from './shape-row-captions.js';
import { boxPaths } from './shape-box-paths.js';
import { shapeLegend } from './shape-legend.js';
import { counted, detailMarker, packed, quoted, slideFieldRoute } from './shape-labels.js';
import { renderConnectionsMermaid, type ExplicitGraphEdge } from '../mermaid-projection.js';
import type { ShapeGraph, ShapeNode } from './shape-graph.js';
import { connectedLines, dashed, edgeLabel, inferredHeading, partialLines, unboundLines } from './shape-connections.js';
import { readingOrder, readingRows } from './office-reading-order.js';

const MAX_INLINE_DIAGRAM_CHARS = 2000;

function fitsInline(lines: string[], width: number) {
  return lines.every(line => line.length <= width) && lines.join('\n').length <= MAX_INLINE_DIAGRAM_CHARS;
}

interface ReadingOptions {
  width?: number;
  /** Surrounding slide text is already available in its own reading. */
  slide?: number;
}

function indexGraph(graph: ShapeGraph) {
  const nodes = new Map<number, ShapeNode | null>();
  for (const node of graph.nodes) nodes.set(node.id, nodes.has(node.id) ? null : node);
  const endpoints = new Set<number>(), labels = new Set<number>();
  for (const edge of graph.edges) {
    endpoints.add(edge.fromShape);
    endpoints.add(edge.toShape);
    if (edge.labelShape !== undefined) labels.add(edge.labelShape);
  }
  const partial = new Set<number>();
  for (const edge of graph.unresolved) {
    for (const end of [edge.start, edge.end]) if (end && nodes.get(end.id)) partial.add(end.id);
  }
  const bound = (n: ShapeNode) => endpoints.has(n.id) || partial.has(n.id);
  const connected = graph.nodes.filter(bound);
  const other = graph.nodes.filter(n => !bound(n) && !labels.has(n.id));
  const strokes = new Set<string>();
  for (const list of [graph.edges, graph.unresolved]) for (const edge of list) if (edge.stroke) strokes.add(edge.stroke);
  return { nodes, endpoints, labels, partial, connected, other, colors: strokes.size > 1 };
}
type Index = ReturnType<typeof indexGraph>;

const geometryNames: Record<string, string> = {
  rect: 'rectangle', roundRect: 'rounded rectangle', ellipse: 'ellipse', diamond: 'diamond', can: 'cylinder',
  hexagon: 'hexagon', parallelogram: 'parallelogram', pic: 'picture', textbox: 'text box', graphicFrame: 'frame',
  flowChartDecision: 'decision', flowChartProcess: 'process', flowChartTerminator: 'terminal',
  flowChartInputOutput: 'input/output', flowChartPredefinedProcess: 'subprocess', flowChartDocument: 'document',
  flowChartPreparation: 'preparation', flowChartConnector: 'ellipse', flowChartMagneticDisk: 'disk',
};

export function shapeName({ geometry }: ShapeNode): string {
  return geometry && Object.hasOwn(geometryNames, geometry) ? geometryNames[geometry]! : 'shape';
}
function caption(node: ShapeNode): string {
  return [node.text?.trim() || node.overlay || node.figure && 'figure ' + node.figure, node.range, node.hidden && 'hidden'].filter(Boolean).join(' · ');
}
// Choose a reading orientation from connected neighbours. Long return
// edges and extra title boxes should not rotate an otherwise vertical tree.
function direction(graph: ShapeGraph, { nodes }: Index) {
  let vertical = 0, horizontal = 0;
  for (const edge of graph.edges) {
    const a = nodes.get(edge.fromShape)?.box, b = nodes.get(edge.toShape)?.box;
    if (!a || !b) continue;
    const dy = Math.abs(a[1] + a[3] - b[1] - b[3]), dx = Math.abs(a[0] + a[2] - b[0] - b[2]);
    if (dy > dx) vertical++;
    if (dx > dy) horizontal++;
  }
  if (vertical === horizontal) return graph.nodes.some(n => n.geometry?.startsWith('flowChart')) ? 'TD' : 'LR';
  return vertical > horizontal ? 'TD' : 'LR';
}

// A diagram has one connected representation. Keep inferred and explicit
// relationships distinct, even where they use the same nodes.
function mermaid(source: ShapeGraph, original: Index, width: number, slide?: number) {
  const grid = slide ? gridComponent(source) : undefined;
  const graph = grid?.rest ?? source, index = grid ? indexGraph(graph) : original;
  if (!graph.edges.length || graph.edges.some(edge => !!edge.inferred !== !!graph.edges[0]!.inferred || edge.hidden)) return;
  const visible = new Map<number, { node: ShapeNode; name: string }>();
  let unnamed = 0;
  for (const id of index.endpoints) {
    const node = index.nodes.get(id);
    if (!node) return;
    const name = caption(node) || '[unnamed ' + shapeName(node) + ' ' + ++unnamed + ']';
    visible.set(id, { node, name });
  }
  if (unnamed * 2 > visible.size) return;
  const edges: ExplicitGraphEdge[] = graph.edges.map(edge => {
    const a = visible.get(edge.fromShape)!, b = visible.get(edge.toShape)!;
    return { fromId: String(a.node.id), toId: String(b.node.id), fromText: a.name, toText: b.name,
      fromGeometry: a.node.geometry, toGeometry: b.node.geometry, relation: edge.relation,
      dashed: dashed(edge), label: edgeLabel(edge) };
  });
  const layout = slide ? shapePanels(graph, index.nodes, index.endpoints, index.other, index.partial) : undefined;
  const aliases = new Map<string, string>();
  const lines = renderConnectionsMermaid(edges, { mermaidMaxLineChars: width }, direction(graph, index), aliases, layout?.panels);
  if (!lines) return;
  const keys = new Map(Array.from(aliases, ([id, key]) => [Number(id), key]));
  shapeLegend(lines, graph, index.nodes, keys, width, true, layout?.panels);
  return { lines, keys, grid, included: layout?.included ?? [] };
}

function strokeCounts(graph: ShapeGraph) {
  const free = graph.unresolved.filter(e => !e.start && !e.end).length;
  const partial = graph.unresolved.length - free;
  return [free && free + (free === 1 ? ' unbound stroke' : ' unbound strokes'), partial && partial + ' unresolved']
    .filter((value): value is string => !!value);
}

function summary(graph: ShapeGraph, index: Index, slide = false) {
  const explicit = graph.edges.filter(e => !e.inferred).length;
  const loose = !slide && index.other.filter(n => n.text).length;
  const flow = graph.nodes.some(node => index.endpoints.has(node.id) && node.geometry !== 'flowChartConnector' && node.geometry?.startsWith('flowChart'));
  const qualify = !slide || graph.nodes.length !== index.endpoints.size;
  return [flow ? 'flowchart' : 'diagram', index.endpoints.size && index.endpoints.size + (qualify ? ' connected ' : ' ') + (index.endpoints.size === 1 ? 'node' : 'nodes'),
    explicit && explicit + (slide && explicit === graph.edges.length ? ' ' : ' explicit ') + (explicit === 1 ? 'edge' : 'edges'), graph.edges.length > explicit && (graph.edges.length - explicit) + ' inferred',
    index.labels.size && index.labels.size + (index.labels.size === 1 ? ' inferred label' : ' inferred labels'), loose && loose + (loose === 1 ? ' independent text box' : ' independent text boxes'),
    ...strokeCounts(graph)].filter((value): value is string => !!value);
}

// Row and within-row positions are local to the diagram. They let a reader
// find otherwise anonymous endpoints on the page without an XML shape ID.
function orderedNodes(graph: ShapeGraph, index: Index) {
  const keys = new Map<number, string>();
  const bound = (n: ShapeNode) => index.endpoints.has(n.id) || index.partial.has(n.id);
  const connected = index.connected;
  const aligned = connected.length > 1 && connected.every(node => node.box);
  const peers = new Set(connected.map(n => [n.group, n.geometry].join('/')));
  const nodes = aligned ? graph.nodes.filter(n => bound(n)
    || n.box && !n.text && n.group && index.nodes.get(n.id) && peers.has([n.group, n.geometry].join('/'))) : connected;
  const rows = aligned ? readingRows(nodes.map(node => node.box!)) : [nodes.map((_, i) => i)];
  for (const [rowIndex, row] of rows.entries()) for (const [column, i] of row.entries()) {
    keys.set(nodes[i]!.id, aligned ? 'r' + (rowIndex + 1) + 'c' + (column + 1) : 'n' + (column + 1));
  }
  return { bound, aligned, nodes, rows, keys };
}

function legend(graph: ShapeGraph, index: Index, lines: string[], width: number) {
  const { bound, aligned, nodes, rows, keys } = orderedNodes(graph, index);
  if (nodes.length) lines.push(aligned ? '[Nodes by row · top to bottom, left to right]' : '[Nodes]');
  for (const row of rows) {
    const parts: string[] = [];
    let run: { first: string; last: string; node: ShapeNode } | undefined;
    const flush = () => {
      if (run) parts.push(run.first + (run.last !== run.first ? '–' + run.last : '') + ' ' + shapeName(run.node));
    };
    for (const i of row) {
      const node = nodes[i]!, key = keys.get(node.id)!, label = bound(node) ? caption(node) : shapeName(node) + ' (unconnected)';
      if (!label && run && node.geometry === run.node.geometry && node.group === run.node.group) {
        run.last = key;
        continue;
      }
      flush();
      run = undefined;
      if (!label) run = { first: key, last: key, node };
      else parts.push([key, bound(node) ? quoted(label) : label, bound(node) && node.geometry?.startsWith('flowChart') && shapeName(node)].filter(Boolean).join(' '));
    }
    flush();
    packed(lines, '', parts, width);
  }
  return keys;
}

function endpointName(index: Index, keys: Map<number, string>) {
  const ref = (id?: number) => {
    if (id === undefined) return '?';
    const node = index.nodes.get(id);
    if (!node) return node === null ? '? (ambiguous)' : '? (unavailable)';
    return keys.get(id) ?? node.overlay ?? quoted(caption(node) || shapeName(node));
  };
  return ref;
}

export function hasSlideRelations(graph: ShapeGraph) {
  return graph.edges.length > 0 || graph.unresolved.some(edge => edge.start || edge.end || edge.label);
}

// A callout points to an area on an image. Keep the relation in words
// beside its caption so it cannot be mistaken for a step in a process.
function callouts(graph: ShapeGraph, index: Index) {
  return graph.edges.length > 0 && graph.edges.every(e => {
    if (e.hidden || e.inferred || e.inferredLabel) return false;
    const a = index.nodes.get(e.fromShape), b = index.nodes.get(e.toShape);
    return a && b && !a.hidden && !b.hidden && (a.text && b.overlay || b.text && a.overlay);
  });
}

function positioned(graph: ShapeGraph, index: Index, nearby: ShapeNode[], width: number) {
  if (graph.nodes.length <= 256 && index.connected.length >= 6 && !index.connected.some(n => n.hidden)) {
    const paths = boxPaths(graph, index.connected, index.other, width, index.colors);
    if (paths) return paths;
    const captioned = captionedRows(graph, orderedNodes(graph, index), nearby, width);
    if (captioned) return captioned;
  }
  return nodeLayout(index.connected, nearby, index.other, width);
}

function plan(graph: ShapeGraph, width: number, slide?: number) {
  const index = indexGraph(graph), lines: string[] = [];
  if (slide && callouts(graph, index)) {
    return { index, lines, keys: new Map<number, string>(), nearby: [] as ShapeNode[], callout: true };
  }
  const flow = mermaid(graph, index, width, slide);
  const nearby = slide ? nearbyText(index.connected, index.other) : index.other;
  const layout = !flow && slide ? positioned(graph, index, nearby, width) : undefined;
  const keys = flow?.keys ?? layout?.keys ?? legend(graph, index, lines, width);
  if (flow?.grid) for (const [id, key] of flow.grid.keys) keys.set(id, key);
  return { index, lines, flow, nearby, layout, keys };
}

export function diagramKeys(graph: ShapeGraph, width: number, slide: number) {
  return plan(graph, width, slide).keys;
}

export function relationLines(graph: ShapeGraph, { width = 2000, slide }: ReadingOptions = {}): string[] {
  const { index, lines, flow, nearby, layout, keys, callout } = plan(graph, width, slide);
  if (layout) lines.push(...layout.lines);
  const traced = layout && 'paths' in layout;
  if (flow) {
    if (graph.edges[0]!.inferred) lines.push('[' + inferredHeading + ']');
    lines.push(...flow.lines);
    if (flow.grid) {
      const grid = flow.grid;
      lines.push('[' + grid.title + ' · r1c1 at top left]');
      shapeLegend(lines, graph, index.nodes, grid.keys, width, false);
      connectedLines(lines, grid.edges, endpointName(index, keys), width, index.colors);
    }
  } else if (!traced) {
    if (!callout) shapeLegend(lines, graph, index.nodes, keys, width, false);
    connectedLines(lines, graph.edges, endpointName(index, keys), width, index.colors, callout ? 'Callouts' : undefined);
  }
  if (!traced) partialLines(lines, graph.unresolved, endpointName(index, keys), width, index.colors);

  const included = new Set<ShapeNode>(flow?.included ?? layout?.loose);
  const independent = nearby.filter(node => !included.has(node) && (node.text?.trim() || node.range));
  const ordered = readingOrder(independent.map(n => n.box ?? null), 'rows').map(i => independent[i]!);
  packed(lines, 'Independent text · ', counted(ordered.map(n => quoted(caption(n)))), width);
  if (slide) return lines;
  const anonymous = index.other.filter(n => !n.text?.trim() && !n.range && !keys.has(n.id));
  if (anonymous.length) packed(lines, 'Other shapes · ', counted(anonymous.map(shapeName)), width);
  return lines;
}

export function compactDrawing(graph: ShapeGraph, width: number) {
  if (!graph.edges.length) return;
  const lines = relationLines(graph, { width });
  if (!/^`{3,}mermaid$/u.test(lines[0]!) || !fitsInline(lines, width)) return;
  return lines;
}

export function graphSummary(graph: ShapeGraph) {
  return summary(graph, indexGraph(graph)).join(' · ');
}

interface ConnectionEntry {
  text: string;
  diagram?: 'connections';
  diagramMembers?: number[];
  complete?: boolean;
  slideDetail?: import('../grid-types.js').SlideDetail;
}

export function slideConnections(graph: ShapeGraph, page: number, width: number): ConnectionEntry[] {
  const index = indexGraph(graph), route = slideFieldRoute(page, 'relations');
  const callout = callouts(graph, index);
  const more = (head: string, facts: string[], inlineRows = 0): ConnectionEntry => {
    const nearby = callout ? [] : nearbyText(index.connected, index.other);
    const diagramMembers = [...index.connected, ...nearby]
      .filter(n => n.text && !n.overlay && !n.hidden && index.nodes.get(n.id) === n).map(n => n.id);
    return { text: detailMarker(head, route, facts, width), slideDetail: { field: 'relations', inlineRows }, diagramMembers };
  };
  if (!hasSlideRelations(graph)) return [];
  if (callout) {
    const lines: string[] = [];
    connectedLines(lines, graph.edges, endpointName(index, new Map()), width, index.colors, 'Callouts');
    const complete = !graph.unresolved.length;
    const facts = strokeCounts(graph);
    if (!fitsInline(lines, width)) return [more('callouts', facts)];
    return [{ text: lines.join('\n'), diagram: 'connections', diagramMembers: [...index.endpoints], complete },
      ...(!complete ? [more(facts[0]!, facts.slice(1), lines.length)] : [])];
  }
  const chart = mermaid(graph, index, width, page);
  if (chart && fitsInline(chart.lines, width)) {
    const n = graph.unresolved.length;
    const loose = n && !chart.grid && graph.unresolved.every(e => !e.start && !e.end)
      ? unboundLines(graph.unresolved, width, index.colors) : [];
    const issue = chart.grid ? ' unresolved' : n === 1 ? ' unresolved connector' : ' unresolved connectors';
    const details = [chart.grid?.title, n ? n + issue : undefined]
      .filter((part): part is string => !!part);
    const inferred = graph.edges[0]!.inferred;
    const detail = loose.length === 1 && loose[0]!.length <= width ? { text: loose[0]! } : details.length
      ? more(details[0]!, details.slice(1), chart.lines.length + (inferred ? 1 : 0)) : undefined;
    const complete = !chart.grid && !n && graph.edges.every(e => !e.inferred && !e.inferredLabel)
      && index.connected.every(n => n.text)
      && nearbyText(index.connected, index.other).every(n => chart.included.includes(n));
    return [...(inferred ? [{ text: '[' + inferredHeading + ']' }] : []),
      { text: chart.lines.join('\n'), diagram: 'connections', complete,
        diagramMembers: [...chart.keys.keys(), ...chart.included.map(n => n.id)] },
      ...(detail ? [detail] : [])];
  }
  const [heading, ...facts] = summary(graph, index, true);
  if (!chart && graph.edges.length * 2 >= index.connected.length) {
    const layout = positioned(graph, index, nearbyText(index.connected, index.other), width);
    if (layout && fitsInline(layout.lines, width)) {
      const traced = 'paths' in layout;
      return [{ text: layout.lines.join('\n'), diagram: 'connections', complete: traced && !graph.unresolved.length,
        diagramMembers: [...layout.keys.keys(), ...layout.loose.map(n => n.id)] }, ...(traced ? [] : [more(heading!, facts, layout.lines.length)])];
    }
  }
  return [more(heading!, facts)];
}
