import { renderConnectionsMermaid, type ExplicitGraphEdge } from '../mermaid-projection.js';
import { arrowRelation, type ShapeConnector, type ShapeEdge, type ShapeGraph, type ShapeNode } from './shape-graph.js';
import { readingOrder, readingRows } from './office-reading-order.js';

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
  const other = graph.nodes.filter(n => !endpoints.has(n.id) && !partial.has(n.id) && !labels.has(n.id));
  return { nodes, endpoints, labels, partial, other };
}
type Index = ReturnType<typeof indexGraph>;

const geometryNames: Record<string, string> = {
  rect: 'rectangle', roundRect: 'rounded rectangle', ellipse: 'ellipse', diamond: 'diamond', can: 'cylinder',
  hexagon: 'hexagon', parallelogram: 'parallelogram', pic: 'picture', textbox: 'text box', graphicFrame: 'frame',
  flowChartDecision: 'decision', flowChartProcess: 'process', flowChartTerminator: 'terminal',
  flowChartInputOutput: 'input/output', flowChartPredefinedProcess: 'subprocess', flowChartDocument: 'document',
  flowChartPreparation: 'preparation', flowChartConnector: 'connector', flowChartMagneticDisk: 'disk',
};

function shapeName({ geometry }: ShapeNode): string {
  return geometry && Object.hasOwn(geometryNames, geometry) ? geometryNames[geometry]! : 'shape';
}
function caption(node: ShapeNode): string {
  return [node.text?.trim(), node.range, node.hidden && 'hidden'].filter(Boolean).join(' · ');
}
function dashed(edge: ShapeConnector) { return !!edge.dash && edge.dash !== 'solid'; }
function edgeLabel(edge: ShapeConnector & { inferredLabel?: true }) {
  return edge.label && (edge.inferredLabel ? 'inferred label: ' : '') + edge.label;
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
function mermaid(graph: ShapeGraph, index: Index, width?: number, aliases?: Map<string, string>): string[] | undefined {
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
  return renderConnectionsMermaid(edges, { mermaidMaxLineChars: width }, direction(graph, index), aliases);
}

function summary(graph: ShapeGraph, index: Index) {
  const explicit = graph.edges.filter(e => !e.inferred).length;
  const loose = index.other.filter(n => n.text).length;
  const flow = graph.nodes.some(node => index.endpoints.has(node.id) && node.geometry?.startsWith('flowChart'));
  return [flow ? 'flowchart' : 'diagram', index.endpoints.size && index.endpoints.size + ' connected nodes',
    explicit && explicit + ' explicit edges', graph.edges.length > explicit && (graph.edges.length - explicit) + ' inferred',
    index.labels.size && index.labels.size + ' inferred labels', loose && loose + ' independent text boxes',
    graph.unresolved.length && graph.unresolved.length + ' unresolved'].filter(Boolean).join(' · ');
}

function quoted(value: string) {
  return '"' + value.replace(/[\r\n\t]+/gu, ' ').replaceAll('"', '\\"') + '"';
}

function packed(lines: string[], prefix: string, parts: Iterable<string>, width: number, separator = ' · ') {
  let line = prefix;
  for (const part of parts) {
    if (line !== prefix && line.length + separator.length + part.length > width) {
      lines.push(line);
      line = prefix;
    }
    line += (line === prefix ? '' : separator) + part;
  }
  if (line !== prefix) lines.push(line);
}

function counted(entries: Iterable<string>) {
  const counts = new Map<string, number>();
  for (const entry of entries) counts.set(entry, (counts.get(entry) ?? 0) + 1);
  return Array.from(counts, ([text, n]) => text + (n > 1 ? ' ×' + n : ''));
}

// Row and within-row positions are local to the diagram. They let a reader
// find otherwise anonymous endpoints on the page without an XML shape ID.
function legend(graph: ShapeGraph, index: Index, lines: string[], width: number) {
  const keys = new Map<number, string>();
  const bound = (n: ShapeNode) => index.endpoints.has(n.id) || index.partial.has(n.id);
  const connected = graph.nodes.filter(bound);
  const aligned = connected.length > 1 && connected.every(node => node.box);
  const peers = new Set(connected.map(n => [n.group, n.geometry].join('/')));
  const nodes = aligned ? graph.nodes.filter(n => bound(n)
    || n.box && !n.text && n.group && index.nodes.get(n.id) && peers.has([n.group, n.geometry].join('/'))) : connected;
  const rows = aligned ? readingRows(nodes.map(node => node.box!)) : [nodes.map((_, i) => i)];
  if (nodes.length) lines.push(aligned ? '[Nodes by row · top to bottom, left to right]' : '[Nodes]');
  for (const [rowIndex, row] of rows.entries()) {
    const parts: string[] = [];
    let run: { first: string; last: string; node: ShapeNode } | undefined;
    const flush = () => {
      if (run) parts.push(run.first + (run.last !== run.first ? '–' + run.last : '') + ' ' + shapeName(run.node));
    };
    for (const [column, i] of row.entries()) {
      const key = aligned ? 'r' + (rowIndex + 1) + 'c' + (column + 1) : 'n' + (column + 1);
      const node = nodes[i]!, label = bound(node) ? caption(node) : shapeName(node) + ' (unconnected)';
      keys.set(node.id, key);
      if (!label && run && node.geometry === run.node.geometry && node.group === run.node.group) {
        run.last = key;
        continue;
      }
      flush();
      run = undefined;
      if (!label) run = { first: key, last: key, node };
      else parts.push([key, bound(node) ? quoted(label) : label, node.geometry?.startsWith('flowChart') && shapeName(node)].filter(Boolean).join(' '));
    }
    flush();
    packed(lines, '', parts, width);
  }
  return keys;
}

function connections(lines: string[], edges: readonly (ShapeConnector | ShapeEdge)[], keys: Map<number, string>,
  index: Index, width: number) {
  const ref = (id?: number) => {
    if (id === undefined) return '?';
    const node = index.nodes.get(id);
    if (!node) return node === null ? '? (ambiguous)' : '? (unavailable)';
    return keys.get(id) ?? quoted(caption(node) || shapeName(node));
  };
  const groups = new Map<string, string[]>(), unknown: string[] = [];
  for (const edge of edges) {
    const label = edgeLabel(edge);
    const attrs = [edge.hidden && 'hidden', dashed(edge) && 'dashed', label && quoted(label)].filter(Boolean);
    const a = ref('fromShape' in edge ? edge.fromShape : edge.start?.id);
    const b = ref('toShape' in edge ? edge.toShape : edge.end?.id);
    const relation = 'relation' in edge ? edge.relation : arrowRelation(edge.head, edge.tail);
    const prefix = (relation === '<-' ? b : a) + ' ' + (relation === '<-' ? '->' : relation)
      + (attrs.length ? ' [' + attrs.join(' · ') + ']' : '') + ' ';
    // A missing source does not identify a common neighbour.
    if ((relation === '<-' ? b : a).startsWith('?')) {
      unknown.push(prefix + (relation === '<-' ? a : b));
      continue;
    }
    const list = groups.get(prefix) ?? [];
    list.push(relation === '<-' ? a : b);
    groups.set(prefix, list);
  }
  for (const [prefix, targets] of groups) packed(lines, prefix, counted(targets), width, ', ');
  for (const line of counted(unknown)) lines.push(line);
}

const inferredHeading = '[inferred connections · verify visually]';

export function relationLines(graph: ShapeGraph, { width = 2000, slide }: ReadingOptions = {}): string[] {
  const index = indexGraph(graph), lines: string[] = [];
  const aliases = new Map<string, string>();
  const flow = mermaid(graph, index, width, aliases);
  const keys = flow ? new Map(Array.from(aliases, ([id, key]) => [Number(id), key])) : legend(graph, index, lines, width);
  if (flow) {
    if (graph.edges[0]!.inferred) lines.push(inferredHeading);
    lines.push(...flow);
  } else {
    for (const inferred of [false, true]) {
      const edges = graph.edges.filter(edge => !!edge.inferred === inferred);
      if (!edges.length) continue;
      lines.push(inferred ? inferredHeading : '[Connections]');
      connections(lines, edges, keys, index, width);
    }
  }
  if (graph.unresolved.length) {
    lines.push('[unresolved connectors · ? = unknown endpoint]');
    connections(lines, graph.unresolved, keys, index, width);
  }

  const independent = index.other.filter(node => node.text?.trim() || node.range);
  const ordered = readingOrder(independent.map(n => n.box ?? null), 'rows').map(i => independent[i]!);
  const labels = ordered.filter(n => !slide || !n.text?.includes('\n') && (n.text?.length ?? 0) <= 160);
  packed(lines, 'Independent text · ', counted(labels.map(n => quoted(caption(n)))), width);
  if (slide && labels.length < independent.length) lines.push('[Other text · slides/' + slide + ']');
  const anonymous = index.other.filter(n => !n.text?.trim() && !n.range && !keys.has(n.id));
  if (anonymous.length) packed(lines, 'Other shapes · ', counted(anonymous.map(shapeName)), width);
  return lines;
}

export function compactDrawing(graph: ShapeGraph, width: number) {
  if (!graph.edges.length) return;
  const lines = relationLines(graph, { width });
  if (!/^`{3,}mermaid$/u.test(lines[0]!) || lines.join('\n').length > width) return;
  return lines;
}

export function graphSummary(graph: ShapeGraph) {
  return summary(graph, indexGraph(graph));
}

export function slideConnections(graph: ShapeGraph, page: number, width: number): { text: string; diagram?: 'connections' }[] {
  const index = indexGraph(graph), route = `slides/${page}/relations.txt`;
  const chart = mermaid(graph, index, width);
  if (chart && chart.join('\n').length <= width) {
    return [{ text: graph.edges[0]!.inferred ? inferredHeading : '[connections]' },
      { text: chart.join('\n'), diagram: 'connections' },
      ...(graph.unresolved.length ? [{ text: `[${graph.unresolved.length} unresolved connector${graph.unresolved.length === 1 ? '' : 's'} · ${route}]` }] : [])];
  }
  return graph.edges.length || graph.unresolved.some(edge => edge.start || edge.end)
    ? [{ text: `[${summary(graph, index)} · ${route}]` }] : [];
}
