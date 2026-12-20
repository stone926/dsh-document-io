import type { ShapeGraph, ShapeNode } from './shape-graph.js';
import { readingRows } from './office-reading-order.js';

// A matrix of anonymous vertices may share a page with a named flowchart.
// Use positions only for an entire, separate group with aligned columns.
export function gridComponent(graph: ShapeGraph) {
  if (graph.nodes.length > 256 || graph.edges.length > 256) return;
  const parts = new Map<number, ShapeNode[]>();
  const ids = new Set<number>();
  for (const node of graph.nodes) {
    if (ids.has(node.id)) return;
    ids.add(node.id);
    if (!node.group || node.geometry === 'pic') continue;
    const peers = parts.get(node.group) ?? [];
    peers.push(node);
    parts.set(node.group, peers);
  }
  for (const members of parts.values()) {
    const geometry = members[0]!.geometry;
    if (members.length < 6 || !['ellipse', 'rect'].includes(geometry ?? '')
        || members.some(n => !n.box || n.hidden || n.text || n.range || n.geometry !== geometry)) continue;
    const boxes = members.map(n => n.box!);
    const rows = readingRows(boxes), first = rows[0]!;
    if (rows.length < 2 || first.length < 2 || rows.some(row => row.length !== first.length
        || row.some((i, col) => {
          const a = boxes[i]!, b = boxes[first[col]!]!;
          return a[2] <= a[0] || a[3] <= a[1] || Math.abs(a[0] - b[0]) + Math.abs(a[2] - b[2]) > (a[2] - a[0]) / 4;
        }))) continue;
    const keys = new Map<number, string>();
    for (const [r, row] of rows.entries()) {
      for (const [c, i] of row.entries()) keys.set(members[i]!.id, `r${r + 1}c${c + 1}`);
    }
    if (graph.edges.some(e => keys.has(e.fromShape) !== keys.has(e.toShape))) continue;
    const edges = graph.edges.filter(e => keys.has(e.fromShape));
    if (!edges.length || edges.length === graph.edges.length) continue;
    const rest = { ...graph, nodes: graph.nodes.filter(n => !keys.has(n.id)),
      edges: graph.edges.filter(e => !keys.has(e.fromShape)) };
    const title = rows.length + '×' + first.length + (geometry === 'ellipse' ? ' ellipses' : ' rectangles');
    return { rest, keys, edges, title };
  }
}
