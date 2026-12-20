import { DEFAULT_MERMAID_NODES, type MermaidPanel } from '../mermaid-projection.js';
import { readingRows } from './office-reading-order.js';
import type { OfficeBox } from './office-reading-order.js';
import type { ShapeGraph, ShapeNode } from './shape-graph.js';

type Placed = ShapeNode & { box: OfficeBox; text: string };
interface Panel { members: Placed[]; isolated: Placed[]; box: OfficeBox }
const pt = 12700;
const center = (box: OfficeBox) => (box[0] + box[2]) / 2;
const width = (box: OfficeBox) => box[2] - box[0];
const height = (box: OfficeBox) => box[3] - box[1];

function bounds(items: Placed[]): OfficeBox {
  return [Math.min(...items.map(n => n.box[0])), Math.min(...items.map(n => n.box[1])),
    Math.max(...items.map(n => n.box[2])), Math.max(...items.map(n => n.box[3]))];
}

function components(graph: ShapeGraph, endpoints: Set<number>) {
  const links = new Map<number, Set<number>>();
  for (const id of endpoints) links.set(id, new Set());
  for (const { fromShape: a, toShape: b } of graph.edges) {
    links.get(a)!.add(b);
    links.get(b)!.add(a);
  }
  const remaining = new Set(endpoints), sets: Set<number>[] = [];
  for (const root of remaining) {
    const component = new Set([root]);
    remaining.delete(root);
    for (const id of component) {
      for (const neighbor of links.get(id)!) if (remaining.delete(neighbor)) component.add(neighbor);
    }
    sets.push(component);
  }
  return sets;
}

function placed(node: ShapeNode | null | undefined): node is Placed {
  return !!(node?.text && !node.hidden && node.box && width(node.box) > 0 && height(node.box) > 0);
}

// A freestanding shape inside the same Office group may have no links.
// Require a matching family of node sizes. Independent edge labels stay
// outside the panel even when they are geometrically close to a line.
function matchingPeers(members: Placed[], extra: Placed[], boundGroups: Set<number>) {
  const first = members[0]!, group = first.group;
  if (!group || !first.geometry || boundGroups.has(group) || members.some(n => n.group !== group)) return [];
  return extra.filter(n => n.group === group && n.geometry === first.geometry && n.text.length <= 40
    && members.filter(m => m.geometry === n.geometry
      && Math.abs(width(m.box) - width(n.box)) <= width(n.box) * .12
      && Math.abs(height(m.box) - height(n.box)) <= height(n.box) * .12).length >= 3);
}

function subtitles(panels: Panel[], captions: Placed[]) {
  const titles: Placed[] = [];
  for (const { box } of panels) {
    const hits = captions.filter(n => {
      const gap = n.box[1] - box[3];
      return !n.title && n.text.length <= 48 && !/[$\r\n]/u.test(n.text) && gap >= 0 && gap <= 40 * pt
        && Math.abs(center(n.box) - center(box)) <= Math.min(24 * pt, width(box) * .2)
        && width(n.box) >= .4 * width(box) && width(n.box) <= 2.25 * width(box);
    });
    if (hits.length !== 1 || titles.includes(hits[0]!)) return;
    titles.push(hits[0]!);
  }
  if (titles.every(t => t.geometry === titles[0]!.geometry && t.fill === titles[0]!.fill
    && Math.abs(height(t.box) - height(titles[0]!.box)) <= 2 * pt)) return titles;
}

/** Disconnected networks in separate page regions. An explicit Office
 * group can include isolated vertices. Captions require a consistent
 * one-to-one layout across every component. */
export function shapePanels(graph: ShapeGraph, nodes: Map<number, ShapeNode | null>, endpoints: Set<number>,
  other: ShapeNode[], partial: Set<number>): { panels: MermaidPanel[]; included: ShapeNode[] } | undefined {
  if (endpoints.size < 6 || endpoints.size > DEFAULT_MERMAID_NODES || graph.nodes.length > 256
      || graph.edges.some(e => e.inferred || e.hidden)) return;
  const parts = components(graph, endpoints);
  if (parts.length < 2 || parts.length > 6 || parts.some(c => c.size < 3)) return;
  const used = new Set<number>(), shared = new Set<number>();
  for (const part of [...parts, partial]) {
    const groups = new Set(Array.from(part, id => nodes.get(id)?.group));
    for (const group of groups) if (group) {
      if (used.has(group)) shared.add(group);
      used.add(group);
    }
  }
  const candidates = other.filter(placed).filter(n => nodes.get(n.id) === n);
  const panels: Panel[] = [];
  for (const ids of parts) {
    const members = Array.from(ids, id => nodes.get(id));
    if (!members.every(placed)) return;
    const isolated = matchingPeers(members, candidates, shared);
    const box = bounds([...members, ...isolated]);
    if (panels.some(p => p.box[0] < box[2] && box[0] < p.box[2] && p.box[1] < box[3] && box[1] < p.box[3])) return;
    panels.push({ members, isolated, box });
  }
  const islands = panels.flatMap(p => p.isolated);
  if (endpoints.size + islands.length > DEFAULT_MERMAID_NODES) return;
  const order = readingRows(panels.map(panel => panel.box)).flat().map(i => panels[i]!);
  panels.splice(0, panels.length, ...order);
  const titles = subtitles(panels, candidates.filter(c => !islands.includes(c)));
  const upper = panels[0]!.box, lower = panels[1]!.box;
  const vertical = upper[3] <= lower[1];
  if (!titles && panels.length !== 2) return;
  if (!titles && !vertical && upper[0] > lower[0]) panels.reverse();
  const positions = vertical ? ['Top', 'Bottom'] : ['Left', 'Right'];
  return {
    panels: panels.map(({ members, isolated }, i) => ({
      title: titles?.[i]?.text ?? positions[i]!, members: members.map(n => String(n.id)),
      isolated: isolated.map(n => ({ id: String(n.id), text: n.text, geometry: n.geometry })),
    })),
    included: [...islands, ...titles ?? []],
  };
}
