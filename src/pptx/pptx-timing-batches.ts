import { packed } from '../office/shape-labels.js';
import type { SlideTiming, TimingNode } from './pptx-timing.js';

export interface Group { node: TimingNode; children: Group[] }

interface Actions {
  target: string;
  whole?: string;
  actions: string;
  category?: string;
  preset?: string;
}
interface Descriptions {
  network?: SlideTiming['network'];
  ink?: (members: ReadonlySet<string>) => string | undefined;
  subject: (id: string, node: TimingNode) => string;
  action: (node: TimingNode) => string;
  modifiers: (node: TimingNode) => string[];
  category: (node: TimingNode) => string | undefined;
  isGroup: (node: TimingNode) => boolean;
  key: (id: string, node: TimingNode) => string;
}

function sameAction(a: Actions, b: Actions) {
  return a.actions === b.actions && a.category === b.category && a.preset === b.preset;
}

// References with the same onset can be expressed as a range. A missing
// ordinal, a different text box or a duplicate stops the range.
function compactTargets(targets: string[], children: Group[]) {
  const result: string[] = [];
  const source = (i: number) => children[i]!.children[0]!.node;
  for (let i = 0; i < targets.length;) {
    const first = targets[i]!;
    const res = /^(figure|table) (\d+)$/u.exec(first);
    const node = source(i);
    const [start, end] = node.paragraphs ?? [];
    let next = i + 1;
    if (res) {
      while (next < targets.length && targets[next] === res[1] + ' ' + (Number(res[2]) + next - i)) next++;
      if (next - i >= 3) {
        result.push(res[1] + 's ' + res[2] + '–' + (Number(res[2]) + next - i - 1));
        i = next;
        continue;
      }
    } else if (start && start === end && first.endsWith(' (paragraph ' + start + ')')) {
      while (next < targets.length) {
        const other = source(next);
        if (other.target !== node.target || other.paragraphs?.[0] !== start + next - i || other.paragraphs[1] !== other.paragraphs[0]) break;
        next++;
      }
      if (next - i >= 3) {
        result.push(first.replace(/ \(paragraph \d+\)$/u, ' … (paragraphs ' + start + '–' + (start + next - i - 1) + ')'));
        i = next;
        continue;
      }
    }
    result.push(first);
    i++;
  }
  return result;
}

export function actionGroups(format: Descriptions) {
  // Each member of a parallel container must refer to the same object
  // and have a known onset. A delayed hide can finish an exit effect.
  function together(entry: Group, minimum = 2): Actions | undefined {
    const { node, children } = entry;
    if (node.kind !== 'par' || children.length < minimum) return;
    const first = children[0]!.node;
    if (!first.target || first.unresolved || first.mediaRoute) return;
    const key = format.key(first.target, first);
    const lines: string[] = [];
    for (const child of children) {
      const current = child.node;
      if (!current.target || format.key(current.target, current) !== key || current.unresolved || current.mediaRoute
          || child.children.length || format.isGroup(current)) return;
      const modifiers = format.modifiers(current);
      if (modifiers.length) {
        if (node.presetClass !== 'exit' || current.kind !== 'set' || current.property !== 'style.visibility'
          || current.setTo !== 'hidden' || modifiers.length !== 1 || !/^\+\d+(?:\.\d+)? (?:ms|s)$/u.test(modifiers[0]!)) return;
        lines.push(format.action(current) + ' at ' + modifiers[0]);
      } else lines.push(format.action(current));
    }
    const target = format.subject(first.target, first);
    if (target.startsWith('unresolved') || target === 'hidden object') return;
    const whole = !first.paragraphs && !first.diagramPart ? first.target : undefined;
    return { target, whole, actions: lines.join(' + '), category: format.category(node), preset: node.preset };
  }

  // One click or shared onset followed by siblings. Differing delays,
  // references or repetitions keep their individual time-tree entries.
  function simultaneous(entry: Group, attrs: string[]) {
    if (entry.node.kind !== 'par' || entry.children.length < 2) return;
    const click = entry.children[0]!.node.role === 'clickEffect';
    if (attrs.some(a => a !== 'wait for trigger' && (click || !/^on start cue \d+$/u.test(a)))) return;
    const targets: string[] = [];
    const members = new Set<string>();
    let common: Actions | undefined;
    for (const [i, child] of entry.children.entries()) {
      const item = child.node;
      if (item.role !== (i || !click ? 'withEffect' : 'clickEffect')
        || item.conditions?.some(c => c.phase !== 'start' || c.event || c.node || c.shape || c.delay !== '0')) return;
      const part = together(child, 1);
      if (!part || !part.category || common && !sameAction(common, part)) return;
      const mods = format.modifiers(item);
      if (mods.length !== 2 || mods[1] !== part.category) return;
      targets.push(part.target);
      if (part.whole) members.add(part.whole);
      common = part;
    }
    if (!common) return;
    const ink = members.size === targets.length && format.ink?.(members);
    if (ink) return { ...common, click, targets: [ink] };
    const graph = format.network;
    if (graph && members.size === targets.length && members.size === graph.members.length && graph.members.every(id => members.has(id))) {
      const summary = `all ${graph.nodes} connected nodes and ${members.size - graph.nodes} links`;
      return { ...common, click, targets: [summary] };
    }
    if (new Set(targets).size === targets.length) return { ...common, click, targets: compactTargets(targets, entry.children) };
  }

  function sharedActions(roots: Group[]) {
    const pending = roots.slice();
    let common: Actions | undefined, count = 0;
    while (pending.length) {
      const group = pending.pop()!;
      if (!format.isGroup(group.node)) return;
      const parts = together(group);
      if (parts) {
        if (common && !sameAction(common, parts)) return;
        common = parts;
        count++;
      } else {
        for (const child of group.children) pending.push(child);
      }
    }
    if (count >= 3) return common;
  }
  return { together, simultaneous, sharedActions };
}

export function* simultaneousLines(prefix: string, action: string, targets: string[], width = Infinity) {
  const header = prefix + '[' + action + ' · together]';
  const list = targets.join(', ');
  // Keep the click unit stable. Short batches are still eligible for
  // factoring with adjacent clicks before the field renderer wraps them.
  if (header.length + list.length < 144) {
    yield header + ' ' + list;
    return;
  }
  const lines: string[] = [];
  packed(lines, prefix + '  ', targets, Math.min(128, width), ', ');
  yield header;
  yield* lines;
}
