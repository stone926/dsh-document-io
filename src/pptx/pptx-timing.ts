import type { XmlNode } from '../word/word-xml.js';
import type { PptxShapeNode } from './pptx-types.js';
import { child, children, get, isNamespace, P } from './pptx-xml.js';

interface Trigger {
  phase: 'start' | 'end' | 'next' | 'previous';
  event?: string;
  delay?: string;
  node?: string;
  shape?: string;
}

interface TimingNode {
  ordinal: number;
  parent?: number;
  id?: string;
  kind: string;
  role?: string;
  preset?: string;
  duration?: string;
  repeat?: string;
  concurrent?: string;
  effect?: string;
  transition?: string;
  target?: string;
  targetName?: string;
  mediaRoute?: string;
  unresolved?: true;
  conditions?: Trigger[];
  branch?: 'sub';
}

export interface SlideTiming {
  nodes: TimingNode[];
  effects: number;
  transition?: { kind?: string; advanceAfter?: string; advanceClick?: string; speed?: string };
}

function shapeTarget(node: XmlNode | undefined): string | undefined {
  return get(child(child(node, P, 'tgtEl'), P, 'spTgt'), 'spid');
}

function triggers(container: XmlNode | undefined, phase: Trigger['phase']): Trigger[] {
  return children(container, P, 'cond').map(cond => ({
    phase, event: get(cond, 'evt'), delay: get(cond, 'delay'),
    node: get(child(cond, P, 'tn'), 'val'), shape: shapeTarget(cond),
  }));
}

// ordinals describe XML containment, never playback order. Node IDs may be
// absent or repeated, so the parent reference uses the local ordinal.
export function slideTiming(root: XmlNode, shapes: PptxShapeNode[]): SlideTiming | undefined {
  const timeline = child(child(root, P, 'timing'), P, 'tnLst');
  const transition = child(root, P, 'transition');
  if (!timeline && !transition) return;
  const names = new Map<string, PptxShapeNode | null>();
  const remaining = shapes.slice();
  while (remaining.length) {
    const node = remaining.pop()!;
    const id = String(node.shapeId);
    names.set(id, names.has(id) ? null : node);
    for (const next of node.children) remaining.push(next);
  }
  const output: SlideTiming = { nodes: [], effects: 0 };
  if (transition) {
    output.transition = {
      kind: transition.children.find(n => isNamespace(n.ns, P) && !['sndAc', 'extLst'].includes(n.local))?.local,
      advanceAfter: get(transition, 'advTm'), advanceClick: get(transition, 'advClick'), speed: get(transition, 'spd'),
    };
  }
  const visit = (list: XmlNode | undefined, parent?: number, sub = false) => {
    for (const node of list?.children ?? []) {
      if (!isNamespace(node.ns, P) || node.local === 'extLst') continue;
      const common = child(node, P, 'cBhvr') ?? child(node, P, 'cMediaNode') ?? node;
      const time = child(common, P, 'cTn');
      const shape = shapeTarget(common);
      const target = shape ? names.get(shape) : undefined;
      const conditions = [
        ...triggers(child(time, P, 'stCondLst'), 'start'), ...triggers(child(time, P, 'endCondLst'), 'end'),
        ...triggers(child(node, P, 'nextCondLst'), 'next'), ...triggers(child(node, P, 'prevCondLst'), 'previous'),
      ];
      const ordinal = output.nodes.length + 1;
      const group = ['seq', 'par', 'excl'].includes(node.local);
      if (!group) output.effects++;
      output.nodes.push({
        ordinal, parent, kind: node.local, id: get(time, 'id'), role: get(time, 'nodeType'),
        duration: get(time, 'dur'), repeat: get(time, 'repeatCount'), concurrent: get(node, 'concurrent'),
        effect: get(node, 'filter') ?? get(node, 'cmd'), transition: get(node, 'transition'),
        preset: [get(time, 'presetClass'), get(time, 'presetID'), get(time, 'presetSubtype')].filter(Boolean).join('/') || undefined,
        target: shape, ...(shape && !target && { unresolved: true }),
        ...(target && !target.hidden && !target.inheritedHidden && target.shapeName && { targetName: target.shapeName.slice(0, 80) }),
        ...(conditions.length && { conditions }), ...(sub && { branch: 'sub' as const }),
      });
      visit(child(time, P, 'childTnLst'), ordinal);
      visit(child(time, P, 'subTnLst'), ordinal, true);
    }
  };
  visit(timeline);
  return output.nodes.length || output.transition ? output : undefined;
}

function duration(value: string) {
  return /^\d+$/u.test(value) ? value + 'ms' : value;
}

export function* timingLines(timing: SlideTiming): Generator<string> {
  yield '[Timing tree · ordinals show containment only]';
  const slide = timing.transition;
  if (slide) yield ['transition', slide.kind, slide.speed, slide.advanceAfter && 'after ' + duration(slide.advanceAfter),
    slide.advanceClick && 'click=' + slide.advanceClick].filter(Boolean).join(' ');
  for (const n of timing.nodes) {
    const label = ['#' + n.ordinal, n.parent && 'in #' + n.parent, n.branch, n.kind, n.id && 'id=' + n.id,
      n.role, n.preset, n.concurrent && 'concurrent=' + n.concurrent, n.effect, n.transition,
      n.duration && 'duration=' + duration(n.duration), n.repeat && 'repeat=' + n.repeat,
      n.mediaRoute, n.target && 'shape #' + n.target, n.unresolved && 'unresolved', n.targetName && JSON.stringify(n.targetName)];
    yield label.filter(Boolean).join(' ');
    for (const c of n.conditions ?? []) {
      yield ['  ' + c.phase, c.event, c.shape && 'shape #' + c.shape, c.node && 'node id=' + c.node,
        c.delay && 'delay=' + duration(c.delay), !c.event && !c.delay && !c.node && !c.shape && 'unspecified'].filter(Boolean).join(' ');
    }
  }
}
