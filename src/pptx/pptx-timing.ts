import type { XmlNode } from '../word/word-xml.js';
import type { PptxShapeNode } from './pptx-types.js';
import { A, child, children, get, isNamespace, isXml, P } from './pptx-xml.js';

export interface Trigger {
  phase: 'start' | 'end' | 'next' | 'previous';
  event?: string;
  delay?: string;
  node?: string;
  shape?: string;
}

export interface TimingNode {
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
  property?: string;
  setTo?: string;
  paragraphs?: [number, number];
  diagramPart?: string;
  constant?: true;
  motion?: string;
  unpainted?: true;
  presetClass?: string;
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
  subjects?: Record<string, TimingSubject>;
  diagramRoute?: string;
  network?: { members: string[]; nodes: number };
  transition?: { kind?: string; advanceAfter?: string; advanceClick?: string; speed?: string };
}

export interface TimingSubject {
  ink?: { traces: number; start: number; end: number };
  name?: string;
  label?: string;
  resource?: string;
  diagramKey?: string;
  line?: string;
  point?: string;
  kind?: string;
  mediaRoute?: string;
  hidden?: true;
  unresolved?: true;
  position?: string;
  parts?: Record<string, string>;
  paragraphs?: Record<number, string>;
}

// A straight path has an observable direction even when its absolute
// coordinate scale or its end shape is unknown. Preserve the full timing
// entry for curved, compound or rotated paths.
function straightMotion(node: XmlNode) {
  if (node.local !== 'animMotion' || get(node, 'origin') !== 'layout'
      || !['0', undefined].includes(get(node, 'rAng'))) return;
  const path = get(node, 'path');
  if (!path || path.length > 256) return;
  const parts = path.trim().split(/\s+/u);
  if (parts.at(-1)?.toUpperCase() === 'E') parts.pop();
  if (parts.length !== 6 || parts[0] !== 'M' || parts[3] !== 'L' && parts[3] !== 'l') return;
  const numbers = [parts[1]!, parts[2]!, parts[4]!, parts[5]!];
  if (!numbers.every(n => /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d{1,3})?$/u.test(n) && Number.isFinite(+n))) return;
  const dx = +numbers[2]! - (parts[3] === 'L' ? +numbers[0]! : 0);
  const dy = +numbers[3]! - (parts[3] === 'L' ? +numbers[1]! : 0);
  if (!Number.isFinite(dx) || !Number.isFinite(dy) || !dx && !dy) return;
  const horizontal = Math.abs(dx) > 1e-4 * Math.abs(dy) && (dx < 0 ? 'left' : 'right');
  const vertical = Math.abs(dy) > 1e-4 * Math.abs(dx) && (dy < 0 ? 'up' : 'down');
  return [horizontal, vertical].filter(Boolean).join(' and ');
}

function constantPosition(node: XmlNode, property?: string) {
  if (node.local !== 'anim' || !['ppt_x', 'ppt_y'].includes(property ?? '') || get(node, 'by') || get(node, 'to') || get(node, 'from')) return;
  const frames = children(child(node, P, 'tavLst'), P, 'tav');
  return frames.length === 2 && frames.every((frame, i) => !get(frame, 'fmla') && get(frame, 'tm') === (i ? '100000' : '0')
    && get(child(child(frame, P, 'val'), P, 'strVal'), 'val') === '#' + property);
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
      const unpainted = isXml(target?.element, P, 'cxnSp') && child(child(child(target.element, P, 'spPr'), A, 'ln'), A, 'noFill');
      const element = child(child(common, P, 'tgtEl'), P, 'spTgt');
      const diagramPart = get(child(child(element, P, 'graphicEl'), A, 'dgm'), 'id');
      const range = child(child(element, P, 'txEl'), P, 'pRg');
      const start = get(range, 'st'), end = get(range, 'end');
      const property = child(child(common, P, 'attrNameLst'), P, 'attrName')?.text;
      const setTo = node.local === 'set' ? get(child(child(node, P, 'to'), P, 'strVal'), 'val') : undefined;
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
        motion: straightMotion(node),
        effect: get(node, 'filter') ?? get(node, 'cmd'), transition: get(node, 'transition'),
        preset: [get(time, 'presetClass'), get(time, 'presetID'), get(time, 'presetSubtype')].filter(Boolean).join('/') || undefined,
        target: shape, ...(shape && !target && { unresolved: true }),
        ...(unpainted && { unpainted: true }),
        ...(diagramPart && { diagramPart }), ...(constantPosition(node, property) && { constant: true }),
        ...(property && { property }), ...(setTo && { setTo }),
        presetClass: get(time, 'presetClass'),
        ...(start && end && /^\d{1,9}$/u.test(start) && /^\d{1,9}$/u.test(end) && Number(start) <= Number(end)
          && { paragraphs: [Number(start) + 1, Number(end) + 1] as [number, number] }),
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
