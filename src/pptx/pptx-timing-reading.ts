import { actionGroups, simultaneousLines, type Group } from './pptx-timing-batches.js';
import { sharedInk } from './pptx-timing-ink.js';
import { detailMarker, slideFieldRoute } from '../office/shape-labels.js';
import { formulaCaption } from '../office/formula-reading.js';
import { objectCaption } from '../office/object-caption.js';
import type { SlideTiming, TimingNode, TimingSubject, Trigger } from './pptx-timing.js';

const groups = new Set(['par', 'seq', 'excl']);
const roles = new Map([['clickEffect', 'on click'], ['clickPar', 'on click'], ['withEffect', 'with previous'],
  ['afterEffect', 'after previous'], ['mainSeq', 'main sequence'], ['interactiveSeq', 'interactive sequence'],
  ['withGroup', 'with group'], ['afterGroup', 'after group']]);
const classes = new Map([['entr', 'entrance'], ['exit', 'exit'], ['emph', 'emphasis'], ['path', 'motion path'],
  ['verb', 'action'], ['mediacall', 'media']]);
const actions = new Map([['anim', 'animate'], ['animClr', 'change color'], ['animRot', 'rotate'], ['animScale', 'scale'],
  ['animMotion', 'move'], ['animEffect', 'effect'], ['set', 'set property'], ['audio', 'audio'], ['video', 'video'],
  ['cmd', 'media command'], ['media', 'media']]);
const properties = new Map([['ppt_x', 'horizontal position'], ['ppt_y', 'vertical position'], ['ppt_w', 'width'],
  ['ppt_h', 'height'], ['style.visibility', 'visibility'], ['style.opacity', 'opacity'], ['r', 'rotation']]);
const events = new Map([['onNext', 'next'], ['onPrev', 'previous'], ['onClick', 'click'], ['onDblClick', 'double click'],
  ['onBegin', 'start'], ['begin', 'start'], ['onEnd', 'end'], ['end', 'end'], ['onMouseOver', 'mouse over'],
  ['onMouseOut', 'mouse out'], ['onStopAudio', 'stop audio']]);
const on = (value?: string) => value === '1' || value === 'true';
const clean = (text: string) => text.replace(/[\s\u0000-\u001f\u007f-\u009f]+/gu, ' ').trim();
const words = (text: string) => clean(text).replace(/([a-z])([A-Z])/gu, (_, a, b) => a + ' ' + b.toLowerCase());
const join = (parts: (string | false | undefined)[]) => parts.filter(Boolean).join(' · ');

function duration(value: string) {
  return /^\d{1,12}$/u.test(value) ? Number(value) < 1000 ? value + ' ms' : Number(value) / 1000 + ' s' : 'indefinite';
}
function effect(node: TimingNode) {
  if (node.kind === 'set' && node.property === 'style.visibility') {
    if (node.setTo === 'visible') return 'show';
    if (node.setTo === 'hidden') return 'hide';
  }
  if (node.kind === 'cmd' && node.effect) {
    const playback = /^playFrom\((\d+(?:\.\d+)?)\)$/iu.exec(node.effect);
    if (playback) return Number(playback[1]) ? 'play from ' + playback[1] + ' s' : 'play';
    if (/^(play|pause|stop|togglePause|resume)$/iu.test(node.effect)) return words(node.effect);
    return 'media command';
  }
  if (node.kind === 'animMotion' && node.motion) return 'move ' + node.motion;
  const property = node.property && properties.get(node.property);
  if (node.kind === 'anim' && property) return (node.constant ? 'fixed ' : 'animate ') + property;
  if (node.kind === 'set' && property) return 'set ' + property;
  const filter = node.effect && /^[a-z]+(?:\([a-z0-9 ,.+-]{1,32}\))?$/iu.test(node.effect) && node.effect.length <= 64;
  const transition = node.transition === 'in' || node.transition === 'out' ? node.transition : '';
  const name = filter ? words(node.effect!) : actions.get(node.kind) ?? 'action';
  const options = /^(.+)\(([^()]*)\)$/u.exec(name);
  if (options && transition) {
    const direction = /^(in|out) (horizontal|vertical)$/u.exec(options[2]!);
    const detail = direction ? direction[2] + ', ' + direction[1] + 'ward' : options[2];
    return options[1] + ' ' + transition + ' (' + detail + ')';
  }
  return [name.replace(/\(([^()]*)\)$/u, ' $1'), transition].filter(Boolean).join(' ');
}

function metadata(timing: SlideTiming, id: string) {
  return timing.subjects && Object.hasOwn(timing.subjects, id) ? timing.subjects[id] : undefined;
}

function partLabel(meta: TimingSubject | undefined, part: string) {
  return meta?.parts && Object.hasOwn(meta.parts, part) ? meta.parts[part] : undefined;
}

function objectKey(id: string, node?: TimingNode) {
  return JSON.stringify([id, node?.diagramPart, node?.paragraphs]);
}

export function isInlineTimingSignificant(timing: SlideTiming): boolean {
  for (const n of timing.nodes) {
    if (n.role === 'interactiveSeq' || n.unresolved) return true;
    if (n.presetClass && n.presetClass !== 'entr') return true;
    if (n.conditions?.some(c => c.shape !== undefined)) return true;
    if (groups.has(n.kind)) continue;
    if (n.kind === 'animMotion' || n.kind === 'animScale' || n.kind === 'animRot'
      || n.kind === 'animClr' || n.kind === 'cmd' || n.kind === 'audio'
      || n.kind === 'video' || n.kind === 'media') {
      return true;
    }
    if (n.kind === 'set' && n.property === 'style.visibility' && n.setTo === 'hidden') return true;
    if (n.transition === 'out') return true;
    const meta = n.target ? metadata(timing, n.target) : undefined;
    if (meta?.unresolved || meta?.ink || meta?.hidden) return true;
  }
  return false;
}

export function timingMarker(timing: SlideTiming, page: number, width = Infinity) {
  const kinds = new Set<string>(), targets = new Set<string>(), strokes = new Set<string>();
  for (const n of timing.nodes) {
    if (groups.has(n.kind)) continue;
    const meta = n.target ? metadata(timing, n.target) : undefined;
    if (n.target && !n.unresolved && !meta?.unresolved && !meta?.hidden && (!n.diagramPart || partLabel(meta, n.diagramPart))) {
      targets.add(objectKey(n.target, n));
      if (meta?.ink && !n.diagramPart && !n.paragraphs) strokes.add(n.target);
    }
    if (!['set', 'anim', 'media', 'audio', 'video'].includes(n.kind)) kinds.add(effect(n));
  }
  const summary = [...kinds].join(', ');
  const ink = targets.size === strokes.size && sharedInk(timing, strokes);
  const details = [summary.length <= 48 && summary, ink || targets.size > 1 && targets.size + ' targets']
    .filter((value): value is string => !!value);
  return detailMarker('animation', slideFieldRoute(page, 'timing'), details, width);
}

function timingTree(timing: SlideTiming) {
  const roots: Group[] = [], byOrder = new Map<number, Group>(), byId = new Map<string, TimingNode | null>();
  const references = new Set<string>();
  for (const node of timing.nodes) {
    const entry = { node, children: [] as Group[] };
    const parent = node.parent && byOrder.get(node.parent);
    (parent ? parent.children : roots).push(entry);
    byOrder.set(node.ordinal, entry);
    if (node.id) byId.set(node.id, byId.has(node.id) ? null : node);
    for (const c of node.conditions ?? []) if (c.node) references.add(c.node);
  }
  // Cross references need a local name. Unreferenced wrappers need none.
  const names = new Map<string, string>();
  for (const id of references) if (byId.get(id)) names.set(id, 'cue ' + (names.size + 1));
  return { roots, names };
}

function quoted(value: string) {
  const text = formulaCaption(clean(value));
  if (/^\$[^$]+\$(?: …)?$/u.test(text)) return text.replace(/\$ …$/u, '$…');
  return text.includes('"') ? '“' + text + '”' : '"' + text + '"';
}

function subjectTitle(meta: TimingSubject | undefined, node?: TimingNode) {
  if (node?.diagramPart) {
    const part = partLabel(meta, node.diagramPart);
    return part ? quoted(part) : 'unresolved diagram element';
  }
  if (node?.paragraphs) {
    const [first, last] = node.paragraphs;
    const title = meta?.paragraphs?.[first];
    const range = first === last ? 'paragraph ' + first : 'paragraphs ' + first + '–' + last;
    return (title ? quoted(title) : [meta?.position, 'text box'].filter(Boolean).join(' ')) + ' (' + range + ')';
  }
  const label = meta?.label || objectCaption(meta?.name, node?.targetName);
  if (node?.unpainted) return [meta?.position, 'unpainted connector', label && quoted(label)].filter(Boolean).join(' ');
  if (meta?.line) return [meta.line, label && quoted(label)].filter(Boolean).join(' ');
  if (!label && meta?.diagramKey) return meta.diagramKey;
  if (!label && meta?.resource) return meta.resource;
  const route = meta?.mediaRoute ?? node?.mediaRoute;
  if (meta?.kind === 'group' && meta.label) return 'group ' + quoted(meta.label);
  if (label || route) return join([label && quoted(label), route]);
  if (meta?.position && (meta.ink || / (?:brace|bracket)$/u.test(meta.kind ?? ''))) return meta.kind + ' (' + meta.position + ')';
  return [meta?.position, meta?.kind || 'object'].filter(Boolean).join(' ');
}

// Preserve a playable resource address once when several effects or
// triggers refer to the same media shape.
function repeatedMedia(timing: SlideTiming) {
  const calls = new Map<string, number>();
  const add = (id?: string) => {
    if (id) calls.set(id, (calls.get(id) ?? 0) + 1);
  };
  for (const node of timing.nodes) {
    if (!node.unresolved && !node.paragraphs && !node.diagramPart) add(node.target);
    for (const c of node.conditions ?? []) add(c.shape);
  }
  const keys = new Map<string, string>(), headers: string[] = [];
  for (const kind of ['audio', 'video']) {
    const targets = [...calls].filter(([id]) => {
      const meta = metadata(timing, id);
      return meta?.kind === kind && meta.mediaRoute && !meta.hidden && !meta.unresolved;
    });
    for (const [index, [id, count]] of targets.entries()) {
      if (count < 2) continue;
      const key = targets.length === 1 ? kind : kind + ' ' + (index + 1);
      keys.set(id, key);
      headers.push('[' + join([key, subjectTitle(metadata(timing, id))]) + ']');
    }
  }
  return { keys, headers };
}

function subjectNames(timing: SlideTiming, media: Map<string, string>) {
  const positions = new Map<string, string>(), points = new Map<string, string>();
  const aliases = new Map<string, string>(), distinct = new Map<string, Set<string>>();
  const remember = (id: string, node?: TimingNode) => {
    const key = objectKey(id, node);
    if (aliases.has(key) || node?.unresolved) return;
    const meta = metadata(timing, id);
    if (meta?.unresolved || meta?.hidden || !node && !meta) return;
    const text = !node?.paragraphs && !node?.diagramPart && media.get(id) || subjectTitle(meta, node);
    aliases.set(key, text);
    if (meta?.position) positions.set(key, meta.position);
    if (meta?.point) points.set(key, meta.point);
    if (text === 'unresolved diagram element') return;
    const same = distinct.get(text) ?? new Set<string>();
    same.add(key);
    distinct.set(text, same);
  };
  for (const node of timing.nodes) if (node.target) remember(node.target, node);
  for (const node of timing.nodes) for (const c of node.conditions ?? []) if (c.shape) remember(c.shape);
  for (const [text, ids] of distinct) if (ids.size > 1) {
    const unique = [positions, points].find(map => [...ids].every(id => map.has(id)) && new Set([...ids].map(id => map.get(id))).size === ids.size);
    let i = 0;
    for (const id of ids) {
      const position = positions.get(id);
      const title = unique === points && position && text.startsWith(position + ' ') ? text.slice(position.length + 1) : text;
      aliases.set(id, title + ' (' + (unique ? unique.get(id) : 'object ' + ++i) + ')');
    }
  }
  return (id: string | undefined, node?: TimingNode) => {
    if (!id) return node?.mediaRoute ?? '';
    if (metadata(timing, id)?.hidden) return 'hidden object';
    return node?.unresolved ? 'unresolved object' : aliases.get(objectKey(id, node)) ?? 'unresolved object';
  };
}

type Subject = ReturnType<typeof subjectNames>;
function triggerText(c: Trigger, subject: Subject, cues: Map<string, string>) {
  const event = c.event && (events.get(c.event) ?? 'other event');
  const target = c.shape ? subject(c.shape) : c.node ? cues.get(c.node) ?? 'unresolved cue' : undefined;
  const delay = c.delay && c.delay !== '0' && (c.delay === 'indefinite' ? !event && 'wait for trigger'
    : !/^-?\d{1,12}$/u.test(c.delay) ? 'unspecified delay'
    : c.delay.startsWith('-') ? '−' + duration(c.delay.slice(1)) : '+' + duration(c.delay));
  if (!event && !target && c.phase === 'start' && c.delay !== undefined) return delay || '';
  if (!target && c.phase === event && !delay) return event;
  const when = [event, target, delay].filter(Boolean).join(' ') || (c.delay === '0' ? 'immediate' : 'unspecified');
  return (c.phase === 'start' ? 'on' : c.phase + ' on') + ' ' + when;
}

function modifiers(n: TimingNode, subject: Subject, cues: Map<string, string>, flatten = false) {
  const parts: string[] = [];
  if (n.id && cues.has(n.id)) parts.push(cues.get(n.id)!);
  if (n.branch) parts.push('subsequence');
  const role = n.role && roles.get(n.role);
  const triggers = (n.conditions ?? []).map(c => triggerText(c, subject, cues)).filter(Boolean);
  if (role && !(flatten && ['withGroup', 'afterGroup'].includes(n.role!)) &&
    !(role === 'on click' && triggers.some(t => t.startsWith('on click')))) parts.push(role);
  if (on(n.concurrent)) parts.push('overlap allowed');
  if (triggers.length === 2 && triggers[0] === 'next' && triggers[1] === 'previous') parts.push('next/previous');
  else if (triggers.length === 2 && triggers[0]?.startsWith('on ') && triggers[1] === 'next ' + triggers[0]) {
    parts.push('start/next ' + triggers[0]);
  }
  else for (const t of triggers) if (!(t === 'wait for trigger' && role === 'on click')) parts.push(t);
  const category = n.presetClass && classes.get(n.presetClass);
  if (category) parts.push(category);
  if (n.repeat === 'indefinite') parts.push('repeat indefinitely');
  else if (n.repeat && /^\d+$/u.test(n.repeat)) parts.push('repeat ×' + Number(n.repeat) / 1000);
  if (n.duration && groups.has(n.kind) && n.duration !== 'indefinite') parts.push('duration ' + duration(n.duration));
  return parts;
}

function action(n: TimingNode) {
  const name = effect(n);
  return n.duration ? name + ' (' + duration(n.duration) + ')' : name;
}

interface ClickStep { prefix: string; description: string; target: string; text: string; preset?: string }

export const diagramHeader = (route: string) => '[Diagram · ' + route + ']';

function* timingEntries(timing: SlideTiming, width: number): Generator<string | ClickStep> {
  const slide = timing.transition;
  if (slide) {
    const change = [slide.kind && words(slide.kind), slide.speed === 'med' ? 'medium' : slide.speed].filter(Boolean).join(' ');
    const manual = slide.advanceClick !== undefined && (on(slide.advanceClick) ? 'click to advance' : 'manual advance off');
    const automatic = slide.advanceAfter && 'advance after ' + duration(slide.advanceAfter);
    if (change || manual || automatic) yield join(['Transition', change, manual, automatic]);
  }
  const { roots, names } = timingTree(timing);
  const media = repeatedMedia(timing);
  yield* media.headers;
  if (timing.diagramRoute) yield diagramHeader(timing.diagramRoute);
  const subject = subjectNames(timing, media.keys);
  const { together, simultaneous, sharedActions } = actionGroups({
    subject, action, modifiers: current => modifiers(current, subject, names), key: objectKey, network: timing.network,
    category: current => current.presetClass && classes.get(current.presetClass),
    ink: members => sharedInk(timing, members),
    isGroup: current => groups.has(current.kind),
  });
  const common = sharedActions(roots);
  if (common) yield '[' + join(['Each target', common.category, common.actions]) + ']';
  const stack = roots.reverse().map(entry => ({ entry, level: 0, carry: [] as string[], click: false, sequence: false }));
  while (stack.length) {
    const { entry, level, carry, click, sequence } = stack.pop()!;
    const { node, children } = entry;
    const single = children.length === 1 && node.kind === 'par' && !(node.id && names.has(node.id));
    const flatten = single && ['clickEffect', 'withEffect', 'afterEffect'].includes(children[0]!.node.role ?? '');
    const attrs = [...carry, ...modifiers(node, subject, names, flatten)];
    const prefix = '  '.repeat(Math.min(10, level));
    const group = groups.has(node.kind);
    const compact = together(entry);
    const label = () => [...new Set(attrs)].filter(s => !(s === 'on click' && click && !node.conditions?.some(c => c.event === 'onClick'))
      && !(s === 'wait for trigger' && attrs.some(t => t.startsWith('on click'))));
    if (compact) {
      const details = label().filter(v => !common || v !== common.category);
      const text = prefix + join([...details, compact.target, !common && compact.actions]);
      if (sequence && !common && details[0] === 'on click' && details.length === 2 && details[1] === compact.category) {
        yield { prefix, description: join(['Each click', compact.category, compact.actions]), target: compact.target, text, preset: compact.preset };
      } else yield text;
      continue;
    }
    const batch = !click && simultaneous(entry, attrs);
    if (batch) {
      const start = batch.click ? 'on click' : join([...label(), 'with previous']);
      const event = join([start, !common && batch.category, !common && batch.actions]);
      const lines = [...simultaneousLines(prefix, event, batch.targets, width)];
      if (sequence && batch.click && !common && lines.length === 1) {
        yield { prefix, description: join(['Each click', batch.category, batch.actions]), preset: batch.preset,
          target: 'together · ' + batch.targets.join(', '), text: lines[0]! };
      } else yield* lines;
      continue;
    }
    if (!single) {
      if (!group) {
        const target = subject(node.target, node);
        const repeated = node.target && media.keys.has(node.target);
        const details = label().filter(v => v !== 'media' || !repeated);
        const redundant = repeated && node.kind === metadata(timing, node.target!)?.kind && !node.duration && details.length > 0;
        const effect = action(node);
        if (sequence && !children.length && node.target && !node.unresolved && !repeated && !node.mediaRoute
          && details[0] === 'on click' && details.slice(1).every(detail => /^(?:entrance|exit|emphasis|\+\d+(?:\.\d+)? (?:ms|s))$/u.test(detail))
          && !/^(?:unresolved|hidden object)/u.test(target)) {
          const labels = details.slice(1).sort((a, b) => Number(a.startsWith('+')) - Number(b.startsWith('+')));
          yield { prefix, description: join(['Each click', ...labels, effect]), target, preset: node.preset,
            text: prefix + join(['on click', ...labels, target, effect]) };
        } else yield prefix + join([...details, target, !redundant && effect]);
      } else {
        const kind = node.kind === 'par' ? 'parallel' : node.kind === 'excl' ? 'exclusive' : 'sequence';
        const parts = label();
        if (!parts.some(text => text.endsWith('sequence'))) parts.unshift(kind);
        yield prefix + '[' + join(parts) + ']';
      }
    }
    for (let i = children.length - 1; i >= 0; i--) {
      stack.push({ entry: children[i]!, level: single ? level : level + 1, carry: single ? attrs : [],
        sequence: single ? sequence : node.kind === 'seq',
        click: single ? click : node.kind === 'par' && attrs.includes('on click') });
    }
  }
}

// Factor a consecutive sequence of identical, explicitly click-driven
// actions. A one-line simultaneous batch still consumes only one click.
export function* timingLines(timing: SlideTiming, width = Infinity): Generator<string> {
  let prior: ClickStep | undefined, count = 0;
  const pending: ClickStep[] = [];
  for (const entry of timingEntries(timing, width)) {
    if (typeof entry === 'string' || entry.prefix !== prior?.prefix || entry.description !== prior.description || entry.preset !== prior.preset) {
      for (const step of pending) yield step.text;
      pending.length = 0;
      count = 0;
    }
    if (typeof entry === 'string') { prior = undefined; yield entry; continue; }
    prior = entry;
    count++;
    if (count < 3) { pending.push(entry); continue; }
    if (count === 3) {
      yield entry.prefix + '[' + entry.description + ']';
      for (const [i, step] of pending.entries()) yield step.prefix + '  ' + (i + 1) + '. ' + step.target;
      pending.length = 0;
    }
    yield entry.prefix + '  ' + count + '. ' + entry.target;
  }
  for (const step of pending) yield step.text;
}
