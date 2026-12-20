import { inkLabel } from '../office/ink.js';
import type { SlideInventory } from '../office/object-coverage.js';
import type { SlideTiming, TimingSubject } from './pptx-timing.js';

// A group is an ink target only when every leaf is a verified ink shape.
// The inventory is in preorder. Record its interval so simultaneous
// parent and child effects cannot count the same strokes twice.
export function inkSubjects(shapes: SlideInventory['shapes'], subjects: Record<string, TimingSubject>, ink: Map<number, number>) {
  const last = new Map<number, number>();
  for (let i = shapes.length - 1; i >= 0; i--) {
    const item = shapes[i]!, count = ink.get(item.order);
    const end = last.get(item.order) ?? item.order;
    const subject = subjects[String(item.id)];
    if (count && subject && !subject.unresolved && !subject.hidden && !subject.label && !subject.name) {
      let style = '';
      if (count === 1 && item.bounds) {
        const [x, y, r, b] = item.bounds;
        if (r > x && b > y) style = r - x > 8 * (b - y) ? 'horizontal ' : b - y > 8 * (r - x) ? 'vertical ' : '';
      }
      subject.kind = count > 1 ? inkLabel(count) : style + 'ink stroke';
      subject.ink = { traces: count, start: item.order, end };
    }
    if (item.parent && item.parent < item.order) {
      const prior = ink.get(item.parent);
      ink.set(item.parent, count && prior !== 0 ? count + (prior ?? 0) : 0);
      if (!last.has(item.parent)) last.set(item.parent, end);
    }
  }
}

export function sharedInk(timing: SlideTiming, members: ReadonlySet<string>) {
  if (!timing.subjects || members.size < 2) return;
  const parts: NonNullable<TimingSubject['ink']>[] = [];
  let positions: string[] | undefined;
  for (const id of members) {
    const subject = Object.hasOwn(timing.subjects, id) && timing.subjects[id];
    if (!subject || !subject.ink) return;
    const here = subject.position?.split(' ') ?? [];
    positions = positions ? positions.filter(x => here.includes(x)) : here;
    parts.push(subject.ink);
  }
  parts.sort((a, b) => a.start - b.start);
  if (parts.some((p, i) => i && p.start <= parts[i - 1]!.end)) return;
  const label = inkLabel(parts.reduce((sum, part) => sum + part.traces, 0));
  return positions?.length ? label + ' (' + positions.join(' ') + ')' : label;
}
