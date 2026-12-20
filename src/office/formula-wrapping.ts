import { commandArgumentCount } from './office-math-latex-tokens.js';

interface Span { start: number; end: number }

// Ranges are UTF-16 source offsets. Keep a short expression intact, then
// protect commands, their complete arguments and scripts in longer ones.
// One stack pass bounds the cost even when a nested group exceeds a line.
export function* formulaAtoms(line: string, width: number): Generator<Span> {
  if (width < 2 || !line.includes('$')) return;
  for (const match of line.matchAll(/(?<!\\)(\${1,2})((?:\\[^\r\n]|[^\\$\r\n])+)\1/gu)) {
    const start = match.index!, end = start + match[0].length;
    if (end - start <= width) {
      const withTail = line.length - end <= 3 && line.length - start <= width && /^[…"”.,，。;；:：!！?？]*$/u.test(line.slice(end));
      yield { start, end: withTail ? line.length : end };
      continue;
    }
    const inner = match[2]!, pad = match[1]!.length, offset = start + pad;
    const stack: number[] = [], groups = new Map<number, number>();
    for (let i = 0; i < inner.length; i++) {
      if (inner[i] === '\\') i++;
      else if (inner[i] === '{') stack.push(i);
      else if (inner[i] === '}' && stack.length) groups.set(stack.pop()!, i + 1);
    }
    const symbols = /\\(?:[A-Za-z]+|.)|[_^]\{?|[{}]|[\p{L}\p{N}]+|./gsuy;
    let previous = start;
    for (let i = 0; i < inner.length;) {
      symbols.lastIndex = i;
      const atom = symbols.exec(inner)![0];
      let to = symbols.lastIndex;
      const room = width - (i === 0 ? pad : 0);
      const args = atom[0] === '\\' ? commandArgumentCount(atom.slice(1)) : 0;
      const grouped = groups.get(atom[0] === '_' || atom[0] === '^' ? i + 1 : i);
      // A final group that exactly fills the line leaves only '$' on
      // the next one. Prefer an inner boundary when that is avoidable.
      const fits = (at: number) => at - i + (at === inner.length ? pad : 0) <= room;
      if (grouped && fits(grouped)) to = grouped;
      const atomBudget = Math.max(atom.length, Math.floor(room * 0.76));
      for (let n = 0; n < args; n++) {
        const next = groups.get(to);
        if (next === undefined || !fits(next)) break;
        // A fraction near the line width leaves its following result
        // stranded. Allow an argument boundary before forcing that split.
        if (next - i > atomBudget && (n > 0 || args > 1 && inner.slice(to, next).includes('\\'))) break;
        to = next;
      }
      while (inner[to] === '_' || inner[to] === '^') {
        const sub = groups.get(to + 1) ?? (/[a-z0-9]/iu.test(inner[to + 1] ?? '') ? to + 2 : undefined);
        if (sub === undefined || !fits(sub)) break;
        to = sub;
      }
      // Avoid separating a command argument from its opening brace.
      if (args && to === symbols.lastIndex && inner[to] === '{' && to - i < room) to++;
      if (inner.length - to <= 8 && end - previous <= width) to = inner.length;
      const until = to === inner.length && end - previous <= width ? end : offset + to;
      if (until - previous <= width) yield { start: previous, end: until };
      previous = until;
      i = to;
    }
  }
}

// Native Word layout also measures rendered width. Return source segments
// so each caller can preserve its own width, continuation and offset policy.
export function* formulaPieces(text: string, width: number) {
  let offset = 0;
  for (const atom of formulaAtoms(text, width)) {
    if (offset < atom.start) yield { text: text.slice(offset, atom.start), math: false };
    yield { text: text.slice(atom.start, atom.end), math: true };
    offset = atom.end;
  }
  if (offset < text.length) yield { text: text.slice(offset), math: false };
}

export function formulaBreaks(text: string, width: number) {
  const ranges = formulaAtoms(text, width);
  let next = ranges.next().value;
  return (start: number, end: number) => {
    while (next && next.end <= end) next = ranges.next().value;
    return next && next.start > start && next.start < end ? next.start : end;
  };
}
