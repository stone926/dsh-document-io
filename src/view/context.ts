import type { ViewPlan } from './plan.js';

export interface LocatedLine {
  number: number;
  role: 'hit' | 'context';
  forHit?: number;
  matchStart?: number;
  matchEnd?: number;
}

export interface SequenceLine {
  index: number;
  role: 'hit' | 'context';
  forHit?: number;
}

// The shared window logic. Positions are dense numbers for body lines and
// zero-based selected-entry indexes for outline search; `anchor` is the source
// line number reported as `forHit`.
class LineExpansion {
  private written: number;
  private through: number;
  private anchor = 0;

  constructor(private readonly plan: Pick<ViewPlan, 'before' | 'after'>, first: number) {
    this.written = this.through = first - 1;
  }

  get position(): number {
    return this.written;
  }

  *advance(last: number): Generator<LocatedLine> {
    const end = Math.min(last, this.through);
    while (this.written < end) yield { number: ++this.written, role: 'context', forHit: this.anchor };
  }

  *hit(start: number, end = start, anchor = start): Generator<LocatedLine> {
    yield* this.advance(start - 1);
    this.written = Math.max(this.written, start - this.plan.before - 1);
    while (this.written < start - 1) yield { number: ++this.written, role: 'context', forHit: anchor };
    while (this.written < end) {
      yield { number: ++this.written, role: 'hit', ...(start !== end && { matchStart: start, matchEnd: end }) };
    }
    if (end + this.plan.after > this.through) {
      this.anchor = anchor;
      this.through = end + this.plan.after;
    }
  }
}

// Accept matches in source order, one expander per contiguous selection and structural unit.
// The caller may advance through a verified gap before the next match is known (streaming).
export class ContextExpansion {
  private readonly inner: LineExpansion;

  constructor(plan: Pick<ViewPlan, 'before' | 'after'>, first: number) {
    this.inner = new LineExpansion(plan, first);
  }

  *advance(last: number): Generator<LocatedLine> {
    yield* this.inner.advance(last);
  }

  *hit(start: number, end = start): Generator<LocatedLine> {
    yield* this.inner.hit(start, end);
  }
}

// Context over an ordered sequence of selected outline entries. Each hit is
// identified by its sequence index and its original anchor number; before and
// after count adjacent selected entries instead of body lines.
export class SequenceExpansion {
  private readonly inner: LineExpansion;

  constructor(plan: Pick<ViewPlan, 'before' | 'after'>) {
    this.inner = new LineExpansion(plan, 0);
  }

  *advance(last: number): Generator<SequenceLine> {
    for (const row of this.inner.advance(last)) {
      yield { index: row.number, role: row.role, ...(row.forHit !== undefined && { forHit: row.forHit }) };
    }
  }

  *hit(index: number, anchor: number): Generator<SequenceLine> {
    for (const row of this.inner.hit(index, index, anchor)) {
      yield { index: row.number, role: row.role, ...(row.forHit !== undefined && { forHit: row.forHit }) };
    }
  }

  /** Last sequence index already emitted or passed as context. */
  get position(): number {
    return this.inner.position;
  }
}
