import type { ViewPlan } from './plan.js';

export interface LocatedLine {
  number: number;
  role: 'hit' | 'context';
  forHit?: number;
  matchStart?: number;
  matchEnd?: number;
}

// Accept matches in source order, one expander per contiguous selection and structural unit.
// The caller may advance through a verified gap before the next match is known (streaming).
export class ContextExpansion {
  private written: number;
  private through: number;
  private anchor = 0;

  constructor(private readonly plan: Pick<ViewPlan, 'before' | 'after'>, first: number) {
    this.written = this.through = first - 1;
  }

  *advance(last: number): Generator<LocatedLine> {
    const end = Math.min(last, this.through);
    while (this.written < end) yield { number: ++this.written, role: 'context', forHit: this.anchor };
  }

  *hit(start: number, end = start): Generator<LocatedLine> {
    yield* this.advance(start - 1);
    this.written = Math.max(this.written, start - this.plan.before - 1);
    while (this.written < start - 1) yield { number: ++this.written, role: 'context', forHit: start };
    while (this.written < end) {
      yield { number: ++this.written, role: 'hit', ...(start !== end && { matchStart: start, matchEnd: end }) };
    }
    if (end + this.plan.after > this.through) {
      this.anchor = start;
      this.through = end + this.plan.after;
    }
  }
}
