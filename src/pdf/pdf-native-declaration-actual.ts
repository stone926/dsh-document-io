import type { PdfActualTextSpan, PdfDeclarationPage } from './pdf-native-declaration-source.js';
import { PdfDeclarationPageBudget, PdfNativeRanges, type BoundDeclaration } from './pdf-native-declaration-reading.js';
import type { PdfiumDeclarationObjects, PdfiumPaint } from './pdfium-engine-objects.js';
import type { PdfOffsetRange } from './pdf-native-source.js';

type ObjectRange = { start: number; end: number; count: number; clipped: boolean };
type Claim = { span: PdfActualTextSpan; paint?: PdfOffsetRange };

export class PdfActualTextRanges {
  private readonly ranges = new Map<PdfiumPaint, ObjectRange>();
  private readonly left: number[] = [0];
  private readonly right: number[] = [];
  private readonly allLocated: boolean;

  constructor(private readonly objects: PdfiumDeclarationObjects, private readonly native: PdfNativeRanges,
    private readonly budget: PdfDeclarationPageBudget) {
    let located = 0;
    for (const [i] of objects.source.shows.entries()) {
      const object = objects.shows[i];
      const range: ObjectRange = { start: native.characters.length, end: 0, count: 0, clipped: false };
      if (object) {
        for (const glyph of object.glyphs) {
          const position = native.positions.get(glyph.character);
          if (position === undefined) range.clipped = true;
          else {
            range.start = Math.min(range.start, position);
            range.end = Math.max(range.end, position + 1);
            range.count++;
          }
        }
        this.ranges.set(object, range);
        located += range.count;
      }
      this.left.push(Math.max(this.left[i]!, range.end));
    }
    this.allLocated = this.ranges.size === objects.source.shows.length && located === native.nonGenerated.at(-1);
    this.right[objects.source.shows.length] = native.characters.length;
    for (let i = objects.source.shows.length - 1; i >= 0; i--) {
      const object = objects.shows[i], start = object && this.ranges.get(object)?.start;
      this.right[i] = Math.min(start ?? native.characters.length, this.right[i + 1]!);
    }
  }

  private coveredPaint(span: PdfActualTextSpan): PdfiumPaint[] | undefined {
    const { paintRange } = span;
    if (!paintRange) return;
    const holder = this.objects.paintHolders.get(paintRange.invocation);
    if (!holder || paintRange.start >= paintRange.end) return;
    this.budget.spend(paintRange.end - paintRange.start);
    const paint = holder.slice(paintRange.start, paintRange.end);
    if (paint.length !== paintRange.end - paintRange.start) return;
    return paint;
  }

  bind({ span, paint }: Claim): BoundDeclaration | undefined {
    if (span.ambiguous) return;
    const { native, objects, budget } = this;
    const paints = this.coveredPaint(span);
    if (span.nonTextPaint && !paints) return;
    const covered: PdfiumPaint[] = [];
    let start = native.characters.length, end = 0, count = 0, silent = false;
    budget.spend(span.showEnd - span.showStart);
    for (let i = span.showStart; i < span.showEnd; i++) {
      const object = objects.shows[i];
      const range = object && this.ranges.get(object);
      if (!object || !range || range.clipped || !range.count && !object.fullyVisible) return;
      start = Math.min(start, range.start);
      end = Math.max(end, range.end);
      count += range.count;
      silent ||= !range.count;
      covered.push(object);
    }
    const scope = paints ?? covered;
    if (!scope.length || scope.some(object => object.type !== 1 && !object.fullyVisible)) return;
    if (count) {
      if (native.nonGenerated[end]! - native.nonGenerated[start]! !== count) return;
      if (silent) end = this.ownedTrailingSpace(covered, start, end, span.text);
    } else {
      if (!paint || (!covered.length && !span.nonTextPaint) || !this.allLocated || this.left[span.showStart] !== this.right[span.showEnd]) return;
      start = end = this.left[span.showStart]!;
    }
    const paths = new Set(scope);
    for (const object of covered) paths.add(object);
    return { kind: 'ActualText', text: span.text, start, end, paintOrder: paint?.[0],
      source: { pageId: objects.source.pageId, type: span.kind, location: span.location,
        objectPaths: Array.from(paths, object => object.path), showRange: [span.showStart, span.showEnd],
        ...(span.paintRange && { paintRange: span.paintRange }), ...(span.mcids?.length && { mcids: span.mcids }) } };
  }

  private ownedTrailingSpace(covered: readonly PdfiumPaint[], start: number, end: number, replacement: string): number {
    const { native } = this;
    if (native.characters[end]?.text !== ' ' || !native.characters[end]!.generated || replacement.endsWith(' ')) return end;
    const emitting = covered.filter(object => this.ranges.get(object)!.count);
    if (emitting.length !== 1) return end;
    this.budget.spend(native.characters.length);
    const raw = native.slice(start, end);
    const text = this.objects.objectText(emitting[0]!, raw.length + 1);
    return text === raw + ' ' ? end + 1 : end;
  }
}

function overlaps<T>(items: T[], range: (value: T) => PdfOffsetRange, conflicts: Set<T>) {
  items.sort((a, b) => range(a)[0] - range(b)[0] || range(a)[1] - range(b)[1]);
  let earlier: T | undefined, end = -1;
  for (const item of items) {
    const [a, b] = range(item);
    if (earlier && a < end && a < b) { conflicts.add(item); conflicts.add(earlier); }
    if (end < b && a < b) { end = b; earlier = item; }
  }
}

export function actualTextClaims(source: PdfDeclarationPage, budget: PdfDeclarationPageBudget) {
  const offsets = new Map<string, number[]>();
  let ordinal = 0;
  function indexHolder(invocation: string) {
    const holder = source.holders.get(invocation);
    if (!holder) return;
    budget.spend(holder.length + 1);
    const positions = [ordinal];
    for (const paint of holder) {
      ordinal++;
      if (paint.kind === 'form') indexHolder(paint.childInvocation);
      positions.push(ordinal);
    }
    offsets.set(invocation, positions);
  }
  indexHolder(source.rootInvocation);
  const claims: Claim[] = [], seen = new Map<string, Claim>();
  for (const span of source.actualText) {
    budget.spend(1);
    const range = span.paintRange;
    const positions = range && offsets.get(range.invocation);
    const paint: PdfOffsetRange | undefined = range && positions && [positions[range.start]!, positions[range.end]!];
    const claim = { span, paint };
    if (paint && !span.ambiguous) {
      const key = `${paint[0]}/${paint[1]}/${span.showStart}/${span.showEnd}`;
      const previous = seen.get(key);
      if (previous?.span.kind !== span.kind && previous?.span.text === span.text) continue;
      seen.set(key, claim);
    }
    claims.push(claim);
  }
  const conflicts = new Set<Claim>();
  overlaps([...claims], ({ span }) => [span.showStart, span.showEnd], conflicts);
  overlaps(claims.filter(claim => claim.paint), claim => claim.paint!, conflicts);
  return { claims, conflicts };
}
