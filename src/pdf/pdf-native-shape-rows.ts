import type { PdfiumCharacter } from './pdfium-engine.js';
import type { FigureRun, PdfFigureLabel } from './pdf-native-figure-labels.js';
import { syntheticPdfSpace, unionPdfLineBounds, type PdfScriptLine } from './pdf-native-split-script.js';

export interface PositionedRow extends PdfScriptLine {
  labels: PdfFigureLabel[];
  layout?: ShapeRowLayout;
}

const prefixes = {
  tree: '[tree] ', array: '[rows] ',
  flow: '[flow] ', chain: '[connected] ', below: '[below] ', right: '[right] ',
  branches: '[branches] ', child: '  ├─ ', last: '  └─ ',
  cluster: '  ├─ [group] ', endCluster: '  └─ [group] ',
  inventory: '[diagram labels] ',
  labels: '[diagram labels] ', aligned: '[aligned] ', row: '  ', fragment: '',
} as const;

const gaps = {
  arrow: ' → ', link: ' — ', column: ' │ ', separate: ' · ', space: ' ', join: '', repeat: '',
} as const;

type Gap = keyof typeof gaps;
type Kind = keyof typeof prefixes;
export type LabelPlace = 'top' | 'bottom' | 'left' | 'center' | 'right' | 'top left' | 'top right' | 'bottom left' | 'bottom right';
export interface ShapeRowLayout { kind: Kind; gaps: Gap[]; place?: LabelPlace; ancestors?: boolean[] }

export function validShapeRow(row: ShapeRowLayout, count: number) {
  if (!row || typeof row.kind !== 'string' || !Object.hasOwn(prefixes, row.kind)
    || !Array.isArray(row.gaps) || row.gaps.length !== count - 1 || count > 256) return false;
  if (row.gaps.includes('repeat') && row.kind !== 'inventory') return false;
  if (row.place !== undefined && (row.kind !== 'inventory' || typeof row.place !== 'string'
    || !/^(?:(?:top|bottom)(?: left| right)?|left|right|center)$/u.test(row.place))) return false;
  if (row.ancestors !== undefined && (!['last', 'child'].includes(row.kind) || !Array.isArray(row.ancestors)
    || row.ancestors.length > 12 || row.ancestors.some(value => typeof value !== 'boolean'))) return false;
  const connecting = row.kind === 'flow' ? 'arrow' : row.kind === 'chain' ? 'link' : undefined;
  return (!connecting || row.gaps.includes(connecting)) && row.gaps.every(gap =>
    typeof gap === 'string' && Object.hasOwn(gaps, gap) && (gap !== 'link' && gap !== 'arrow' || gap === connecting));
}

// A repetition is admissible only in a label inventory. Its individual
// spans stay in the source map even when only one spelling is printed.
export function rowTokens(layout: ShapeRowLayout, parts: string[]) {
  const tokens: { i: number; before: string; after: string }[] = [];
  for (let i = 0; i < parts.length;) {
    const indent = layout.ancestors?.map(more => more ? '│ ' : '  ').join('') ?? '';
    const prefix = indent ? '  ' + indent + prefixes[layout.kind].trimStart() : prefixes[layout.kind];
    const before = i ? gaps[layout.gaps[i - 1]!] : layout.place ? '[labels · ' + layout.place + '] ' : prefix;
    let j = i + 1;
    while (j < parts.length && layout.gaps[j - 1] === 'repeat') {
      if (parts[j] !== parts[i]) return;
      j++;
    }
    tokens.push({ i, before, after: j > i + 1 ? ' ×' + (j - i) : '' });
    i = j;
  }
  return tokens;
}

const wordBreaks = new Intl.Segmenter('zh', { granularity: 'word' });

function wrapGap(previous: FigureRun, next: FigureRun, fallback: Gap): Gap {
  if (fallback === 'repeat') return fallback;
  if (next.text.startsWith('/')) return 'join';
  if (fallback === 'space' && /\p{Script=Han}$/u.test(previous.text) && /^\p{Script=Han}/u.test(next.text)) {
    const joined = previous.text + next.text;
    const word = wordBreaks.segment(joined).containing(previous.text.length);
    if (word && word.index < previous.text.length || /[和与及或]$/u.test(previous.text)) return 'join';
  }
  return fallback;
}

export function shapeRow(kind: Kind, groups: readonly FigureRun[][], between: Gap, within: Gap = 'space', options?: Pick<ShapeRowLayout, 'place' | 'ancestors'> & { gaps?: Gap[] }): PositionedRow {
  const labels: PdfFigureLabel[] = [], parts: FigureRun[] = [];
  const layout: ShapeRowLayout = { kind, ...(options?.place && { place: options.place }), ...(options?.ancestors?.length && { ancestors: options.ancestors }), gaps: [] };
  for (const group of groups) for (const [i, run] of group.entries()) {
    if (labels.length) layout.gaps.push(i ? wrapGap(group[i - 1]!, run, within) : between);
    labels.push({ spans: [run.span], bbox: run.bbox });
    parts.push(run);
  }
  if (options?.gaps) layout.gaps = options.gaps;
  const glyphs: PdfiumCharacter[] = [];
  const tokens = rowTokens(layout, parts.map(part => part.text))!;
  for (const { i, before, after } of tokens) {
    for (const text of before) glyphs.push({ ...syntheticPdfSpace(), text });
    for (const glyph of parts[i]!.glyphs) glyphs.push(glyph);
    for (const text of after) glyphs.push({ ...syntheticPdfSpace(), text });
  }
  return { labels, glyphs, layout, text: glyphs.map(g => g.text).join(''),
    bbox: labels.map(label => label.bbox).reduce(unionPdfLineBounds) };
}

// A positioned projection can consume a native line in several pieces,
// but only when it owns every piece. All other lines keep their own text.
export function collectRows(rows: PositionedRow[], sources: Map<number, FigureRun[]>, limit: number) {
  const owned = new Map<number, Set<FigureRun['span']>>();
  for (const row of rows) {
    if (!row.layout || !validShapeRow(row.layout, row.labels.length) || row.text.length > limit) return;
    for (const label of row.labels) for (const span of label.spans) {
      const set = owned.get(span[0]) ?? new Set();
      if (set.has(span)) return;
      set.add(span);
      owned.set(span[0], set);
    }
  }
  if (!owned.size) return;
  for (const [n, spans] of owned) {
    const runs = sources.get(n);
    if (!runs || runs.length !== spans.size || runs.some(run => !spans.has(run.span))) return;
  }
  return [...owned.keys()];
}
