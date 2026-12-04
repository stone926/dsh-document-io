import { isPdfWhitespace } from './pdf-native-source.js';
import { hasUnescapedPdfControls } from './pdf-native-diagnostics.js';
import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';

interface LineCharSpan {
  index: number;
  start: number;
  end: number;
  char: PdfiumCharacter;
}

interface Range {
  start: number;
  end: number;
}

interface ScriptRange extends Range {
  kind: 'super' | 'sub';
}

export interface PdfInlineStyle extends Range {
  kind: 'underline' | 'bold' | 'super' | 'sub' | 'red' | 'blank' | 'unverified';
}

const BOLD_FONT = /bold|black|heavy|semibold|demibold/iu;
const BASE_GLYPH = /[\p{L}\p{N})\]]/u;
const FORBIDDEN_SCRIPT_CHAR = /[{}\^_\[\]]/u;
const HAS_ALNUM = /[\p{L}\p{N}]/u;

function median(values: number[]): number {
  const sorted = [...values].sort((a, b) => a - b);
  const mid = sorted.length >>> 1;
  return sorted.length % 2 ? sorted[mid]! : (sorted[mid - 1]! + sorted[mid]!) / 2;
}

export function collectHorizontalStyleRules(
  filledRules?: readonly PdfiumBox[],
  strokedHorizontalRules?: readonly PdfiumBox[],
): PdfiumBox[] {
  const rules: PdfiumBox[] = [];
  const vertical = filledRules?.filter(box => box[3] - box[1] > box[2] - box[0]) ?? [];
  for (const source of [filledRules, strokedHorizontalRules]) {
    if (!source) continue;
    for (const box of source) {
      const w = box[2] - box[0], h = box[3] - box[1];
      if (w < 6 || h <= 0 || h > 2.5) continue;
      const crossesTableBorder = vertical.some(post => post[0] <= box[2] + 0.3 && post[2] >= box[0] - 0.3
        && post[1] <= box[3] + 0.3 && post[3] >= box[1] - 0.3);
      if (!crossesTableBorder) rules.push(box);
    }
  }
  return rules;
}

export function charactersBySourceLine(text: string, characters: readonly PdfiumCharacter[]): Map<number, PdfiumCharacter[]> {
  const result = new Map<number, PdfiumCharacter[]>();
  let line = 1, pos = 0;
  for (const ch of characters) {
    const raw = ch.text;
    let hasBreak = false;
    for (let i = 0; i < raw.length; i++) {
      const code = raw.charCodeAt(i);
      if (code === 10 || code === 13) {
        hasBreak = true;
        break;
      }
    }
    if (!hasBreak) {
      let bucket = result.get(line);
      if (!bucket) result.set(line, bucket = []);
      bucket.push(ch);
      pos += raw.length;
      continue;
    }
    for (let i = 0; i < raw.length; i++) {
      const code = raw.charCodeAt(i);
      if (code === 10) {
        line++;
      } else if (code === 13) {
        if (text.charCodeAt(pos + i + 1) !== 10) line++;
      }
    }
    pos += raw.length;
  }
  return result;
}

function detectScripts(spans: readonly LineCharSpan[], dominantSize: number, dominantBaseline: number): ScriptRange[] {
  const result: ScriptRange[] = [];
  let i = 1;
  while (i < spans.length) {
    const current = spans[i]!;
    const ch = current.char;
    const kind = classifyScript(ch, dominantSize, dominantBaseline);
    if (!kind) {
      i++;
      continue;
    }
    const prev = spans[i - 1]!.char;
    if (isPdfWhitespace(prev.text) || prev.fontSize < dominantSize * 0.85 || !BASE_GLYPH.test(prev.text)) {
      i++;
      continue;
    }
    let j = i;
    let text = '';
    while (j < spans.length && j - i < 10) {
      const next = spans[j]!.char;
      if (isPdfWhitespace(next.text) || classifyScript(next, dominantSize, dominantBaseline) !== kind) break;
      text += next.text;
      j++;
    }
    if (text.length > 0 && !FORBIDDEN_SCRIPT_CHAR.test(text)) {
      result.push({ start: spans[i]!.start, end: spans[j - 1]!.end, kind });
    }
    i = j;
  }
  return result;
}

function classifyScript(ch: PdfiumCharacter, dominantSize: number, dominantBaseline: number): 'super' | 'sub' | undefined {
  if (ch.generated || isPdfWhitespace(ch.text) || ch.horizontalBaseline === undefined) return undefined;
  if (!(ch.fontSize > 0) || ch.fontSize > dominantSize * 0.80 || ch.fontSize < dominantSize * 0.35) return undefined;
  const delta = ch.horizontalBaseline - dominantBaseline;
  if (delta >= dominantSize * 0.18 && delta <= dominantSize * 0.95) return 'super';
  if (-delta >= dominantSize * 0.12 && -delta <= dominantSize * 0.65) return 'sub';
  return undefined;
}

function detectMixedBold(spans: readonly LineCharSpan[], rawLine: string): Range[] {
  let regularCount = 0, boldCount = 0;
  let minRegularWeight = Infinity, maxBoldWeight = 0;
  const boldFlags: (boolean | null)[] = [];
  for (const span of spans) {
    const ch = span.char;
    if (ch.generated || isPdfWhitespace(ch.text)) {
      boldFlags.push(null);
      continue;
    }
    const isBold = (ch.fontWeight !== undefined && ch.fontWeight >= 600)
      || (ch.fontName !== undefined && BOLD_FONT.test(ch.fontName));
    const isRegular = !isBold && ((ch.fontWeight !== undefined && ch.fontWeight > 0 && ch.fontWeight <= 500)
      || (ch.fontName !== undefined && !BOLD_FONT.test(ch.fontName)));
    if (isBold) {
      boldCount++;
      if (ch.fontWeight && ch.fontWeight > maxBoldWeight) maxBoldWeight = ch.fontWeight;
      boldFlags.push(true);
    } else if (isRegular) {
      regularCount++;
      if (ch.fontWeight && ch.fontWeight < minRegularWeight) minRegularWeight = ch.fontWeight;
      boldFlags.push(false);
    } else {
      boldFlags.push(null);
    }
  }
  if (boldCount < 1 || regularCount === 1 || regularCount > 0 && boldCount / (boldCount + regularCount) > 0.70) return [];
  if (regularCount === 0 && (boldCount < 6 || boldCount > 120
    || boldFlags.some((flag, i) => flag === null && !isPdfWhitespace(spans[i]!.char.text)))) return [];
  if (Number.isFinite(minRegularWeight) && maxBoldWeight > 0 && maxBoldWeight - minRegularWeight < 100) return [];

  const ranges: Range[] = [];
  let runStart = -1, lastBold = -1;
  const flush = () => {
    if (runStart >= 0 && lastBold >= runStart) {
      const start = spans[runStart]!.start, end = spans[lastBold]!.end;
      const slice = rawLine.slice(start, end);
      if (HAS_ALNUM.test(slice) && !slice.includes('**')) ranges.push({ start, end });
    }
    runStart = -1;
    lastBold = -1;
  };
  for (let i = 0; i < spans.length; i++) {
    const flag = boldFlags[i];
    if (flag === true) {
      if (runStart < 0) runStart = i;
      lastBold = i;
    } else if (flag === false) {
      flush();
    } else if (runStart >= 0) {
      const next = boldFlags[i + 1];
      if (next !== true || spans[i]!.char.text !== ' ') flush();
    }
  }
  flush();
  return ranges.length <= 6 ? ranges : [];
}

function flaggedRanges(spans: readonly LineCharSpan[], kind: 'red' | 'unverified',
  marked: (char: PdfiumCharacter) => boolean, minimum: number): PdfInlineStyle[] {
  const ranges: PdfInlineStyle[] = [];
  let first = -1, last = -1, count = 0;
  const push = () => {
    if (count >= minimum) ranges.push({ start: spans[first]!.start, end: spans[last]!.end, kind });
    first = last = -1;
    count = 0;
  };
  for (const [index, span] of spans.entries()) {
    if (isPdfWhitespace(span.char.text)) continue;
    if (!marked(span.char)) {
      push();
      continue;
    }
    if (first < 0) first = index;
    last = index;
    count++;
  }
  push();
  return ranges;
}

function detectUnderlinesAndBlanks(
  spans: readonly LineCharSpan[],
  horizontalRules: readonly PdfiumBox[],
  lineLeft: number,
  lineRight: number,
  lineBottom: number,
  pageWidth: number,
): { underlines: Range[]; blanks: number[] } {
  if (!horizontalRules.length) return { underlines: [], blanks: [] };
  const positioned = spans.filter(span => !span.char.generated && span.char.bbox && !isPdfWhitespace(span.char.text));
  if (!positioned.length) return { underlines: [], blanks: [] };

  const underlines: Range[] = [];
  const blankSet = new Set<number>();
  for (const rule of horizontalRules) {
    const ruleWidth = rule[2] - rule[0];
    if (ruleWidth < 6 || ruleWidth > pageWidth * 0.45) continue;
    const ruleCenterY = (rule[1] + rule[3]) / 2;
    if (ruleCenterY < lineBottom - 2.5 || ruleCenterY > lineBottom + 4.5) continue;

    const covered: LineCharSpan[] = [];
    for (const span of positioned) {
      const box = span.char.bbox!;
      const glyphW = Math.max(0.5, box[2] - box[0]);
      const overlap = Math.min(rule[2] + 1, box[2]) - Math.max(rule[0] - 1, box[0]);
      if (overlap / glyphW >= 0.35) covered.push(span);
    }

    if (covered.length > 0) {
      const spanLeft = Math.min(...covered.map(s => s.char.bbox![0]));
      const spanRight = Math.max(...covered.map(s => s.char.bbox![2]));
      const spanBottom = Math.max(...covered.map(s => s.char.bbox![3]));
      const spanWidth = spanRight - spanLeft;
      const overlap = Math.min(rule[2], spanRight) - Math.max(rule[0], spanLeft);
      if (spanWidth > 0 && overlap / spanWidth >= 0.75
        && ruleWidth >= spanWidth * 0.70 && ruleWidth <= spanWidth * 1.45
        && ruleCenterY >= spanBottom - 1.5 && ruleCenterY <= spanBottom + 4.5
        && (covered.length < positioned.length || ruleWidth < pageWidth * 0.25)) {
        const start = covered[0]!.start;
        const end = covered.at(-1)!.end;
        if (!underlines.some(u => u.start < end && start < u.end)) {
          underlines.push({ start, end });
        }
      }
      continue;
    }

    if (ruleWidth >= 14 && ruleWidth <= Math.min(220, pageWidth * 0.42)
      && rule[0] >= lineLeft - 6 && rule[2] <= lineRight + 36) {
      let before: LineCharSpan | undefined;
      let after: LineCharSpan | undefined;
      for (const span of positioned) {
        const box = span.char.bbox!;
        if (box[2] <= rule[0] + 2) {
          if (!before || box[2] > before.char.bbox![2]) before = span;
        } else if (box[0] >= rule[2] - 2) {
          if (!after || box[0] < after.char.bbox![0]) after = span;
        }
      }
      const insertAt = before ? before.end : after ? after.start : undefined;
      if (insertAt !== undefined) blankSet.add(insertAt);
    }
  }
  return {
    underlines: underlines.sort((a, b) => a.start - b.start),
    blanks: [...blankSet].sort((a, b) => a - b),
  };
}

export function pdfInlineStyles(
  rawLine: string,
  lineChars: readonly PdfiumCharacter[] | undefined,
  horizontalRules: readonly PdfiumBox[],
  pageWidth: number,
): PdfInlineStyle[] {
  if (!rawLine || !lineChars?.length) return [];
  const spans: LineCharSpan[] = [];
  let offset = 0;
  for (let i = 0; i < lineChars.length; i++) {
    const ch = lineChars[i]!;
    const end = offset + ch.text.length;
    spans.push({ index: i, start: offset, end, char: ch });
    offset = end;
  }
  if (offset !== rawLine.length || lineChars.some(char => char.textRenderMode === 3 || char.textRenderMode === 7)
    || lineChars.map(char => char.text).join('') !== rawLine) return [];

  const sizes: number[] = [];
  let lineLeft = Infinity, lineRight = -Infinity, lineBottom = -Infinity;
  for (const span of spans) {
    const ch = span.char;
    if (ch.generated || isPdfWhitespace(ch.text)) continue;
    if (ch.fontSize > 0) sizes.push(ch.fontSize);
    if (ch.bbox) {
      lineLeft = Math.min(lineLeft, ch.bbox[0]);
      lineRight = Math.max(lineRight, ch.bbox[2]);
      lineBottom = Math.max(lineBottom, ch.bbox[3]);
    }
  }
  if (!sizes.length) return [];
  const dominantSize = median(sizes);
  const baselines: number[] = [];
  for (const span of spans) {
    const ch = span.char;
    if (ch.generated || isPdfWhitespace(ch.text) || ch.horizontalBaseline === undefined) continue;
    if (ch.fontSize >= dominantSize * 0.85 && ch.fontSize <= dominantSize * 1.15) {
      baselines.push(ch.horizontalBaseline);
    }
  }
  const dominantBaseline = baselines.length ? median(baselines) : undefined;

  const scripts = dominantBaseline !== undefined ? detectScripts(spans, dominantSize, dominantBaseline) : [];
  const bolds = detectMixedBold(spans, rawLine);
  const { underlines, blanks } = Number.isFinite(lineLeft) && Number.isFinite(lineBottom)
    ? detectUnderlinesAndBlanks(spans, horizontalRules, lineLeft, lineRight, lineBottom, pageWidth)
    : { underlines: [], blanks: [] };
  const unverified = flaggedRanges(spans, 'unverified', char => char.unverifiedFontId !== undefined, 1)
    .filter(({ start, end }) => Array.from(rawLine.slice(start, end)).some(char =>
      char !== '\ufffd' && !isPdfWhitespace(char) && !hasUnescapedPdfControls(char)));

  const styles: PdfInlineStyle[] = [
    ...scripts,
    ...underlines.map(range => ({ ...range, kind: 'underline' as const })),
    ...flaggedRanges(spans, 'red', char => char.redText === true, 2),
    ...unverified,
    ...bolds.map(range => ({ ...range, kind: 'bold' as const })),
    ...blanks.map(start => ({ start, end: start, kind: 'blank' as const })),
  ];
  const selected: PdfInlineStyle[] = [];
  for (const style of styles) {
    if (selected.some(other => style.start < other.start && other.start < style.end && style.end < other.end
      || other.start < style.start && style.start < other.end && other.end < style.end)) continue;
    selected.push(style);
  }
  return selected.sort((a, b) => a.start - b.start || b.end - a.end);
}

const styleTokens = {
  underline: ['<u>', '</u>'],
  bold: ['<strong>', '</strong>'],
  super: ['^{', '}'],
  sub: ['_{', '}'],
  red: ['<span style="color:red">', '</span>'],
  unverified: ['<span data-pdf-encoding="unverified">', '</span>'],
} as const;

const reservedInlineSource = /(?:<\/?(?:u|strong|span)>|<span (?:style="color:red"|data-pdf-encoding="unverified")>|\[blank\])/giu;

export function escapePdfInlineSource(text: string): string {
  return text.replace(reservedInlineSource, '\\$&');
}

export function validPdfInlineStyles(value: unknown, text: string): value is PdfInlineStyle[] {
  if (!Array.isArray(value) || !value.length || value.length > text.length * 2 + 1) return false;
  const opened: number[] = [];
  let previousStart = -1;
  const splitsPair = (offset: number) => /[\ud800-\udbff][\udc00-\udfff]/.test(text.slice(Math.max(0, offset - 1), offset + 1));
  for (const item of value) {
    if (!item || typeof item !== 'object') return false;
    const { start, end, kind } = item;
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || start < previousStart
      || end < start || end > text.length || splitsPair(start) || splitsPair(end)) return false;
    if (kind === 'blank' ? start !== end : (typeof kind !== 'string' || !Object.hasOwn(styleTokens, kind) || start === end)) return false;
    while (opened.length && opened.at(-1)! <= start) opened.pop();
    if (opened.length && end > opened.at(-1)!) return false;
    if (kind !== 'blank') opened.push(end);
    previousStart = start;
  }
  return true;
}

export function renderPdfInlineStyles(rawLine: string, styles: readonly PdfInlineStyle[], sourceOffsets: readonly number[] = []) {
  const sourceEscapes = new Set([...rawLine.matchAll(reservedInlineSource)].map(match => match.index));
  if (!styles.length && !sourceEscapes.size) return { text: rawLine, offsets: sourceOffsets, sourceEscaped: false };
  const opens = new Map<number, string[]>();
  const closes = new Map<number, string[]>();
  const blankPositions = new Set<number>();

  for (const { start, end, kind } of styles) {
    if (kind === 'blank') {
      blankPositions.add(start);
      continue;
    }
    const [open, close] = styleTokens[kind];
    const opening = opens.get(start);
    if (opening) opening.push(open);
    else opens.set(start, [open]);
    const closing = closes.get(end);
    if (closing) closing.unshift(close);
    else closes.set(end, [close]);
  }

  const offsets: number[] = [];
  let text = '';
  let nextOffset = 0;
  for (let pos = 0; pos <= rawLine.length; pos++) {
    const closeTokens = closes.get(pos);
    if (closeTokens) text += closeTokens.join('');
    if (blankPositions.has(pos)) {
      const prevChar = rawLine[pos - 1];
      const nextChar = rawLine[pos];
      const lead = prevChar && !isPdfWhitespace(prevChar) ? ' ' : '';
      const trail = nextChar && !isPdfWhitespace(nextChar) ? ' ' : '';
      text += `${lead}[blank]${trail}`;
    }
    const openTokens = opens.get(pos);
    if (openTokens) text += openTokens.join('');
    if (sourceEscapes.has(pos)) text += '\\';
    if (pos === sourceOffsets[nextOffset]) {
      offsets.push(text.length);
      nextOffset++;
    }
    if (pos < rawLine.length) text += rawLine[pos]!;
  }
  return { text, offsets, sourceEscaped: sourceEscapes.size > 0 };
}
