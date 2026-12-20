import { PDF_RED_LINE, PDF_STYLE_TOKENS as styleTokens, RESERVED_PDF_INLINE as reservedInlineSource } from '../inline-markup.js';
import { emphasisCss } from '../text-emphasis.js';
import { parenthesisStyles, validParentheses, type MathFences } from './pdf-native-math-fences.js';
import type { FencePair } from './pdfium-engine-compound.js';
import type { PdfInlineGraphics } from './pdf-native-inline-graphics.js';
import { isPdfWhitespace } from './pdf-native-source.js';
import { hasUnescapedPdfControls } from './pdf-native-diagnostics.js';
import { pdfScriptRuns } from './pdf-native-script-geometry.js';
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

export interface PdfInlineStyle extends Range {
  kind: keyof typeof styleTokens | 'blank' | 'graphic';
  pair?: FencePair;
  compact?: true;
  bbox?: PdfiumBox;
}

const BOLD_FONT = /bold|black|heavy|semibold|demibold/iu;
const HAS_ALNUM = /[\p{L}\p{N}]/u;

function median(values: number[]): number {
  values.sort((a, b) => a - b);
  const middle = values.length >>> 1;
  return values.length % 2 ? values[middle]! : (values[middle - 1]! + values[middle]!) / 2;
}

export function collectHorizontalStyleRules(
  filledRules?: readonly PdfiumBox[],
  strokedHorizontalRules?: readonly PdfiumBox[],
  arrowShafts?: ReadonlySet<PdfiumBox>,
): PdfiumBox[] {
  const rules: PdfiumBox[] = [];
  const vertical = filledRules?.filter(box => box[3] - box[1] > box[2] - box[0]) ?? [];
  for (const source of [filledRules, strokedHorizontalRules]) {
    if (!source) continue;
    for (const box of source) {
      if (arrowShafts?.has(box)) continue;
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
    const weight = ch.fontWeight !== undefined && ch.fontWeight >= 100 && ch.fontWeight <= 1000 ? ch.fontWeight : undefined;
    const namedBold = ch.fontName !== undefined && BOLD_FONT.test(ch.fontName);
    const isBold = namedBold || weight !== undefined && weight >= 600;
    const isRegular = !isBold && (ch.fontName !== undefined || weight !== undefined && weight <= 500);
    if (isBold) {
      boldCount++;
      if (weight !== undefined && weight > maxBoldWeight) maxBoldWeight = weight;
      boldFlags.push(true);
    } else if (isRegular) {
      regularCount++;
      if (weight !== undefined && weight < minRegularWeight) minRegularWeight = weight;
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

function flaggedRanges(spans: readonly LineCharSpan[], kind: 'red' | 'unverified' | 'underDot',
  marked: (char: PdfiumCharacter) => boolean, minimum: number): PdfInlineStyle[] {
  const ranges: PdfInlineStyle[] = [];
  let first = -1, last = -1, count = 0;
  const push = () => {
    if (count >= minimum) ranges.push({ start: spans[first]!.start, end: spans[last]!.end, kind });
    first = last = -1;
    count = 0;
  };
  for (const [index, span] of spans.entries()) {
    if (kind !== 'underDot' && isPdfWhitespace(span.char.text) && (kind !== 'unverified' || !hasUnescapedPdfControls(span.char.text))) continue;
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
  pageTop?: number,
): { underlines: Range[]; blanks: number[] } {
  if (!horizontalRules.length) return { underlines: [], blanks: [] };
  const positioned = spans.filter(span => !span.char.generated && span.char.bbox && !isPdfWhitespace(span.char.text));
  if (!positioned.length) return { underlines: [], blanks: [] };

  const fontSizes = positioned.map(span => span.char.fontSize).filter(size => Number.isFinite(size) && size > 0);
  const dominantSize = fontSizes.length ? median(fontSizes) : 0;
  const baselines = positioned
    .filter(span => span.char.fontSize >= dominantSize * 0.85)
    .map(span => span.char.horizontalBaseline)
    .filter((value): value is number => value !== undefined && Number.isFinite(value));
  const baseline = pageTop !== undefined && baselines.length ? pageTop - median(baselines) : lineBottom;
  const shortPrompt = /(?:[：:(（]|\p{Ll}{2,}|\p{Script=Han}{2,})$/u.test(positioned.map(span => span.char.text).join(''));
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

    if (ruleWidth >= Math.max(18, dominantSize * 1.6) && ruleWidth <= Math.min(220, pageWidth * 0.42)
      && ruleCenterY >= baseline - 2 && ruleCenterY <= baseline + 3.5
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
      if (positioned.length < 6 && !(shortPrompt && before && rule[0] - before.char.bbox![2] <= 1.5 * dominantSize)) continue;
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
  pageTop?: number,
  graphics?: PdfInlineGraphics,
  sourceLines?: readonly number[],
  fences?: MathFences,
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

  let hasPositionedText = false;
  let lineLeft = Infinity, lineRight = -Infinity, lineBottom = -Infinity;
  for (const span of spans) {
    const ch = span.char;
    if (ch.generated || isPdfWhitespace(ch.text)) continue;
    if (ch.fontSize > 0) hasPositionedText = true;
    if (ch.bbox) {
      lineLeft = Math.min(lineLeft, ch.bbox[0]);
      lineRight = Math.max(lineRight, ch.bbox[2]);
      lineBottom = Math.max(lineBottom, ch.bbox[3]);
    }
  }
  if (!hasPositionedText) return [];
  const scripts = pdfScriptRuns(lineChars).map(({ start, end, kind }) =>
    ({ start: spans[start]!.start, end: spans[end - 1]!.end, kind }));
  const bolds = detectMixedBold(spans, rawLine);
  const { underlines, blanks } = Number.isFinite(lineLeft) && Number.isFinite(lineBottom)
    ? detectUnderlinesAndBlanks(spans, horizontalRules, lineLeft, lineRight, lineBottom, pageWidth, pageTop)
    : { underlines: [], blanks: [] };
  const markers = graphics ? [...graphics.markers(spans, sourceLines)] : [];
  const marked = markers.length ? new Set(markers.map(item => item.start)) : undefined;
  const styles: PdfInlineStyle[] = [
    ...flaggedRanges(spans, 'underDot', char => char.underDot === true, 1),
    ...parenthesisStyles(rawLine, spans, fences),
    ...scripts,
    ...underlines.map(range => ({ ...range, kind: 'underline' as const })),
    ...flaggedRanges(spans, 'red', char => char.redText === true, 2),
    ...bolds.map(range => ({ ...range, kind: 'bold' as const })),
    ...markers,
    ...blanks.filter(start => !marked?.has(start)).map(start => ({ start, end: start, kind: 'blank' as const })),
  ];
  const selected: PdfInlineStyle[] = [];
  // Some applications paint URL underlines as disconnected fragments.
  // Partial styling must not split a usable address into isolated letters.
  const links = underlines.length && /https?:\/\//iu.test(rawLine)
    ? [...rawLine.matchAll(/https?:\/\/[^\s<>"\u0000-\u001f]+/giu)] : [];
  for (const style of styles) {
    if (style.kind === 'underline' && links.some(m => style.start >= m.index && style.end <= m.index + m[0].length
      && style.end - style.start < m[0].length)) continue;
    if (selected.some(other => style.start < other.start && other.start < style.end && style.end < other.end
      || other.start < style.start && style.start < other.end && other.end < style.end)) continue;
    selected.push(style);
  }
  const styledBoundaries = new Set(selected.filter(style => style.start !== style.end).flatMap(style => [style.start, style.end]));
  const bounds = [...styledBoundaries].sort((a, b) => a - b);
  let index = 0;
  for (const style of flaggedRanges(spans, 'unverified', char => char.unverifiedFontId !== undefined, 1)) {
    let start = style.start;
    while (index < bounds.length && bounds[index]! <= start) index++;
    while (index < bounds.length && bounds[index]! < style.end) {
      const end = bounds[index++]!;
      selected.push({ kind: style.kind, start, end });
      start = end;
    }
    selected.push({ ...style, start });
  }
  return selected.sort((a, b) => a.start - b.start || b.end - a.end);
}

const htmlTokens: Record<keyof typeof styleTokens, readonly [string, string]> = {
  ...styleTokens,
  underDot: ['<span data-emphasis="underDot" style="' + emphasisCss('underDot').join(';') + '">', '</span>'],
  super: ['<sup>', '</sup>'],
  sub: ['<sub>', '</sub>'],
};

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
    if (kind === 'parentheses') {
      if (start === end || !validParentheses(item.pair, text, start, end)
        || item.compact !== undefined && (item.compact !== true || text[start - 1] !== ' ')) return false;
    } else if (kind === 'graphic') {
      const box = item.bbox;
      if (start !== end || !Array.isArray(box) || box.length !== 4 || !box.every(Number.isFinite)
        || box[0] < 0 || box[1] < 0 || box[0] >= box[2] || box[1] >= box[3]) return false;
    } else if (kind === 'blank' ? start !== end : (typeof kind !== 'string' || !Object.hasOwn(styleTokens, kind) || start === end)) return false;
    while (opened.length && opened.at(-1)! <= start) opened.pop();
    if (opened.length && end > opened.at(-1)!) return false;
    if (start !== end) opened.push(end);
    previousStart = start;
  }
  return true;
}

export function renderPdfInlineStyles(rawLine: string, styles: readonly PdfInlineStyle[], sourceOffsets: readonly number[] = [],
  encodeHtml?: (text: string) => string) {
  const sourceEscapes = new Set(encodeHtml ? [] : [...rawLine.matchAll(reservedInlineSource)].map(match => match.index));
  if (!styles.length && !sourceEscapes.size) return { text: encodeHtml ? encodeHtml(rawLine) : rawLine, offsets: sourceOffsets, sourceEscaped: false };
  const opens = new Map<number, string[]>();
  const closes = new Map<number, string[]>();
  const markers = new Map<number, string>();
  const omitted = new Set(styles.filter(s => s.kind === 'parentheses' && s.compact).map(s => s.start - 1));

  for (const { start, end, kind } of styles) {
    if (kind === 'blank' || kind === 'graphic') {
      markers.set(start, '[' + kind + ']');
      continue;
    }
    const [open, close] = !encodeHtml && kind === 'red' && start === 0 && end === rawLine.length
      ? [PDF_RED_LINE, ''] as const : (encodeHtml ? htmlTokens : styleTokens)[kind];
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
    const marker = markers.get(pos);
    if (marker) {
      const prevChar = rawLine[pos - 1];
      const nextChar = rawLine[pos];
      const lead = prevChar && !isPdfWhitespace(prevChar) ? ' ' : '';
      const trail = nextChar && !isPdfWhitespace(nextChar) ? ' ' : '';
      text += `${lead}${marker}${trail}`;
    }
    const openTokens = opens.get(pos);
    if (openTokens) text += openTokens.join('');
    if (sourceEscapes.has(pos)) text += '\\';
    if (pos === sourceOffsets[nextOffset]) {
      offsets.push(text.length);
      nextOffset++;
    }
    if (pos < rawLine.length && !omitted.has(pos)) {
      const ch = rawLine[pos]!;
      text += encodeHtml && (ch === '<' || ch === '>' || ch === '&' || ch === '"') ? encodeHtml(ch) : ch;
    }
  }
  return { text, offsets, sourceEscaped: sourceEscapes.size > 0 };
}
