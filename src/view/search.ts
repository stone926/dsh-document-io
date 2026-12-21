import { mathQuery, mathVariant, type MathQuery } from './search-math.js';
import { CONTINUATION_PREFIX } from '../inline-markup.js';
import { cellMatchKey, type CellMatch, type CellLocation } from './cell-matches.js';
import { documentField } from '../document-fields.js';
import { sheetReference } from './worksheet-reference.js';
import type { ViewPlan } from './plan.js';
import type { FrozenReading } from '../reading-navigation.js';
import type { LineBlock } from '../grid-types.js';
import type { ResourceAlert } from '../resource-types.js';
import { isEbook, isPresentation, isWorkbook } from '../document-formats.js';
import { currentRecoveryMode } from '../recovery-policy.js';
import { codePointLength } from '../presentation/escape.js';
import { SCAN_CHUNK_LINES } from '../reading-navigation.js';
import {
  displaySpanForMatch, projectLineForSearch, stripLayoutInvisible,
  utf16OffsetInSource, type LineProjection, type MappedText, type SearchMatchKind,
} from './search-projection.js';
import {
  acrossRegex, joinPair, literalTransform, matchRegex, maySpanLines, MAX_JOIN_LINES, type JoinLine,
} from './search-window.js';
export { MAX_JOIN_LINES } from './search-window.js';

export interface SearchHit extends CellLocation {
  number: number;
  endNumber?: number;
  text: string;
  position: number;
  length: number;
  kind: SearchMatchKind;
}

function findInVariant(
  variant: MappedText,
  foldedPattern: string,
  foldedNoInvisible: string,
  patternHasInvisible: boolean,
  raw: boolean,
  transform: (text: string) => string,
): { foldedStart: number; foldedLength: number; kind: SearchMatchKind; effective: MappedText } | undefined {
  const exactFolded = transform(variant.text);
  const direct = exactFolded.indexOf(foldedPattern);
  if (direct >= 0) {
    return { foldedStart: direct, foldedLength: foldedPattern.length, kind: variant.kind, effective: variant };
  }
  if (!raw && !patternHasInvisible && foldedNoInvisible) {
    const stripped = stripLayoutInvisible(variant.text);
    if (stripped.map) {
      const normalizedFolded = transform(stripped.text);
      const pos = normalizedFolded.indexOf(foldedNoInvisible);
      if (pos >= 0) {
        const composedMap = variant.map
          ? stripped.map.map(idx => variant.map![Math.min(idx, variant.map!.length - 1)]!)
          : stripped.map;
        const effective: MappedText = {
          text: stripped.text,
          map: variant.displayStart === undefined ? composedMap : undefined,
          displayStart: variant.displayStart,
          displayEnd: variant.displayEnd,
          kind: variant.kind === 'exact' ? 'layout-controls' : variant.kind,
        };
        return {
          foldedStart: pos,
          foldedLength: foldedNoInvisible.length,
          kind: effective.kind,
          effective,
        };
      }
    }
  }
  return undefined;
}

function scanBlocks(blocks: readonly LineBlock[]) {
  const ordered = [...blocks].sort((a, b) => a.startLine - b.startLine);
  let next = 0;
  let active: LineBlock[] = [];
  return (line: number): LineBlock | undefined => {
    active = active.filter(block => block.endLine >= line);
    while (next < ordered.length && ordered[next]!.startLine <= line) {
      const block = ordered[next++]!;
      if (block.endLine >= line) active.push(block);
    }
    let inner: LineBlock | undefined;
    for (const block of active) {
      if (!inner || block.endLine - block.startLine <= inner.endLine - inner.startLine) inner = block;
    }
    return inner;
  };
}

type SearchLine = LineProjection & { block?: LineBlock };

function sameUnit(frozen: FrozenReading, lineA: number, lineB: number): boolean {
  const spans = frozen.units?.spans;
  if (!spans?.length) return true;
  let low = 0;
  let high = spans.length - 1;
  while (low <= high) {
    const mid = (low + high) >> 1;
    const span = spans[mid]!;
    if (lineA < span.startLine) high = mid - 1;
    else if (lineA > span.endLine) low = mid + 1;
    else return lineB <= span.endLine;
  }
  return false;
}

const SENTENCE_TERMINAL = /[。！？.!?:：;；][”’"')）】]*\s*$/u;
const NEW_ITEM_START = /^\s*(?:[-*•·⚫▪▸►$]|\[|#{1,6}\s|(?:\d+|[a-zA-Z]|[一二三四五六七八九十]+)[.、)）](?!\d)|[(（]\d+[)）])/u;

function canJoinPresentationBlocks(
  a: LineBlock | undefined, b: LineBlock | undefined, prev: string, next: string, heuristic: boolean,
): boolean {
  if (!a?.prose || !b?.prose || a.generated || b.generated || a.contentLayer !== 'body' || b.contentLayer !== 'body'
    || a.label !== 'paragraph' || b.label !== 'paragraph' || a.mapping?.startsWith('source-table-') || b.mapping?.startsWith('source-table-')
    || SENTENCE_TERMINAL.test(prev) || NEW_ITEM_START.test(prev) || NEW_ITEM_START.test(next)) return false;
  const first = a.locations?.[0], second = b.locations?.[0];
  if (!first?.page || first.page !== second?.page) return false;
  if (a.prose.shape === b.prose.shape) return b.prose.paragraph === a.prose.paragraph + 1;
  const left = first.bbox, right = second.bbox;
  const sizeA = a.prose.emuPerEm, sizeB = b.prose.emuPerEm;
  if (!heuristic || !left || !right || !sizeA || !sizeB) return false;
  const em = Math.min(sizeA, sizeB);
  if (Math.max(sizeA, sizeB) > em * 1.15) return false;
  const height = Math.min(left.b - left.t, right.b - right.t);
  if (height <= 0 || Math.max(left.b - left.t, right.b - right.t) > 2.5 * em) return false;
  const vertical = right.t - left.b, horizontal = right.l - left.r;
  return (Math.abs(left.l - right.l) <= 1.2 * em && vertical >= 0 && vertical <= 1.6 * height)
    || (Math.abs(left.t - right.t) <= 0.4 * height && horizontal >= 0 && horizontal <= 1.5 * em);
}

function canJoinNext(
  frozen: FrozenReading,
  lineA: number,
  lineB: number,
  projA: SearchLine,
  projB: SearchLine,
  normalized = true,
): boolean {
  if (!projA.joinable || !projB.joinable) return false;
  if (frozen.headingStarts.has(lineB)) return false;
  if (!sameUnit(frozen, lineA, lineB)) return false;
  const nextRaw = frozen.lines[lineB - 1] ?? '';
  if (/^\s*#{1,6}\s/u.test(nextRaw)) return false;
  const a = projA.block, b = projB.block;
  if (a || b) {
    if (a === b) return !a?.mapping?.startsWith('source-table-') || generatedContinuation(frozen, lineB, b);
    if (a?.mapping?.startsWith('source-table-') && a.blockId && a.blockId === b?.blockId) return generatedContinuation(frozen, lineB, b);
    if (isPresentation(frozen.source.format)) {
      return canJoinPresentationBlocks(a, b, frozen.lines[lineA - 1] ?? '', nextRaw,
        normalized && (frozen.recoveryMode ?? currentRecoveryMode()) === 'heuristic');
    }
    return false;
  }
  return !isEbook(frozen.source.format) || nextRaw.startsWith(CONTINUATION_PREFIX);
}

function generatedContinuation(frozen: FrozenReading, line: number, block?: LineBlock) {
  return (isPresentation(frozen.source.format) || frozen.source.format === 'pdf' || !!block?.mapping?.startsWith('source-table-'))
    && frozen.lines[line - 1]?.startsWith(CONTINUATION_PREFIX) === true;
}

// Allow a delimiter on another display line to validate a math command.
// Only use generated continuations of this block. The surrounding text is
// context, never part of the match or the displayed excerpt.
function mathContext(frozen: FrozenReading, first: number, last: number, block?: LineBlock) {
  if (!block || block.startLine === block.endLine) return;
  let start = first, end = last, size = 0;
  const linked = (n: number) => generatedContinuation(frozen, n, block)
    && !frozen.headingStarts.has(n) && sameUnit(frozen, n - 1, n);
  while (start > 1 && start > block.startLine && linked(start)) {
    size += frozen.lines[start - 2]!.length;
    if (end - start + 1 >= MAX_JOIN_LINES || size > 32768) return;
    start--;
  }
  while (end < frozen.lines.length && end < block.endLine && linked(end + 1)) {
    size += frozen.lines[end]!.length;
    if (end - start + 1 >= MAX_JOIN_LINES || size > 32768) return;
    end++;
  }
  if (start === first && end === last) return;
  const part = (from: number, to: number) => frozen.lines.slice(from - 1, to)
    .map((s, i) => from + i === start ? s : s.slice(CONTINUATION_PREFIX.length)).join('');
  return { before: part(start, first - 1), after: part(last + 1, end) };
}

function regexLines(frozen: FrozenReading, start: number, last: number, get: (n: number) => SearchLine,
  regex: Extract<ViewPlan['operation'], { kind: 'regex' }>): SearchHit | undefined {
  const lines: JoinLine[] = [];
  for (let n = start; n <= last && lines.length < MAX_JOIN_LINES; n++) {
    const line = get(n);
    if (!line.joinable || (n > start && !canJoinNext(frozen, n - 1, n, get(n - 1), line, !regex.raw))) break;
    const primary = line.variants.find(v => v.kind === 'exact' && !v.clipped);
    if (!primary) break;
    lines.push({ text: primary.text, soft: line.endsWithSoftHyphen, layoutText: line.joinText,
      continued: n > start && generatedContinuation(frozen, n, line.block) });
  }
  const hit = acrossRegex(regex, lines);
  if (!hit) return undefined;
  const number = start + hit.length - 1;
  const text = frozen.lines.slice(start - 1, number).join('\n');
  const originalOffset = (n: number, offset: number) => get(n).variants.find(v => v.kind === 'exact' && !v.clipped)?.map?.[offset] ?? offset;
  const position = codePointLength(text.slice(0, originalOffset(start, hit[0]!.start)));
  const end = text.length - frozen.lines[number - 1]!.length + originalOffset(number, hit.at(-1)!.end);
  return { number: start, endNumber: number, kind: 'exact', text, position, length: codePointLength(text.slice(0, end)) - position };
}

function matchAcrossLines(
  frozen: FrozenReading,
  startNumber: number,
  lastAllowed: number,
  getProjection: (lineNumber: number) => SearchLine,
  foldedPattern: string,
  foldedNoInvisible: string,
  patternHasInvisible: boolean,
  transform: (text: string) => string,
  symbols?: MathQuery,
): SearchHit | undefined {
  const first = getProjection(startNumber);
  if (!first.joinable || !first.joinText) return undefined;

  let joined = first.joinText;
  const lineRanges: { line: number; start: number; end: number; trim: number; dehyphenated?: boolean }[] = [
    { line: startNumber, start: 0, end: joined.length, trim: 0 },
  ];
  let currentProj = first;
  let lastLine = startNumber;
  let extraChars = 0;

  while (lastLine < lastAllowed && lineRanges.length < MAX_JOIN_LINES) {
    const nextLine = lastLine + 1;
    const nextProj = getProjection(nextLine);
    if (!canJoinNext(frozen, lastLine, nextLine, currentProj, nextProj) || !nextProj.joinText) {
      break;
    }
    const dropHyphen = Boolean(currentProj.endsWithSoftHyphen);
    const { separator, leftTrimmed, rightTrimmed } = joinPair(joined, nextProj.joinText, dropHyphen,
      generatedContinuation(frozen, nextLine, nextProj.block));
    if (!leftTrimmed || !rightTrimmed) break;
    const previous = lineRanges[lineRanges.length - 1]!;
    previous.end = leftTrimmed.length;
    if (dropHyphen) previous.dehyphenated = true;
    const nextStart = leftTrimmed.length + separator.length;
    joined = leftTrimmed + separator + rightTrimmed;
    lineRanges.push({ line: nextLine, start: nextStart, end: joined.length, trim: nextProj.joinText.length - rightTrimmed.length });
    extraChars += separator.length + rightTrimmed.length;
    currentProj = nextProj;
    lastLine = nextLine;
    if (extraChars >= foldedPattern.length + 16 && !(symbols && generatedContinuation(frozen, lastLine + 1, currentProj.block))) break;
  }

  if (lineRanges.length < 2) return undefined;

  const firstEnd = lineRanges[0]!.end;
  const firstFoldedEnd = transform(joined.slice(0, firstEnd)).length;

  const tryMatch = (candidateText: string, pat: string, map?: readonly number[], math = false) => {
    const folded = transform(candidateText);
    const limit = math ? folded.length : Math.min(folded.length, map ? transform(stripLayoutInvisible(joined.slice(0, firstEnd)).text).length : firstFoldedEnd);
    let searchFrom = 0;
    while (searchFrom < limit) {
      const idx = folded.indexOf(pat, searchFrom);
      if (idx < 0 || idx >= limit) return undefined;
      const rawStart = utf16OffsetInSource(candidateText, idx, transform);
      const rawEnd = Math.max(rawStart + 1, utf16OffsetInSource(candidateText, idx + pat.length, transform));
      const start = map?.[rawStart] ?? rawStart;
      const end = map?.[rawEnd] ?? rawEnd;
      if (start >= firstEnd) return;
      if (end > lineRanges[1]!.start) return { start, end, ignoredControls: Boolean(map), math };
      searchFrom = idx + 1;
    }
    return undefined;
  };

  let hit = tryMatch(joined, foldedPattern);
  if (!hit && !patternHasInvisible && foldedNoInvisible) {
    const stripped = stripLayoutInvisible(joined);
    if (stripped.map) hit = tryMatch(stripped.text, foldedNoInvisible, stripped.map);
  }
  if (!hit && symbols && first.block && lineRanges.every(({ line }) => getProjection(line).block === first.block
      && (line === startNumber || generatedContinuation(frozen, line, first.block)))) {
    const alias = mathVariant({ text: joined, kind: 'exact' }, symbols, mathContext(frozen, startNumber, lastLine, first.block));
    if (alias) hit = tryMatch(alias.text, foldedPattern, alias.map, true);
  }
  if (!hit) return undefined;

  const matchedLines = lineRanges.filter(range => range.start < hit.end);
  const last = matchedLines.at(-1)!;
  let display = '';
  let displayEnd = 0;
  for (const range of matchedLines) {
    const original = frozen.lines[range.line - 1]!;
    const prefix = range.line > startNumber ? /^\[continued\] /u.exec(original)?.[0].length ?? 0 : 0;
    if (display && !generatedContinuation(frozen, range.line, getProjection(range.line).block)) display += ' ';
    if (range === last) {
      const localEnd = hit.end - range.start + range.trim;
      const offset = getProjection(range.line).joinMap?.[localEnd] ?? localEnd;
      displayEnd = display.length + Math.max(0, offset - prefix);
    }
    const body = original.slice(prefix);
    display += range !== last && generatedContinuation(frozen, range.line + 1, getProjection(range.line + 1).block) ? body : body.trimEnd();
  }
  const displayStart = first.joinMap?.[hit.start] ?? hit.start;
  const kind: SearchMatchKind = matchedLines.slice(0, -1).some(range => range.dehyphenated) ? 'dehyphenated'
    : hit.math ? 'math-symbol' : hit.ignoredControls ? 'layout-controls'
    : matchedLines.some(range => getProjection(range.line).joinKind === 'ruby-base') ? 'ruby-base' : 'exact';
  return {
    number: startNumber, endNumber: last.line, kind, text: display,
    position: codePointLength(display.slice(0, displayStart)),
    length: Math.max(1, codePointLength(display.slice(displayStart, displayEnd))),
  };
}

// One ordered scanner per leaf, including when the selected lines span many pages or gaps.
export function createSearch(frozen: FrozenReading, pattern: string, filter?: Pick<ViewPlan, 'operation' | 'field'>) {
  const regex = filter?.operation.kind === 'regex' ? filter.operation : undefined;
  const literal = filter?.operation.kind === 'literal' ? filter.operation : undefined;
  const rawMode = regex ? regex.raw : literal?.raw ?? false;
  const ignoreCase = regex ? regex.ignoreCase : literal?.ignoreCase ?? true;
  const transform = literalTransform(ignoreCase, rawMode);
  const detail = documentField(frozen.route);
  const symbols = !regex && !detail && !isWorkbook(frozen.source.format) && !rawMode ? mathQuery(pattern) : undefined;
  const multiline = regex && !filter?.field && maySpanLines(regex);
  const foldedPattern = regex ? '' : transform(pattern);
  const strippedPattern = rawMode ? { text: pattern } : stripLayoutInvisible(pattern);
  const patternHasInvisible = !rawMode && Boolean(strippedPattern.map);
  const foldedNoInvisible = patternHasInvisible ? '' : regex ? '' : transform(strippedPattern.text);
  const cellNewlineQuery = !regex && isWorkbook(frozen.source.format) && !rawMode && pattern.includes('\\n')
    ? transform(pattern.replaceAll('\\n', '\n')) : undefined;
  const blockAt = scanBlocks(frozen.searchContext?.blocks ?? []);
  const cache = new Map<number, SearchLine>();

  const getProjection = (lineNumber: number): SearchLine => {
    const cached = cache.get(lineNumber);
    if (cached) return cached;
    const raw = frozen.lines[lineNumber - 1] ?? '';
    const block = blockAt(lineNumber);
    const layoutNote = frozen.route.startsWith('layout/pages/') && (lineNumber === 1 || lineNumber === frozen.totalLines);
    const start = block?.fieldStart ?? 0;
    const lines: LineProjection = block?.generated || layoutNote ? { variants: [], joinable: false }
      : detail ? { variants: [{ text: raw.slice(start), kind: 'exact', field: detail,
        ...(start && { map: Array.from({ length: raw.length - start + 1 }, (_, i) => i + start) }) }], joinable: false }
      : projectLineForSearch(
      raw,
      frozen.source.format,
      frozen.searchContext?.rubyLines?.[lineNumber],
      frozen.searchContext?.softHyphens?.[lineNumber],
      block?.startLine === lineNumber ? block.sourceFurniture : undefined,
    );
    if (symbols && (symbols.script || raw.includes('\\'))) {
      const context = symbols.commands.size && lines.joinable && raw.includes('\\')
        ? mathContext(frozen, lineNumber, lineNumber, block) : undefined;
      const extra = lines.variants.flatMap(variant => mathVariant(variant, symbols, context) ?? []);
      if (extra.length) lines.variants.push(...extra);
    }
    const projected = { ...lines, block };
    cache.set(lineNumber, projected);
    if (cache.size > MAX_JOIN_LINES * 4) {
      const oldest = cache.keys().next().value;
      if (oldest !== undefined) cache.delete(oldest);
    }
    return projected;
  };

  let scanned = 0;
  return function* scan(offset: number, last = frozen.lines.length, lastStart = last): Generator<SearchHit | undefined> {
    for (let number = offset; number <= lastStart; number += 1) {
      if (++scanned % SCAN_CHUNK_LINES === 0) yield undefined;
      const source = frozen.lines[number - 1]!;
      const projection = getProjection(number);

      let firstHit: SearchHit | undefined;
      let matches: Map<string, CellMatch> | undefined;
      for (const variant of projection.variants) {
        if (filter?.field && variant.field !== filter.field) continue;
        if (rawMode && variant.kind !== 'exact') continue;
        const { cell, field } = variant;
        const key = cell && field && cellMatchKey(cell, field);
        if (key && matches?.has(key)) continue;
        if (regex) {
          if (variant.clipped) continue;
          const match = matchRegex(regex, variant.text);
          if (!match) continue;
          if (!firstHit) {
            const start = variant.displayStart ?? variant.map?.[match.start] ?? match.start;
            const end = variant.displayEnd ?? variant.map?.[match.end] ?? match.end;
            firstHit = { number, text: source, cell, field, kind: variant.kind,
              position: codePointLength(source.slice(0, start)), length: codePointLength(source.slice(start, end)) };
          }
        } else {
          const found = findInVariant(variant, foldedPattern, foldedNoInvisible, patternHasInvisible, rawMode, transform)
            ?? (cellNewlineQuery && variant.displayStart !== undefined && variant.text.includes('\n')
              ? findInVariant(variant, cellNewlineQuery, '', false, rawMode, transform) : undefined);
          if (!found) continue;
          if (!firstHit) {
            const span = displaySpanForMatch(found.effective, source, found.foldedStart, found.foldedLength, transform);
            firstHit = { ...span, number, text: source, kind: found.kind, cell, field };
          }
        }
        if (!cell || !field || !key) break;
        matches ??= new Map();
        matches.set(key, { cell, field });
      }
      if (firstHit) {
        if (matches && matches.size > 1) firstHit.matches = [...matches.values()];
        yield firstHit;
      }
      if (multiline && projection.joinable) {
        const multi = regexLines(frozen, number, last, getProjection, regex);
        if (multi) yield multi;
      }
      if (firstHit) continue;

      if (!regex && !rawMode && !filter?.field && projection.joinable) {
        const multi = matchAcrossLines(frozen, number, last, getProjection, foldedPattern, foldedNoInvisible, patternHasInvisible, transform, symbols);
        if (multi) {
          yield multi;
        }
      }
    }
  };
}

export function searchScopeAlerts(
  frozen: FrozenReading,
  pattern: string | undefined,
  options?: { ignoreCase?: boolean; raw?: boolean },
): ResourceAlert[] {
  const extra: ResourceAlert[] = [];
  const ctx = frozen.searchContext;
  if (!isWorkbook(frozen.source.format)) return extra;
  const transform = literalTransform(options?.ignoreCase ?? true, options?.raw ?? false);
  if (ctx?.sheetVisibility && frozen.part?.visibility !== ctx.sheetVisibility) {
    extra.push({ code: 'WORKSHEET_HIDDEN_CONTENT', severity: 'info', message: 'The worksheet is hidden in the source workbook.',
      params: { visibility: ctx.sheetVisibility } });
  }
  if (!frozen.part && ctx?.unreadSheets?.length) {
    const folded = pattern && transform(pattern);
    const matched = folded && ctx.unreadSheets.find(name => {
      const key = transform(name);
      return key.includes(folded) || folded.includes(key);
    });
    if (matched) {
      extra.push({
        code: 'SEARCH_UNREAD_SHEET_MATCH',
        severity: 'info',
        message: `Unsearched sheet. Add the stage range ${JSON.stringify(sheetReference(matched))} to the query.`,
        params: { sheet: matched },
      });
    } else if (ctx.scannedSheets && ctx.totalSheets) {
      extra.push({
        code: 'SEARCH_SCANNED_SHEETS',
        severity: 'info',
        message: `Searched ${ctx.scannedSheets.length} of ${ctx.totalSheets} sheets; ${ctx.unreadSheets.length} unread/hidden sheets were not searched.`,
        params: { scanned: ctx.scannedSheets.length, total: ctx.totalSheets, unread: ctx.unreadSheets.length },
      });
    }
  }
  if (frozen.alerts.some(item => item.code === 'GRID_CELL_PREVIEWS' || item.code === 'GRID_DRAWING_PREVIEWS'
    || item.code === 'GRID_CELL_BUDGET' || item.code === 'GRID_MERGED_FOLLOWERS')) {
    extra.push({ code: 'SEARCH_WORKBOOK_PROJECTION', severity: 'info', message: 'Search covers the worksheet reading projection. Full cells, merged follower values, and drawing paragraphs are available through worksheet detail resources.' });
  }
  return extra;
}
