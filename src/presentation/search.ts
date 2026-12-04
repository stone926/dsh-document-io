import type { DocioNavigationValue } from '../read-window-types.js';
import type { FrozenReading } from '../reading-navigation.js';
import type { LineBlock } from '../grid-types.js';
import type { ResourceAlert } from '../resource-types.js';
import { isEbook, isWorkbook } from '../document-formats.js';
import { codePointLength } from './escape.js';
import { matchExcerpt } from './excerpt.js';
import {
  planNavigation, SCAN_CHUNK_LINES, type NavigationHit, type NavigationOptions, type NavigationScan,
} from './navigation.js';
import {
  displaySpanForMatch, isCjkChar, projectLineForSearch, searchKey, stripLayoutInvisible,
  utf16OffsetInSource, type LineProjection, type MappedText, type SearchMatchKind,
} from './search-projection.js';

export interface SearchOptions extends NavigationOptions {
  pattern: string;
}

const SNIPPET_CHARACTERS = 160;
const MAX_JOIN_LINES = 16;

function kindSuffix(kind: SearchMatchKind): string {
  switch (kind) {
    case 'layout-controls': return 'matched ignoring layout controls';
    case 'dehyphenated': return 'matched dehyphenated';
    case 'ruby-base': return 'matched via ruby base';
    case 'ruby-reading': return 'matched via ruby reading';
    case 'cell-newline': return 'matched across cell newline';
    default: return '';
  }
}

function formatHitText(base: string, endLine: number | undefined, startLine: number, kind: SearchMatchKind): string {
  const parts: string[] = [];
  if (endLine !== undefined && endLine > startLine) {
    parts.push(`lines ${startLine}-${endLine}`);
  }
  const note = kindSuffix(kind);
  if (note) parts.push(note);
  return parts.length ? `${base} (${parts.join('; ')})` : base;
}

function buildHit(
  number: number,
  displayText: string,
  position: number,
  length: number,
  endLine: number | undefined,
  kind: SearchMatchKind,
): NavigationHit {
  const render = (characters: number, includeMeta: boolean) => {
    const excerpt = matchExcerpt(displayText, position, length, characters);
    return includeMeta ? formatHitText(excerpt, endLine, number, kind) : excerpt;
  };
  return {
    number,
    text: render(SNIPPET_CHARACTERS, true),
    shorter: fits => {
      for (const includeMeta of [true, false]) {
        for (let characters = SNIPPET_CHARACTERS >> 1; characters >= 1; characters >>= 1) {
          const candidate = render(characters, includeMeta);
          if (fits(candidate)) {
            return candidate;
          }
        }
      }
      return undefined;
    },
  };
}

function findInVariant(
  variant: MappedText,
  foldedPattern: string,
  foldedNoInvisible: string,
  patternHasInvisible: boolean,
): { foldedStart: number; foldedLength: number; kind: SearchMatchKind; effective: MappedText } | undefined {
  const exactFolded = searchKey(variant.text);
  const direct = exactFolded.indexOf(foldedPattern);
  if (direct >= 0) {
    return { foldedStart: direct, foldedLength: foldedPattern.length, kind: variant.kind, effective: variant };
  }
  if (!patternHasInvisible && foldedNoInvisible) {
    const stripped = stripLayoutInvisible(variant.text);
    if (stripped.map) {
      const normalizedFolded = searchKey(stripped.text);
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

function canJoinNext(
  frozen: FrozenReading,
  lineA: number,
  lineB: number,
  projA: SearchLine,
  projB: SearchLine,
): boolean {
  if (!projA.joinable || !projB.joinable) return false;
  if (frozen.headingStarts.has(lineB)) return false;
  if (!sameUnit(frozen, lineA, lineB)) return false;
  const nextRaw = frozen.lines[lineB - 1] ?? '';
  if (/^\s*#{1,6}\s/u.test(nextRaw)) return false;
  const a = projA.block, b = projB.block;
  if (a || b) return a === b && !a?.mapping?.startsWith('source-table-');
  return !isEbook(frozen.source.format) || nextRaw.startsWith('[continued] ');
}

function joinPair(left: string, right: string, dropTrailingHyphen: boolean): { separator: string; leftTrimmed: string; rightTrimmed: string } {
  let leftTrimmed = left.trimEnd();
  if (dropTrailingHyphen && leftTrimmed.length > 0) {
    leftTrimmed = leftTrimmed.slice(0, -1);
  }
  const rightTrimmed = right.trimStart();
  if (!leftTrimmed || !rightTrimmed) {
    return { separator: '', leftTrimmed, rightTrimmed };
  }
  if (dropTrailingHyphen) {
    return { separator: '', leftTrimmed, rightTrimmed };
  }
  const last = /.$/su.exec(leftTrimmed)![0];
  const first = /^./su.exec(rightTrimmed)![0];
  return { separator: isCjkChar(last) && isCjkChar(first) ? '' : ' ', leftTrimmed, rightTrimmed };
}

function matchAcrossLines(
  frozen: FrozenReading,
  startNumber: number,
  getProjection: (lineNumber: number) => SearchLine,
  foldedPattern: string,
  foldedNoInvisible: string,
  patternHasInvisible: boolean,
): NavigationHit | undefined {
  const first = getProjection(startNumber);
  if (!first.joinable || !first.joinText) return undefined;

  let joined = first.joinText;
  const lineRanges: { line: number; start: number; end: number; trim: number; dehyphenated?: boolean }[] = [
    { line: startNumber, start: 0, end: joined.length, trim: 0 },
  ];
  let currentProj = first;
  let lastLine = startNumber;
  let extraChars = 0;

  while (lastLine < frozen.lines.length && lineRanges.length < MAX_JOIN_LINES) {
    const nextLine = lastLine + 1;
    const nextProj = getProjection(nextLine);
    if (!canJoinNext(frozen, lastLine, nextLine, currentProj, nextProj) || !nextProj.joinText) {
      break;
    }
    const dropHyphen = Boolean(currentProj.endsWithSoftHyphen);
    const { separator, leftTrimmed, rightTrimmed } = joinPair(joined, nextProj.joinText, dropHyphen);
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
    if (extraChars >= foldedPattern.length + 16) break;
  }

  if (lineRanges.length < 2) return undefined;

  const firstEnd = lineRanges[0]!.end;
  const firstFoldedEnd = searchKey(joined.slice(0, firstEnd)).length;

  const tryMatch = (candidateText: string, pat: string, map?: readonly number[]) => {
    const folded = searchKey(candidateText);
    const limit = Math.min(folded.length, map ? searchKey(stripLayoutInvisible(joined.slice(0, firstEnd)).text).length : firstFoldedEnd);
    let searchFrom = 0;
    while (searchFrom < limit) {
      const idx = folded.indexOf(pat, searchFrom);
      if (idx < 0 || idx >= limit) return undefined;
      const rawStart = utf16OffsetInSource(candidateText, idx);
      const rawEnd = Math.max(rawStart + 1, utf16OffsetInSource(candidateText, idx + pat.length));
      const start = map?.[rawStart] ?? rawStart;
      const end = map?.[rawEnd] ?? rawEnd;
      if (start < firstEnd && end > lineRanges[1]!.start) return { start, end, ignoredControls: Boolean(map) };
      searchFrom = idx + 1;
    }
    return undefined;
  };

  let hit = tryMatch(joined, foldedPattern);
  if (!hit && !patternHasInvisible && foldedNoInvisible) {
    const stripped = stripLayoutInvisible(joined);
    if (stripped.map) hit = tryMatch(stripped.text, foldedNoInvisible, stripped.map);
  }
  if (!hit) return undefined;

  const matchedLines = lineRanges.filter(range => range.start < hit.end);
  const last = matchedLines.at(-1)!;
  let display = '';
  let displayEnd = 0;
  for (const range of matchedLines) {
    const original = frozen.lines[range.line - 1]!;
    const prefix = range.line > startNumber ? /^\[continued\] /u.exec(original)?.[0].length ?? 0 : 0;
    if (display) display += ' ';
    if (range === last) {
      const localEnd = hit.end - range.start + range.trim;
      const offset = getProjection(range.line).joinMap?.[localEnd] ?? localEnd;
      displayEnd = display.length + Math.max(0, offset - prefix);
    }
    display += original.slice(prefix).trimEnd();
  }
  const displayStart = first.joinMap?.[hit.start] ?? hit.start;
  const kind: SearchMatchKind = matchedLines.slice(0, -1).some(range => range.dehyphenated) ? 'dehyphenated'
    : hit.ignoredControls ? 'layout-controls'
    : matchedLines.some(range => getProjection(range.line).joinKind === 'ruby-base') ? 'ruby-base' : 'exact';
  return buildHit(startNumber, display, codePointLength(display.slice(0, displayStart)),
    Math.max(1, codePointLength(display.slice(displayStart, displayEnd))), last.line, kind);
}

function* searchLines(frozen: FrozenReading, pattern: string, offset: number): NavigationScan {
  const foldedPattern = searchKey(pattern);
  const strippedPattern = stripLayoutInvisible(pattern);
  const patternHasInvisible = Boolean(strippedPattern.map);
  const foldedNoInvisible = patternHasInvisible ? '' : searchKey(strippedPattern.text);
  const cellNewlineQuery = isWorkbook(frozen.source.format) && pattern.includes('\\n')
    ? searchKey(pattern.replaceAll('\\n', '\n')) : undefined;
  const blockAt = scanBlocks(frozen.searchContext?.blocks ?? []);
  const cache = new Map<number, SearchLine>();

  const getProjection = (lineNumber: number): SearchLine => {
    const cached = cache.get(lineNumber);
    if (cached) return cached;
    const raw = frozen.lines[lineNumber - 1] ?? '';
    const block = blockAt(lineNumber);
    const lines = block?.generated ? { variants: [], joinable: false } : projectLineForSearch(
      raw,
      frozen.source.format,
      frozen.searchContext?.rubyLines?.[lineNumber],
      frozen.searchContext?.softHyphens?.[lineNumber],
    );
    const projected = { ...lines, block };
    cache.set(lineNumber, projected);
    if (cache.size > MAX_JOIN_LINES * 4) {
      const oldest = cache.keys().next().value;
      if (oldest !== undefined) cache.delete(oldest);
    }
    return projected;
  };

  for (let number = offset; number <= frozen.lines.length; number += 1) {
    if (number > offset && (number - offset) % SCAN_CHUNK_LINES === 0) yield undefined;
    const source = frozen.lines[number - 1]!;
    const projection = getProjection(number);

    let matched = false;
    for (const variant of projection.variants) {
      const found = findInVariant(variant, foldedPattern, foldedNoInvisible, patternHasInvisible)
        ?? (cellNewlineQuery && variant.displayStart !== undefined && variant.text.includes('\n')
          ? findInVariant(variant, cellNewlineQuery, '', false) : undefined);
      if (found) {
        const span = displaySpanForMatch(found.effective, source, found.foldedStart, found.foldedLength);
        yield buildHit(number, source, span.position, span.length, undefined, found.kind);
        matched = true;
        break;
      }
    }
    if (matched) continue;

    if (projection.joinable) {
      const multi = matchAcrossLines(frozen, number, getProjection, foldedPattern, foldedNoInvisible, patternHasInvisible);
      if (multi) {
        yield multi;
      }
    }
  }
}

function searchScopeAlerts(frozen: FrozenReading, pattern: string): ResourceAlert[] {
  const extra: ResourceAlert[] = [];
  const ctx = frozen.searchContext;
  if (!isWorkbook(frozen.source.format)) return extra;
  if (ctx?.unreadSheets?.length) {
    const folded = searchKey(pattern);
    const matched = ctx.unreadSheets.find(name => {
      const key = searchKey(name);
      return key.includes(folded) || folded.includes(key);
    });
    if (matched) {
      extra.push({
        code: 'SEARCH_UNREAD_SHEET_MATCH',
        severity: 'info',
        message: `Sheet "${matched}" is not in this reading; pass sheet="${matched}" to read it.`,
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

export function planSearch(frozen: FrozenReading, options: SearchOptions): Promise<DocioNavigationValue> {
  const { pattern, offset } = options;
  const scopeAlerts = searchScopeAlerts(frozen, pattern);
  const augmented = scopeAlerts.length ? { ...frozen, alerts: [...frozen.alerts, ...scopeAlerts] } : frozen;
  return planNavigation(augmented, {
    kind: 'docio-search',
    pattern,
    hits: searchLines(frozen, pattern, offset),
  }, options);
}
