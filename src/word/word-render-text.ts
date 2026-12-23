import { colorLabel } from '../inline-markup.js';
import { formulaPieces } from '../office/formula-wrapping.js';
import { wordEvidencePath } from '../word/word-routes.js';
import displayWidth from 'string-width';
import { DocumentError } from '../errors.js';
import { quoteCell, tableCellRecord, type AtomicTextRange } from '../cell-records.js';
import { narrowCell, pipeReadingCell, renderTableRecords, tableVisibleText, type TableRecordCell } from '../table-records.js';
import type { Rectangle } from '../grid-types.js';
import { tableVisualWarnings, TABLE_MARKDOWN_CONTRACT, TABLE_GRID_CONTRACT } from '../table-semantics.js';
import { wordCellShadeRanges } from './word-cell-shading.js';
import {
  alert, escapeWordText, fail, integer, marker, newFlow, ref, RESERVED_START, resolveLink,
  resolveSegmentText, resourceLinkUris, resourceMarkerNote, segmentation,
  type Context, type Flow, type Segment, type UriResolver, type WordProjectedBlock,
  type WordProjectedDocument, type WordProjectedTable,
} from './word-projection-core.js';
import { escapeWordSourceSegments, projectWordTable } from './word-projection-model.js';
import { paintsWordWhitespace, scriptSegments, uniformTextColor, withoutColor, wordClosing } from './word-inline-styles.js';
import { wordTableContinuation } from './word-table-continuation.js';
import type { WordObject } from './word-types.js';

function appendLine(flow: Flow, text: string, ctx: Context) {
  if (!flow.mapOnly) {
    flow.bytes += Buffer.byteLength(text) + 1;
    if (flow.lineCount >= ctx.maxLines || flow.bytes > ctx.maxBytes) fail('Word reading exceeds its byte or line budget.', true);
    flow.lines.push(text);
  }
  flow.lineCount++;
}

function atomicSegments(parts: readonly Segment[], ctx: Context, uri?: UriResolver): AtomicTextRange[] {
  const atomic: AtomicTextRange[] = [];
  let start = 0;
  for (const part of parts) {
    const text = resolveSegmentText(part, ctx, uri);
    const end = start + text.length;
    if (part.resourceLink && end > start) atomic.push({ start, end });
    start = end;
  }
  return atomic;
}

function addWordTableCharacterSpans(
  parts: readonly Segment[],
  flow: Flow,
  ctx: Context,
  firstLine: number,
  firstChar: number,
  format: (part: Segment) => string,
) {
  let line = firstLine, offset = firstChar;
  for (const part of parts) {
    for (const [index, group] of format(part).split('\n').entries()) {
      if (index) { line++; offset = 0; }
      const length = Array.from(group).length;
      if (!length) continue;
      for (const id of new Set(part.ids)) {
        const source = ctx.objects.get(id)!;
        flow.spans.push({
          sourceId: id, route: source.route, locator: source.locator, startLine: line, endLine: line,
          startChar: offset, endChar: offset + length, precision: 'unicode-scalar',
          ...(part.generated ? { generated: true } : {}),
        });
      }
      offset += length;
    }
  }
}

function tableLinks(flow: Flow, first: number, lines: string[], parts: Segment[], ctx: Context, uri?: UriResolver) {
  if (!flow.referenceLines) return;
  let at = 0;
  for (const part of parts) {
    if (!part.resourceLink) continue;
    const value = resolveSegmentText(part, ctx, uri);
    if (!value) continue;
    while (at < lines.length && !lines[at]!.includes(value)) at++;
    const number = first + (at < lines.length ? at : 0);
    const references = flow.referenceLines.get(number) ?? [];
    references.push(...resourceLinkUris(part.resourceLink, uri));
    flow.referenceLines.set(number, references);
  }
}

function emitRecordTable(table: WordProjectedTable, ctx: Context, flow: Flow, uri?: UriResolver) {
  const { object, cells } = table;
  if (!cells.length || table.unsupportedChild) return false;
  type SourceCell = TableRecordCell & { object: WordObject; area: Rectangle; parts: Segment[] };
  const anchors = new Map<string, SourceCell>();
  const continuations: SourceCell[] = [];
  const merges: Rectangle[] = [];
  const color = !ctx.portable && uniformTextColor(cells.map(cell => cell.parts));
  let anchorsWithLines = 0;
  if (!ctx.portable) for (const cell of cells) {
    if (cell.parts.some(part => part.text.includes('─'))) { anchorsWithLines = 0; break; }
    if (cell.parts.some(part => part.shapeCaption === 'horizontal line')) anchorsWithLines++;
  }
  const useLineKey = anchorsWithLines >= 3;
  let rows = 0, columns = 0;
  for (const cell of cells) {
    const { row, col, rowSpan, colSpan } = cell;
    if (![row, col, rowSpan, colSpan].every(integer) || col + colSpan - 1 > 256) return false;
    if (cell.hasNestedTable) return false;
    const parts = color ? cell.parts.filter(withoutColor) : cell.parts.slice();
    if (useLineKey) for (const [i, part] of parts.entries()) {
      if (part.shapeCaption === 'horizontal line') parts[i] = { ...part, text: '─' };
    }
    const text = parts.map(part => resolveSegmentText(part, ctx, uri)).join('');
    const area = { firstRow: row, lastRow: row + rowSpan - 1, firstCol: col, lastCol: col + colSpan - 1 };
    const source: SourceCell = {
      row, col, text, object: cell.object, area, parts,
      pipeText: parts.map(part => pipeReadingCell(resolveSegmentText(part, ctx, uri), !!(part.math || part.scriptGroup || part.decorationTag))).join(''),
    };
    if (cell.continuation) {
      continuations.push(source);
      continue;
    }
    const key = `${row}:${col}`;
    if (anchors.has(key)) return false;
    anchors.set(key, source);
    if (rowSpan > 1 || colSpan > 1) merges.push(area);
    rows = Math.max(rows, area.lastRow);
    columns = Math.max(columns, area.lastCol);
  }
  for (const continuation of continuations) {
    const { row, col } = continuation;
    const anchor = [...anchors.values()].find(({ area }) =>
      area.firstRow < row && area.lastRow >= row && area.firstCol <= col && area.lastCol >= col);
    if (!anchor) return false;
    if (continuation.text.trim()) {
      if (anchor.text) anchor.parts.push({ text: '\n', ids: [] });
      anchor.text += (anchor.text ? '\n' : '') + continuation.text;
    }
    for (const part of continuation.parts) anchor.parts.push(part);
  }
  if (!rows || !columns || rows * columns > (ctx.options.grid?.maxRangeCells ?? 2_000_000)) return false;
  for (const source of anchors.values()) source.atomic = atomicSegments(source.parts, ctx, uri);
  const cellPath = (row: number, col: number) => {
    const source = anchors.get(`${row}:${col}`);
    return source ? wordEvidencePath(source.object.route) : wordEvidencePath(object.route);
  };
  let rendered;
  try {
    const width = ctx.options.maxTableRowBytes === Number.MAX_SAFE_INTEGER ? Number.MAX_SAFE_INTEGER : ctx.width;
    rendered = renderTableRecords({
      rows, columns, cells: anchors, merges, forceRecords: false,
      maxLineChars: width, maxCellCharacters: ctx.options.grid?.maxCellCharacters ?? 1024,
      maxViewBytes: ctx.maxBytes, maxMergeChecks: ctx.options.grid?.maxMergeChecks ?? 2_000_000, cellPath,
    });
  } catch (error) {
    if (error instanceof DocumentError && error.code === 'DOCUMENT_WORKER_PROTOCOL') return false;
    throw error;
  }
  const startLine = flow.lineCount + 1;
  const tableMarker = '[' + [`table ${rows}x${columns}`, color && colorLabel(color, true), useLineKey && '─ line anchor']
    .filter(Boolean).join(' · ') + ']';
  appendLine(flow, tableMarker, ctx);
  flow.generated.push({ startLine, endLine: startLine, reason: 'table dimensions' });
  let previousTextRow = 0, wrappedThrough = 0;
  for (const { line, row, cellEnd, columns: sourceColumns } of rendered.attribution) {
    const text = rendered.lines[line - 1]!;
    appendLine(flow, text, ctx);
    // A long cell owns one interval. Do not multiply its run and
    // provenance lists by the number of physical continuations.
    if (line <= wrappedThrough) continue;
    if (cellEnd) wrappedThrough = cellEnd;
    const number = flow.lineCount;
    for (const col of sourceColumns) {
      const source = anchors.get(`${row}:${col}`);
      if (!source) continue;
      const ids = new Set([source.object.sourceId]);
      for (const part of source.parts) for (const id of part.ids) ids.add(id);
      const path = cellPath(row, col);
      if (text.includes(` chars ${path}]`)) {
        const cellUri = uri ? uri(path) : ref(ctx, path, 'Full rich cell', 'cell');
        if (flow.referenceLines) {
          const references = flow.referenceLines.get(number) ?? [];
          references.push(cellUri);
          flow.referenceLines.set(number, references);
        }
        alert(ctx, 'WORD_CELL_PREVIEW', `${source.object.route}: cell is a bounded preview; full rich cell is available.`,
          'warning', { sourceIds: [source.object.sourceId] });
      } else if (!cellEnd && rendered.format === 'text' && previousTextRow !== row) {
        addWordTableCharacterSpans(source.parts, flow, ctx, number, 0, part => tableVisibleText(resolveSegmentText(part, ctx, uri)));
        previousTextRow = row;
      } else if (rendered.format === 'pipe') {
        let columnStart = 2;
        for (let column = 1; column < col; column++) {
          columnStart += Array.from(anchors.get(`${row}:${column}`)?.pipeText ?? '').length + 3;
        }
        addWordTableCharacterSpans(source.parts, flow, ctx, number, columnStart,
          part => pipeReadingCell(resolveSegmentText(part, ctx, uri), !!(part.math || part.scriptGroup || part.decorationTag)));
      }
      if (cellEnd) tableLinks(flow, number, rendered.lines.slice(line - 1, cellEnd), source.parts, ctx, uri);
      else if (flow.referenceLines) for (const part of source.parts) {
        if (!part.resourceLink) continue;
        const resolved = resolveSegmentText(part, ctx, uri);
        if (!resolved || !text.includes(quoteCell(resolved).slice(1, -1))) continue;
        const references = flow.referenceLines.get(number) ?? [];
        references.push(...resourceLinkUris(part.resourceLink, uri));
        flow.referenceLines.set(number, references);
      }
      for (const id of ids) {
        const owner = ctx.objects.get(id)!;
        flow.spans.push({
          sourceId: id, route: owner.route, locator: owner.locator,
          startLine: number, endLine: cellEnd ? startLine + cellEnd : number, precision: 'block',
        });
      }
    }
  }
  flow.spans.push({
    sourceId: object.sourceId, route: object.route, locator: object.locator,
    startLine, endLine: flow.lineCount, precision: 'block',
  });
  flow.generated.push({
    startLine, endLine: flow.lineCount,
    reason: rendered.format === 'pipe'
      ? 'pipe delimiters; first source row is display header; semantic header role unverified'
      : 'table records retain source cell coordinates',
  });
  if (!flow.mapOnly) {
    flow.blocks.push({
      blockId: object.sourceId, startLine, endLine: flow.lineCount, label: object.route,
      mapping: `source-table-${rendered.format === 'pipe' ? 'markdown' : rendered.format}`,
      locations: [{ table: object.route, coordinateSpace: 'word-source-grid' }],
    });
    const rowLines = new Map<number, { startLine: number; endLine: number }>();
    for (const { row, line } of rendered.attribution) {
      if (!row) continue;
      const number = startLine + line;
      const span = rowLines.get(row);
      if (span) span.endLine = number;
      else rowLines.set(row, { startLine: number, endLine: number });
    }
    const tableRows: import('../grid-types.js').WorksheetRowRun[] = [];
    for (const [row, span] of rowLines) {
      const linesPerRow = span.endLine - span.startLine + 1;
      const prior = tableRows.at(-1);
      if (prior && prior.linesPerRow === linesPerRow && prior.firstRow + prior.rowCount === row
        && prior.startLine + prior.rowCount * linesPerRow === span.startLine) prior.rowCount++;
      else tableRows.push({ startLine: span.startLine, firstRow: row, rowCount: 1, linesPerRow });
    }
    if (tableRows.length) (flow.tableRows ??= []).push(...tableRows);
    if (rendered.format !== 'text' || rendered.attribution.some(line => line.cellEnd)) {
      const context = wordTableContinuation(object, anchors, rows, rendered.format === 'pipe' ? 'pipe' : 'records', rendered.attribution, startLine, flow.lineCount);
      if (context) flow.tableContexts.push(context);
    }
  }
  ctx.tableContracts.set(object.sourceId, rendered.format === 'pipe' ? TABLE_MARKDOWN_CONTRACT
    : rendered.format === 'records' ? TABLE_GRID_CONTRACT : { format: 'text', sourceHeader: false });
  return true;
}

export function renderWordTableFlow(table: WordProjectedTable, ctx: Context, flow: Flow, uri?: UriResolver) {
  const { object, cells, evidence } = table;
  const shading = wordCellShadeRanges(cells, 16);
  for (const { firstRow, lastRow, firstCol, lastCol, color } of shading.ranges) {
    const first = `r${firstRow}c${firstCol}`, last = `r${lastRow}c${lastCol}`;
    const range = first === last ? first : `${first}:${last}`;
    appendSegments(flow, [{ text: `[cell background ${color}: ${range}]`, ids: [object.sourceId], generated: true }], ctx, uri);
  }
  if (shading.truncated) {
    const route = wordEvidencePath(object.route);
    const address = uri ? uri(route) : ref(ctx, route, 'Full cell backgrounds', 'data');
    appendSegments(flow, [{ text: `[more cell backgrounds: ${ctx.portable ? address : route}]`, ids: [object.sourceId],
      generated: true, evidenceUris: [address], evidenceRoutes: [route] }], ctx, uri);
  }
  const startLine = flow.lineCount + 1;
  for (const warning of tableVisualWarnings(evidence)) {
    const imageCells = evidence.imageCells?.length;
    alert(ctx, warning.split(':')[0]!, `${object.route}: ${warning}`, 'warning', { sourceIds: [object.sourceId], ...(imageCells ? { count: imageCells } : {}) });
  }
  if (evidence.visualOnly) {
    appendSegments(flow, [{ text: `[Table ${object.route.split('/').at(-1)}; visual-only; ${evidence.imageCells?.length ?? 0} image cells]`, ids: [object.sourceId], generated: true }], ctx, uri);
  }
  if (emitRecordTable(table, ctx, flow, uri)) return;
  ctx.tableContracts.set(object.sourceId, { format: 'source-cell-records', syntheticHeader: false, sourceHeader: false, coordinates: 'table-local-record-labels', latexEscaping: 'literal' });
  appendSegments(flow, [{
    text: `[Table: ${object.route}; source rows; cells retain source coordinates]`,
    ids: [object.sourceId], generated: true,
  }], ctx, uri);
  let previousRow: unknown;
  let openRow: { row: number; startLine: number } | undefined;
  const rowRuns: import('../grid-types.js').WorksheetRowRun[] = [];
  const flushRow = () => {
    if (!openRow) return;
    const endLine = flow.lineCount;
    if (endLine >= openRow.startLine) {
      rowRuns.push({ startLine: openRow.startLine, firstRow: openRow.row, rowCount: 1, linesPerRow: endLine - openRow.startLine + 1 });
    }
    openRow = undefined;
  };
  for (const entry of table.entries) {
    if (entry.kind === 'unsupported') {
      appendSegments(flow, entry.warning, ctx, uri);
      renderWordBlocksToFlow(entry.blocks, ctx, flow, uri);
      continue;
    }
    const projected = entry.cell;
    const child = projected.object;
    const validPos = [projected.row, projected.col, projected.rowSpan, projected.colSpan].every(integer);
    if (!validPos) {
      appendSegments(flow, marker(child, ctx, 'cell coordinates unavailable; source content follows'), ctx, uri);
      appendSegments(flow, projected.parts, ctx, uri);
      continue;
    }
    if (projected.row !== previousRow) {
      flushRow();
      const markerLine = flow.lineCount + 1;
      appendSegments(flow, [{ text: `[Row ${projected.row}]`, ids: [object.sourceId], generated: true }], ctx, uri);
      previousRow = projected.row;
      openRow = { row: projected.row, startLine: markerLine };
    }
    const parts = projected.parts;
    const anchor = projected.continuation ? cells.find(candidate =>
      !candidate.continuation
      && [candidate.row, candidate.col, candidate.rowSpan, candidate.colSpan].every(integer)
      && candidate.row < projected.row && candidate.row + candidate.rowSpan > projected.row
      && candidate.col <= projected.col && candidate.col + candidate.colSpan > projected.col) : undefined;
    const range = `r${projected.row}c${projected.col}` + (projected.rowSpan > 1 || projected.colSpan > 1
      ? `:r${projected.row + projected.rowSpan - 1}c${projected.col + projected.colSpan - 1}` : '');
    const cellStart = flow.lineCount + 1;
    if (projected.continuation) {
      const source = anchor ? `; merged from r${anchor.row}c${anchor.col}` : '; anchor unresolved';
      appendSegments(flow, [{ text: `[merge continuation ${range}${source}]`, ids: [child.sourceId], generated: true }], ctx, uri);
    }
    let pending: Segment[] = [];
    const path = wordEvidencePath(child.route);
    const flush = () => {
      const raw = pending.map(part => resolveSegmentText(part, ctx, uri)).join('');
      const width = ctx.options.maxTableRowBytes === Number.MAX_SAFE_INTEGER ? Number.MAX_SAFE_INTEGER : ctx.width;
      const nominal = Math.min(ctx.options.grid?.maxCellCharacters ?? 1024, width);
      const wrapped = narrowCell(range, raw, width, nominal, path);
      if (wrapped) {
        const first = flow.lineCount + 1;
        for (const line of wrapped) appendLine(flow, line, ctx);
        tableLinks(flow, first, wrapped, pending, ctx, uri);
        pending = [];
        return;
      }
      const limit = Math.min(width, Math.max(nominal, range.length + path.length + 24));
      const token = tableCellRecord(range, raw, limit, path, atomicSegments(pending, ctx, uri));
      appendLine(flow, token.text, ctx);
      const addresses: string[] = [];
      if (token.cut) {
        addresses.push(uri ? uri(path) : ref(ctx, path, 'Full rich cell', 'cell'));
        alert(ctx, 'WORD_CELL_PREVIEW', `${child.route}: cell is a bounded preview; full rich cell is available.`,
          'warning', { sourceIds: [child.sourceId] });
      }
      for (const part of pending) {
        const resolvedText = resolveSegmentText(part, ctx, uri);
        if (part.resourceLink && token.text.includes(quoteCell(resolvedText).slice(1, -1))) {
          addresses.push(...resourceLinkUris(part.resourceLink, uri));
        }
      }
      if (addresses.length && flow.referenceLines) flow.referenceLines.set(flow.lineCount, addresses);
      pending = [];
    };
    for (const part of parts) {
      if (!part.tableBlock) {
        pending.push(part);
        continue;
      }
      if (pending.length || flow.lineCount < cellStart) flush();
      appendSegments(flow, [part], ctx, uri);
    }
    if (pending.length || flow.lineCount < cellStart) flush();
    for (const sourceId of new Set([child.sourceId, ...parts.flatMap(part => part.ids)])) {
      const source = ctx.objects.get(sourceId)!;
      flow.spans.push({ sourceId, route: source.route, locator: source.locator, startLine: cellStart, endLine: flow.lineCount, precision: 'block' });
    }
  }
  flushRow();
  flow.spans.push({ sourceId: object.sourceId, route: object.route, locator: object.locator, startLine, endLine: flow.lineCount, precision: 'block' });
  flow.generated.push({ startLine, endLine: flow.lineCount, reason: 'table source row and cell coordinates; source spans retain inline and block precision' });
  if (!flow.mapOnly) {
    if (rowRuns.length) (flow.tableRows ??= []).push(...rowRuns);
    flow.blocks.push({ blockId: object.sourceId, startLine, endLine: flow.lineCount, label: object.route, mapping: 'source-table-row-records', locations: [{ table: object.route, coordinateSpace: 'word-source-grid' }] });
  }
}

const words = new Intl.Segmenter('zh', { granularity: 'word' });
const opening = /[（【《〈「『“‘(\[]$/u;

function* proseTokens(text: string, canWrap: boolean) {
  let pending = '';
  for (const token of text.split(/(\n|[^\S\n]+|docio:\/\/[^\s]+|\\[<\[]|[\p{L}\p{N}_./:+%=-]+)/u)) {
    if (!token) continue;
    if (!canWrap) { yield token; continue; }
    if (pending && (token === '\n' || !opening.test(pending) && !wordClosing.test(token))) {
      yield pending;
      pending = '';
    }
    if (token === '\n') yield token;
    else if (token.length > 4 && /\p{Script=Han}/u.test(token) && !token.includes('://')) {
      let first = true;
      for (const word of words.segment(token)) {
        if (!first) { yield pending; pending = ''; }
        pending += word.segment;
        first = false;
      }
    } else pending += token;
  }
  if (pending) yield pending;
}

function* wordTokens(text: string, math: boolean, width: number, remaining: number) {
  const parts = math ? formulaPieces(text, width) : [{ text, math: false }];
  const canWrap = text.length * 2 > remaining;
  for (const piece of parts) {
    if (piece.math) yield piece.text;
    else yield* proseTokens(piece.text, canWrap);
  }
}

function appendSegments(flow: Flow, input: Segment[], ctx: Context, uri?: UriResolver) {
  if (!input.length) return;
  const parts = ctx.portable ? scriptSegments(input) : scriptSegments(escapeWordSourceSegments(input), ctx.width);
  const color = !ctx.portable && uniformTextColor([parts]);
  const prefix = color ? '[' + colorLabel(color) + '] ' : '';
  let line = '', width = 0, scalar = 0;
  let marked = false;
  let inlineMarker: Segment['inlineMarker'];
  let blankDecorationDepth = 0, decoratedBlank = false;
  const pending: { ids: string[]; start: number; end: number; generated?: boolean }[] = [];
  const flush = () => {
    if (decoratedBlank || /\S|\u3000/u.test(line)) {
      const number = flow.lineCount + 1;
      const first = pending.find(piece => piece.end > line.length - line.trimStart().length);
      const escaped = first && !first.generated && RESERVED_START.test(line) ? 1 : 0;
      appendLine(flow, escaped ? `\\${line}` : line, ctx);
      if (escaped) flow.generated.push({ startLine: number, endLine: number, reason: 'reserved marker escape' });
      for (const piece of pending) {
        for (const id of new Set(piece.ids)) {
          const object = ctx.objects.get(id)!;
          flow.spans.push({
            sourceId: id, route: object.route, locator: object.locator, startLine: number,
            endLine: number, startChar: piece.start + escaped, endChar: piece.end + escaped,
            precision: 'unicode-scalar', ...(piece.generated ? { generated: true } : {}),
          });
        }
        if (piece.generated) {
          flow.generated.push({ startLine: number, endLine: number, reason: 'object marker or structural annotation' });
        }
      }
    }
    line = ''; width = 0; scalar = 0; pending.length = 0; decoratedBlank = false; marked = false;
  };
  for (const segment of parts) {
    if (color && !withoutColor(segment)) continue;
    if (segment.tableBlock) {
      if (line || pending.length) flush();
      const startLine = flow.lineCount + 1;
      const nestedTable = segment.tableBlock.table ?? projectWordTable(ctx.objects.get(segment.tableBlock.sourceId)!, ctx, new Set(segment.tableBlock.ancestors));
      renderWordTableFlow(nestedTable, ctx, flow, uri);
      if (flow.lineCount >= startLine) for (const id of new Set(segment.ids)) {
        const source = ctx.objects.get(id)!;
        flow.spans.push({ sourceId: id, route: source.route, locator: source.locator, startLine, endLine: flow.lineCount, precision: 'block' });
      }
      continue;
    }
    if (segment.inlineMarker && segment.inlineMarker !== inlineMarker && line
      && (width + displayWidth(segment.inlineMarker.text) > ctx.width
        || line.length + segment.inlineMarker.text.length > ctx.width)) flush();
    inlineMarker = segment.inlineMarker;
    const segmentText = resolveSegmentText(segment, ctx, uri);
    const tokens = segment.generated || inlineMarker ? segmentText.split(/(\n)/).filter(Boolean)
      : wordTokens(segmentText, !!segment.math, ctx.width, ctx.width - width - (marked ? 0 : prefix.length));
    for (const token of tokens) {
      if (token === '\n') { flush(); continue; }
      const reserve = marked || segment.structural ? 0 : prefix.length;
      if (!inlineMarker && line && (width + reserve + displayWidth(token) > ctx.width || line.length + reserve + token.length > ctx.width)) {
        flush();
      }
      if (flow.referenceLines) {
        const evidenceUris = segment.evidenceRoutes && uri
          ? segment.evidenceRoutes.map(route => uri(route)) : segment.evidenceUris;
        const uris = segment.resourceLink ? resourceLinkUris(segment.resourceLink, uri)
          : evidenceUris?.filter(item => token.includes(escapeWordText(item)));
        if (uris?.length) {
          const number = flow.lineCount + 1;
          const recorded = flow.referenceLines.get(number);
          if (recorded) recorded.push(...uris);
          else flow.referenceLines.set(number, uris);
        }
      }
      const atomic = inlineMarker || segment.generated || /^docio:\/\//.test(token)
        || token.length <= Math.max(ctx.width, 2000);
      for (const grapheme of atomic ? [token] : [...segmentation.segment(token)].map(item => item.segment)) {
        if (grapheme === '\n') { flush(); continue; }
        const size = displayWidth(grapheme);
        if (!atomic && (size > ctx.width || grapheme.length > ctx.width)) fail('A Word grapheme exceeds the line width or UTF-16 budget.', true);
        if (!atomic && (width + size > ctx.width || line.length + grapheme.length > ctx.width)) flush();
        if (prefix && !marked && !segment.structural && /\S/u.test(grapheme)) {
          pending.push({ ids: segment.ids, start: scalar, end: scalar + prefix.length, generated: true });
          line += prefix;
          width += prefix.length;
          scalar += prefix.length;
          marked = true;
        }
        const start = scalar;
        line += grapheme; width += size; scalar += Array.from(grapheme).length;
        if (blankDecorationDepth > 0 && !segment.generated && !/\S/u.test(grapheme)) decoratedBlank = true;
        const previous = pending.at(-1);
        if (previous && previous.generated === segment.generated && previous.end === start && previous.ids.join('\0') === segment.ids.join('\0')) previous.end = scalar;
        else pending.push({ ids: segment.ids, start, end: scalar, generated: segment.generated });
      }
    }
    if (segment.decorationTag && paintsWordWhitespace(segment.decorationTag)) blankDecorationDepth += segment.decorationTag.closing ? -1 : 1;
  }
  if (line || pending.length || !input.some(segment => segment.tableBlock)) flush();
}

function headingText(parts: readonly Segment[]) {
  const text: string[] = [];
  const objects = new Set<string>();
  for (const part of parts) {
    if (part.resourceLink || part.inlineMarker || part.tableBlock || part.diagram) {
      const id = part.ids.at(-1);
      if (id) objects.add(id);
    } else if (!part.decorationTag && (!part.generated || part.structural || part.math)) text.push(part.text);
  }
  const title = text.join('').replace(/\s+/gu, ' ').trim();
  if (!objects.size || !title.replace(/^#+\s*/u, '')) return;
  return title + ' [' + objects.size + (objects.size === 1 ? ' object]' : ' objects]');
}

export function renderWordBlocksToFlow(blocks: readonly WordProjectedBlock[], ctx: Context, flow: Flow, uri?: UriResolver) {
  for (const block of blocks) {
    if (block.kind === 'table') {
      renderWordTableFlow(block.table, ctx, flow, uri);
      continue;
    }
    if (block.kind === 'field-scope') {
      const startLine = flow.lineCount + 1;
      const joined: Segment[] = [];
      for (const parts of block.paragraphs) {
        if (joined.length) joined.push({ text: '\n', ids: [block.object.sourceId, parts[0]!.ids.at(-1)!], generated: true });
        joined.push(...parts);
      }
      appendSegments(flow, joined, ctx, uri);
      if (!flow.mapOnly && flow.lineCount >= startLine) {
        flow.blocks.push({
          blockId: block.object.sourceId, startLine, endLine: flow.lineCount, label: block.object.route,
          mapping: 'source-order', knownLoss: ctx.knownLossSourceIds.has(block.object.sourceId),
        });
      }
      continue;
    }
    const startLine = flow.lineCount + 1;
    appendSegments(flow, block.parts, ctx, uri);
    if (!flow.mapOnly && flow.lineCount >= startLine && (block.kind === 'heading' || block.kind === 'list-item' || block.kind === 'paragraph' || block.kind === 'inline')) {
      flow.blocks.push({
        blockId: block.object.sourceId, startLine, endLine: flow.lineCount, label: block.object.route,
        ...(block.kind === 'heading' ? { heading: true, headingText: headingText(block.parts) } : {}), mapping: 'source-order',
        knownLoss: ctx.knownLossSourceIds.has(block.object.sourceId),
      });
    }
  }
}

export function renderWordFlow(
  doc: WordProjectedDocument,
  ctx: Context,
  options: { uri?: UriResolver; plain?: ReadonlyMap<number, readonly string[]>; mapOnly?: true } = {},
): Flow {
  const flow = newFlow(options.mapOnly);
  if (!options.plain?.size) {
    renderWordBlocksToFlow(doc.blocks, ctx, flow, options.uri);
    return flow;
  }
  for (let i = 0; i <= doc.groups.length; i++) {
    const lines = options.plain.get(i);
    if (lines) for (const line of lines) appendLine(flow, line, ctx);
    if (i < doc.groups.length) renderWordBlocksToFlow(doc.groups[i]!.blocks, ctx, flow, options.uri);
  }
  return flow;
}

export function formatWordResourcesAppendix(doc: WordProjectedDocument, uri?: UriResolver): string {
  if (!doc.occurrences.length) return '';
  return '\n\nResources:\n' + doc.occurrences.map(({ segment }) => {
    const link = resolveLink(segment.resourceLink!, uri);
    const note = resourceMarkerNote(segment);
    return `${segment.text}: ${link.uri}${link.kind === 'preview' ? ` · ${link.data}` : ''}${note ? ` — ${note}` : ''}`;
  }).join('\n');
}
