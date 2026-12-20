import { inlineFormula } from '../office/formula-reading.js';
import { formulaGaps } from '../office/office-math-gaps.js';
import { captionedMarker, pictureCaption } from '../office/object-caption.js';
import { groupComments, noteName, storyAddress, textboxChainSuffix } from './word-story-reading.js';
import { savedPagination } from './word-page-fields.js';
import { contentsRows } from './word-contents.js';
import { drawingLabelList, drawingLayout, schematicReading } from './word-drawing-reading.js';
import { placePictureSigns, placeTableSigns } from './word-sign-layout.js';
import { groupSimpleShapes, placeParagraphArrow } from './word-simple-shapes.js';
import { packed } from '../office/shape-labels.js';
import { pipeReadingCell } from '../table-records.js';
import { markdownTableRow, markdownTableSeparator } from '../table-semantics.js';
import { chartMatrix, hasChartMatrix } from '../office/chart-reading.js';
import { readingOrder, type OfficeBox } from '../office/office-reading-order.js';
import { stripInlineMarkup } from '../view/search-projection.js';
import { displayRoute } from '../resource-uri.js';
import { compactDrawing, graphSummary, relationLines } from '../office/shape-reading.js';
import { shapeGraph, type ShapeNode, type ShapeConnector } from '../office/shape-graph.js';
import { wordEvidencePath, wordObjectPath, wordStoryPath } from '../word/word-routes.js';
import type { TableIR } from '../grid-types.js';
import {
  alert, containers, content, conversionReasons, drawingContent, drawingLocatorKey, escapeWordText, excluded, fail, fieldContainsSource, fieldPieces,
  hasHeading, hasUnsupportedTableChild, integer, isFormulaIssue, isMergeContinuation, leaves, marker, markerRef, nontext, omitWordSoftHyphens,
  paragraphSemantics, previewAsset, previewSegments, reading, record, ref, reps, tableCells, visualOnly,
  wordInlineEscapeOffsets, wordRunDecorations, wordRunScript,
  type Context, type ResourceLink, type Segment, type WordListMarker, type WordProjectedBlock,
  type WordProjectedDocument, type WordProjectedGroup, type WordProjectedTable, type WordProjectedTableCell,
  type WordProjectedTableEntry,
} from './word-projection-core.js';
import { scriptSegments, wordSegmentVisible } from './word-inline-styles.js';
import { wordObjectImageRoute } from './word-image-routes.js';
import { hasSourceXml } from './word-source-xml.js';
import type { WordObject, WordStory } from './word-types.js';

export function escapeWordSourceSegments(input: Segment[]): Segment[] {
  const isSource = (part: Segment) => !part.generated && !part.math && !part.tableBlock && !part.literalEscapes;
  const result: Segment[] = [];
  let atLineStart = true;
  const record = (text: string) => {
    const newline = text.lastIndexOf('\n');
    if (newline >= 0) atLineStart = !text.slice(newline + 1).trim();
    else if (text.trim()) atLineStart = false;
  };
  for (let index = 0; index < input.length;) {
    const first = input[index]!;
    if (!isSource(first)) {
      result.push(first);
      if (first.tableBlock) atLineStart = true;
      else record(first.text);
      index++;
      continue;
    }
    let end = index + 1;
    while (end < input.length && isSource(input[end]!)) end++;
    const parts = input.slice(index, end);
    const source = parts.map(part => part.text).join('');
    const offsets = wordInlineEscapeOffsets(source, atLineStart);
    let base = 0, next = 0;
    for (const part of parts) {
      const limit = base + part.text.length;
      let escaped = '', start = 0;
      while (next < offsets.length && offsets[next]! < limit) {
        const offset = offsets[next++]! - base;
        escaped += `${part.text.slice(start, offset)}\\`;
        start = offset;
      }
      result.push(escaped ? { ...part, text: escaped + part.text.slice(start), literalEscapes: true } : part);
      base = limit;
    }
    record(source);
    index = end;
  }
  return result;
}

function shortStoryContent(parts: Segment[], limit: number, plain = false): Segment[] | null {
  if (parts.some(part => part.tableBlock || part.resourceLink || part.text.includes('\n')
    || part.generated && !part.structural && part.text.trim())) return null;
  const styled = scriptSegments(parts);
  const rendered = plain ? styled.filter(part => !part.decorationTag) : styled;
  const text = rendered.map(part => part.text).join('');
  return /\S|\u3000/u.test(text) && Array.from(text).length <= limit ? rendered : null;
}

function floatingSign(body: Segment[], part: Segment, ctx: Context) {
  const owner = ctx.objects.get(part.ids.at(-1)!)!;
  if (body.length && !body.at(-1)!.text.endsWith(' ')) body.push({ text: ' ', ids: part.ids, generated: true });
  for (const preview of previewSegments(owner, ctx)) body.push({ ...preview, ids: part.ids });
}

function containingCell(object: WordObject, ctx: Context) {
  for (let parentId = object.parentId; parentId !== null;) {
    const parent = ctx.objects.get(parentId)!;
    if (parent.kind === 'cell') return parent;
    parentId = parent.parentId;
  }
}

function shortNoteContent(story: WordStory, ctx: Context): Segment[] | null {
  if (story.kind === 'comment' && ctx.manyComments && !ctx.options.review) return null;
  if (ctx.shortNotes.has(story.id)) return ctx.shortNotes.get(story.id)!;
  const root = story.rootIds.length === 1 ? ctx.objects.get(story.rootIds[0]!) : undefined;
  let value: Segment[] | null = null;
  if (root?.kind === 'paragraph' && story.attributes?.excludedFromDefault !== true && story.attributes?.excluded !== true) {
    const containsStoryReference = (object: WordObject): boolean => typeof object.attributes.storyRef === 'string'
      || object.childIds.some(id => containsStoryReference(ctx.objects.get(id)!));
    if (!containsStoryReference(root)) value = shortStoryContent(segments(root, ctx), 200);
  }
  ctx.shortNotes.set(story.id, value);
  return value;
}

function inlineStoryMarker(label: string, parts: Segment[], owner: WordObject): Segment[] {
  const start = `[${label}: `;
  const body = parts.map(part => ({ ...part, text: part.text.replace(/[\]|]/gu, '\\$&') }));
  const inlineMarker = { text: `${start}${body.map(part => part.text).join('')}]` };
  return [
    { text: start, ids: [owner.sourceId], generated: true, inlineMarker },
    ...body.map(part => ({ ...part, ids: [owner.sourceId, ...part.ids], inlineMarker })),
    { text: ']', ids: [owner.sourceId], generated: true, inlineMarker },
  ];
}

function tableSegment(object: WordObject, ctx: Context, stack: Set<string>): Segment {
  const table = projectWordTable(object, ctx, stack);
  return { text: '', ids: [object.sourceId], tableBlock: { sourceId: object.sourceId, ancestors: [...stack], table } };
}

export function floatingAnchor(object: WordObject): string | undefined {
  const layout = object.attributes.layout;
  if (record(layout) && layout.kind === 'floating' && typeof layout.anchorParagraphId === 'string') return layout.anchorParagraphId;
}

export function wordRelations(object: WordObject, ctx: Context) {
  const canvas = object.attributes.canvas as { nodes: ShapeNode[]; connectors: ShapeConnector[] } | undefined;
  if (!canvas || excluded(object)) return;
  const group = drawingLabelGroups(ctx).byDrawingId.get(object.sourceId);
  const nodes = canvas.nodes.map(node => ({ ...node, text: group?.get(node.id) }));
  const connectors = canvas.connectors.map(connector => ({ ...connector,
    label: group?.get(Number(connector.sourceObject.slice('shape-'.length))) }));
  return shapeGraph(nodes, connectors);
}

// Only code produced by the diagram renderer can become a Markdown fence.
// Keep unrelated text (including source backticks) outside the code block.
function diagramParts(lines: string[], owner: WordObject): Segment[] {
  const ids = [owner.sourceId];
  const start = lines.findIndex(line => /^`{3,}mermaid$/u.test(line));
  const end = start < 0 ? -1 : lines.indexOf(lines[start]!.slice(0, -'mermaid'.length), start + 1);
  const plain = (rows: string[]): Segment[] => rows.length
    ? [{ text: '\n' + rows.join('\n') + '\n', ids, generated: true, diagram: 'text' }] : [];
  if (end <= start) return plain(lines);
  return [...plain(lines.slice(0, start)), { text: '\n' + lines.slice(start, end + 1).join('\n') + '\n',
    ids, generated: true, diagram: 'mermaid' }, ...plain(lines.slice(end + 1))];
}

export function drawingLabelGroups(ctx: Context): NonNullable<Context['drawingGroups']> {
  if (ctx.drawingGroups) return ctx.drawingGroups;
  const result: NonNullable<Context['drawingGroups']> = { byDrawingId: new Map(), swallowedAnchors: new Set() };
  ctx.drawingGroups = result;
  if (ctx.options.review) return result;
  const drawingByLocator = new Map<string, WordObject | null>();
  for (const object of ctx.objects.values()) {
    if (object.kind !== 'drawing' || excluded(object)) continue;
    const locator = drawingLocatorKey(object.attributes.drawingLocator);
    if (!locator) continue;
    if (!drawingContent(object, ctx)) continue;
    drawingByLocator.set(locator, drawingByLocator.has(locator) ? null : object);
  }
  if (!drawingByLocator.size) return result;
  const anchorsByLocator = new Map<string, { anchor: WordObject; story: WordStory }[]>();
  for (const object of ctx.objects.values()) {
    if (excluded(object) || typeof object.attributes.storyRef !== 'string') continue;
    const locator = drawingLocatorKey(object.attributes.drawingLocator);
    if (!locator || !drawingByLocator.get(locator)) continue;
    const story = ctx.stories.get(object.attributes.storyRef);
    if (!story || story.kind !== 'textbox') continue;
    const list = anchorsByLocator.get(locator) ?? [];
    list.push({ anchor: object, story });
    anchorsByLocator.set(locator, list);
  }
  for (const [locator, anchors] of anchorsByLocator) {
    const drawing = drawingByLocator.get(locator)!;
    const canvas = drawing.attributes.canvas as { nodes: ShapeNode[]; connectors: ShapeConnector[] } | undefined;
    const diagram = drawingLayout(drawing);
    const positioned = diagram && new Map(diagram.items.map(item => [item.id, item.bounds]));
    const labelsOnly = drawing.attributes.wordPicture === true;
    if (ctx.portable && !canvas && !drawing.attributes.vectorLayout) continue;
    if (!canvas && !positioned && !labelsOnly && anchors.length < 2) continue;
    const shapes = new Set<number>(), stories = new Set<number>(), ambiguous = new Set<number>();
    const register = (set: Set<number>, id: number) => {
      if (set.has(id)) ambiguous.add(id);
      set.add(id);
    };
    if (canvas) {
      for (const node of canvas.nodes) register(shapes, node.id);
      for (const edge of canvas.connectors) register(shapes, Number(edge.sourceObject.slice('shape-'.length)));
    } else if (positioned) {
      for (const id of positioned.keys()) register(shapes, id);
    }
    if (canvas || positioned) {
      for (const { anchor } of anchors) if (typeof anchor.attributes.canvasId === 'number') register(stories, anchor.attributes.canvasId);
    }
    const labels = new Map<number, string>(), consumed: string[] = [];
    // A Word drawing's text stories are often stored in stacking order.
    // Read its anchor boxes in spatial order (source twips to EMU).
    const ordered = labelsOnly || positioned ? readingOrder(anchors.map(({ anchor }): OfficeBox | null => {
      if (positioned) {
        const b = positioned.get(Number(anchor.attributes.canvasId));
        if (!b) return null;
        return [Math.min(b[0], b[2]) * 635, Math.min(b[1], b[3]) * 635,
          Math.max(b[0], b[2]) * 635, Math.max(b[1], b[3]) * 635];
      }
      const shape = anchor.locator.shape;
      const b = record(shape) && shape.bounds;
      if (!Array.isArray(b) || b.length !== 4 || !b.every(Number.isFinite) || b[2] <= b[0] || b[3] <= b[1]) return null;
      return [b[0] * 635, b[1] * 635, b[2] * 635, b[3] * 635];
    }), 'rows').map(i => anchors[i]!) : anchors;
    for (const { story, anchor } of ordered) {
      const id = anchor.attributes.canvasId;
      // A canvas label needs exactly one source object and one admitted story.
      // Keep any other story in the body, independent of its neighbours.
      if ((canvas || positioned) && (typeof id !== 'number' || !shapes.has(id) || ambiguous.has(id))) continue;
      const content: string[] = [];
      let plain = true;
      for (const rootId of story.rootIds) {
        const root = ctx.objects.get(rootId);
        if (!root || excluded(root)) continue;
        if (root.kind !== 'paragraph') { plain = false; break; }
        const parts = segments(root, ctx, new Set([drawing.sourceId]));
        if (!parts.some(wordSegmentVisible)) continue;
        const short = shortStoryContent(parts, canvas ? ctx.width : positioned ? 80 : 40, !!positioned);
        if (!short) { plain = false; break; }
        content.push(short.map(part => part.text).join('').trim());
      }
      const text = content.join(positioned ? '\n' : ' ');
      if (!plain || !text || text.length > ctx.width || !canvas && !positioned && !labelsOnly && content.length !== 1) continue;
      labels.set((canvas || positioned) && typeof id === 'number' ? id : -1 - labels.size, text);
      consumed.push(anchor.sourceId);
    }
    if (!labels.size || !canvas && !positioned && !labelsOnly && labels.size !== anchors.length) continue;
    result.byDrawingId.set(drawing.sourceId, labels);
    for (const id of consumed) result.swallowedAnchors.add(id);
  }
  for (const drawing of drawingByLocator.values()) {
    if (!drawing?.attributes.vectorLayout || !hasSourceXml(drawing)) continue;
    for (const item of drawingLayout(drawing)!.items) {
      const picture = item.picture && ctx.routes.get(item.picture);
      if (!picture || !picture.attributes.pictureText || excluded(picture) || picture.attributes.canvasId !== item.id
        || picture.attributes.diagramOwner !== drawing.sourceId) continue;
      const rep = reading(picture, ctx), value = rep && content(rep);
      if (!rep || !value || rep.sourceCoverage === 'partial') continue;
      const label = rep.kind === 'latex' ? inlineFormula(value, '$') : value;
      if (label.length > Math.min(ctx.width, 80) || /[\r\n]/u.test(label)) continue;
      const labels = result.byDrawingId.get(drawing.sourceId) ?? new Map<number, string>();
      labels.set(item.id, label);
      result.byDrawingId.set(drawing.sourceId, labels);
      result.swallowedAnchors.add(picture.sourceId);
    }
  }
  return result;
}

function textboxSegments(owner: WordObject, story: WordStory, ctx: Context, stack: Set<string>): Segment[] {
  if (drawingLabelGroups(ctx).swallowedAnchors.has(owner.sourceId)) return [];
  const blocks = story.rootIds.map(id => {
    const root = ctx.objects.get(id)!;
    const parts = root.kind === 'table' && (!excluded(root) || ctx.options.review)
      ? [tableSegment(root, ctx, stack)] : segments(root, ctx, stack);
    return { root, parts };
  });
  const visible = blocks.filter(({ parts }) => parts.some(wordSegmentVisible));
  const chainNote = textboxChainSuffix(story);
  const newline: Segment = { text: '\n', ids: [owner.sourceId], generated: true };
  if (!visible.length) {
    if (story.attributes?.linkedContinuation === true && chainNote) {
      return [newline, { text: `[textbox continuation · ${chainNote}]`, ids: [owner.sourceId], generated: true }, newline];
    }
    return [];
  }
  const first = visible[0]!;
  const short = !ctx.portable && !chainNote && blocks.length === 1 && first.root.kind === 'paragraph'
    ? shortStoryContent(first.parts, 80) : null;
  const route = `${wordStoryPath(story.route)}reading.txt`;
  const link: ResourceLink | undefined = ctx.portable ? {
    kind: 'story', route, uri: ref(ctx, route, 'Textbox source story', 'story'),
    title: 'Textbox source story',
  } : undefined;
  const openText = '[' + [link ? 'textbox' : chainNote ? storyAddress(story.route) : 'textbox', chainNote].filter(Boolean).join(' · ') + ']';
  const opening: Segment[] = short ? short[0]?.structural === 'pagination'
    ? short.map(part => ({ ...part, ids: [owner.sourceId, ...part.ids] }))
    : inlineStoryMarker('textbox', short, owner) : [
    {
      text: openText, ids: [owner.sourceId], generated: true,
      ...(link ? { resourceLink: link } : {}),
    },
  ];
  if (link) ctx.resourceMarkers.set(route, opening[0]!);
  const result = [newline, ...opening, newline];
  if (!short) {
    for (const { parts } of visible) {
      result.push(...parts.map(part => ({ ...part, ids: [owner.sourceId, ...part.ids] })), newline);
    }
    if (!ctx.portable) result.push({ text: '[/textbox]', ids: [owner.sourceId], generated: true }, newline);
  }
  const anchorParagraphId = floatingAnchor(owner);
  if (anchorParagraphId) {
    alert(ctx, 'READING_ORDER_ANCHORED',
      'Floating textbox content follows its source anchor paragraph; absolute placement remains unverified.', 'info');
    return result.map(part => ({ ...part, anchoredTo: anchorParagraphId }));
  }
  return result;
}

function noteSegments(owner: WordObject, story: WordStory, ctx: Context): Segment[] {
  const short = ctx.portable ? null : shortNoteContent(story, ctx);
  const route = `${wordStoryPath(story.route)}reading.txt`;
  const label = noteName(story, !!short);
  const uri = markerRef(ctx, owner, route, `${story.kind} story`, 'story');
  if (short) return inlineStoryMarker(label, short, owner);
  if (!ctx.portable && !ctx.options.review && ctx.manyComments && story.kind === 'comment') {
    const match = /^comments\/([1-9]\d*)$/u.exec(story.route);
    if (match) return [{ text: '[comment ' + match[1] + ']', commentOrdinal: Number(match[1]), ids: [owner.sourceId],
      generated: true, evidenceUris: [uri], evidenceRoutes: [route] }];
  }
  const segment: Segment = {
    text: ctx.portable ? `[${label}]` : `[${label} · ${storyAddress(story.route)}]`, ids: [owner.sourceId], generated: true,
    resourceLink: { kind: 'story', route, uri, title: `${story.kind} source story` },
  };
  ctx.resourceMarkers.set(route, segment);
  return [segment];
}

function scopedFieldParts(object: WordObject, ctx: Context, stack: Set<string>): Segment[][] {
  const scope = ctx.fieldScope, range = ctx.fieldRange;
  ctx.fieldScope = undefined;
  ctx.fieldRange = object;
  try {
    return fieldPieces(object, ctx).map(piece => {
      const parts = segments(piece, ctx, stack);
      const paragraph = ctx.objects.get(String(piece.attributes.paragraphId ?? ''));
      return parts.map(part => ({ ...part, ids: [object.sourceId, ...(paragraph ? [paragraph.sourceId] : []), ...part.ids] }));
    }).filter(parts => parts.length > 0);
  } finally { ctx.fieldScope = scope; ctx.fieldRange = range; }
}

export function segments(object: WordObject, ctx: Context, stack = new Set<string>()): Segment[] {
  if (stack.has(object.sourceId) || stack.size >= 128) fail('Word source traversal is cyclic or too deep.');
  const next = new Set(stack).add(object.sourceId), attr = object.attributes;
  if (ctx.fieldRange && object !== ctx.fieldRange && (!object.childIds.length || nontext.has(object.kind) || reading(object, ctx)) && !fieldContainsSource(ctx.fieldRange, object)) return [];
  if (object.sourceId === ctx.fieldScope) {
    const result: Segment[] = [];
    for (const parts of scopedFieldParts(object, ctx, stack)) {
      if (result.length) result.push({ text: '\n', ids: [object.sourceId, parts[0]!.ids.at(-1)!], generated: true });
      result.push(...parts);
    }
    return result;
  }
  if (excluded(object) && !ctx.options.review) {
    const field = object.kind === 'field' ? object : object.kind === 'field-fragment' && typeof attr.fieldId === 'string' ? ctx.objects.get(attr.fieldId) : undefined;
    if (field && record(field.attributes.sourceSpan)) return object.childIds.flatMap(id => segments(ctx.objects.get(id)!, ctx, next))
      .filter(part => !fieldContainsSource(field, ctx.objects.get(part.ids.at(-1)!)!));
    return [];
  }
  const admitted = reading(object, ctx);
  if (ctx.options.review && excluded(object) && object.kind === 'text' && typeof attr.text === 'string') {
    return [{ text: `[Excluded source${attr.fieldInstruction ? ' field instruction; not executed' : ''}: ${escapeWordText(attr.text)}]`, ids: [object.sourceId], generated: true }];
  }
  if ((attr.duplicatePreviewOf || attr.drawingDecoration === 'transparent-placeholder') && !ctx.options.review) return [];
  if (attr.diagramOwner && attr.pictureText && drawingLabelGroups(ctx).swallowedAnchors.has(object.sourceId)) return [];
  if (attr.diagramOwner && !attr.pictureText && !ctx.options.review && !ctx.portable) {
    const owner = ctx.objects.get(String(attr.diagramOwner));
    if (owner && !excluded(owner) && (!owner.attributes.vectorLayout || previewAsset(object, ctx)?.type === 'image')) return [];
  }
  if (typeof attr.storyRef === 'string') {
    const story = ctx.stories.get(attr.storyRef);
    if (story) return story.kind === 'textbox' ? textboxSegments(object, story, ctx, next) : noteSegments(object, story, ctx);
    return marker(object, ctx, 'referenced source story is unavailable');
  }
  if (object.kind === 'note') return marker(object, ctx, 'referenced note story is unavailable');
  if (attr.altChunkKind === 'docx' && ctx.options.embeddedDocuments?.has(object.sourceId)) {
    const embeddedDoc = ctx.options.embeddedDocuments.get(object.sourceId)!;
    return [{
      text: `[embedded ${embeddedDoc.format.toUpperCase()} altChunk: ${embeddedDoc.uri}]`,
      ids: [object.sourceId],
      generated: true,
      evidenceUris: [embeddedDoc.uri],
    }];
  }
  if (admitted) {
    const math = admitted.kind === 'latex' || typeof admitted.latex === 'string';
    const sourceText = content(admitted)!;
    const displayText = math ? sourceText : omitWordSoftHyphens(sourceText);
    let text = escapeWordText(displayText);
    if (attr.drawingKind === 'primitive' && object.kind === 'drawing' && !excluded(object)) {
      const arrow = !ctx.options.review ? attr.arrow as Segment['arrow'] : undefined;
      return [{ text: '[' + text + ']', shapeCaption: text, floatingShape: attr.floating === true, ids: [object.sourceId],
        ...(arrow && { arrow }), ...((arrow || object.locator.kind === 'doc-binary') && { anchoredTo: floatingAnchor(object) }), generated: true }];
    }
    if (ctx.portable && object.kind === 'drawing' && hasChartMatrix(attr.chart)) {
      const full = chartMatrix(attr.chart);
      const pipe = (row: string[]) => markdownTableRow(row.map(value => pipeReadingCell(value)));
      const body = [full.caption, ...full.details, pipe(full.columns), markdownTableSeparator(full.columns.length), ...full.rows.map(pipe)];
      return [{ text: '\n' + body.join('\n') + '\n', ids: [object.sourceId], generated: true, chart: attr.chart }];
    }
    if (attr.diagramMermaid === true && object.kind === 'drawing' && !excluded(object)) {
      return diagramParts(text.split('\n'), object);
    }
    const style = record(attr.style) ? attr.style : {};
    const script = wordRunScript(style), decorations = wordRunDecorations(style, Boolean(ctx.portable));
    const mathDelimiter = math && !script ? attr.display === true ? '$$' : '$' : undefined;
    if (mathDelimiter) text = admitted.sourceCoverage === 'partial' ? mathDelimiter + text + mathDelimiter
      : inlineFormula(text, mathDelimiter);
    if (ctx.options.review && excluded(object)) text = `[Excluded source: ${text}]`;
    const result: Segment[] = [];
    if (!sourceText || displayText) result.push({
      text, ids: [object.sourceId],
      ...(decorations.length ? { decorations } : {}),
      ...(attr.generatedDiagnostic === true ? { generated: true } : {}),
      ...(math ? { math: true } : {}),
      ...(mathDelimiter ? { mathDelimiter } : {}),
      ...(script ? { script } : {}),
    });
    if (math && admitted.sourceCoverage === 'partial') {
      const gaps = formulaGaps(sourceText);
      const diagnostic = gaps.length ? 'Partial formula · ' + gaps.join(', ') : 'Partial formula';
      const asset = previewAsset(object, ctx);
      const label = ctx.portable ? ' details' : gaps.length ? '' : ' [equation source incomplete · issues.txt]';
      result.push(...(asset?.type === 'image' ? previewSegments(object, ctx, { message: diagnostic, formula: true }) : marker(object, ctx, diagnostic, label)));
    }
    if (!math && admitted.sourceCoverage === 'partial' && attr.binaryTextOnly === true && attr.generatedDiagnostic !== true) {
      const reasons = (ctx.issuesByOwner.get(object.sourceId) ?? []).map(issue => `${issue.code}: ${issue.message}`);
      result.push(...marker(object, ctx, `partial binary source extraction; ${reasons.join(' | ') || 'original stream ranges are retained; text or object interpretation is incomplete'}`));
    }
    if (!math && admitted.sourceCoverage === 'partial' && object.kind === 'field') {
      result.push(...marker(object, ctx, 'partial field instruction; mathematical meaning is unresolved; inspect the complete source evidence'));
    }
    return result;
  }
  if (object.kind === 'tab') return [{ text: '\t', ids: [object.sourceId] }];
  if (['break', 'line-break'].includes(object.kind)) return [{ text: '\n', ids: [object.sourceId] }];
  if (object.kind === 'no-break-hyphen') return [{ text: '‑', ids: [object.sourceId] }];
  if (object.kind === 'soft-hyphen') return [];
  if (object.kind === 'picture' || object.kind === 'ole' || object.kind === 'object') {
    const asset = previewAsset(object, ctx);
    const reasons = conversionReasons(object, ctx, !asset);
    const anchorParagraphId = floatingAnchor(object);
    const wrapFloating = (parts: Segment[]) => {
      if (!anchorParagraphId) return parts;
      alert(ctx, 'READING_ORDER_ANCHORED',
        'Floating drawing or picture follows its source anchor paragraph; absolute placement remains unverified.', 'info');
      return [{ text: '\n', ids: [object.sourceId], generated: true, anchoredTo: anchorParagraphId },
        ...parts.map(part => ({ ...part, anchoredTo: anchorParagraphId })),
        { text: '\n', ids: [object.sourceId], generated: true, anchoredTo: anchorParagraphId }];
    };
    const pictureSign = attr.pictureSign as Segment['pictureSign'];
    if (pictureSign && asset && anchorParagraphId && stack.has(anchorParagraphId) && !ctx.options.review) {
      return [{ text: pictureSign.symbol, ids: [object.sourceId], generated: true, anchoredTo: anchorParagraphId, pictureSign }];
    }
    const boundEmbedded = ctx.options.embeddedDocuments?.get(object.sourceId);
    if (boundEmbedded && !ctx.portable) {
      const type = boundEmbedded.format.toUpperCase();
      const details: string[] = [];
      const decodedUri = (() => {
        try { return decodeURIComponent(boundEmbedded.uri).toLowerCase(); } catch { return boundEmbedded.uri.toLowerCase(); }
      })();
      if (boundEmbedded.originalFilename && !decodedUri.includes(`/embedded/${boundEmbedded.originalFilename.toLowerCase()}`)) {
        details.push(`name=${JSON.stringify(boundEmbedded.originalFilename)}`);
      }
      if (boundEmbedded.sheetNames?.length) {
        const shown = boundEmbedded.sheetNames.slice(0, 4).map(name => JSON.stringify(name)).join(', ');
        const more = boundEmbedded.sheetNames.length > 4 ? ` (+${boundEmbedded.sheetNames.length - 4} more)` : '';
        details.push(`sheets: ${shown}${more}`);
      }
      const evidenceUris: string[] = [boundEmbedded.uri];
      const evidenceRoutes: string[] = [];
      ctx.refs.set(boundEmbedded.uri, {
        status: 'available',
        uri: boundEmbedded.uri,
        reason: null,
        label: `Embedded ${type} document`,
        kind: 'text',
      });
      if (asset) {
        const previewRoute = wordObjectImageRoute(object);
        const previewUri = ref(ctx, previewRoute, `Embedded ${type} preview`, 'image');
        details.push(`preview ${displayRoute(previewRoute, 'read_image')}`);
        evidenceUris.push(previewUri);
        evidenceRoutes.push(previewRoute);
      }
      const label = details.length
        ? `[embedded ${type} ${boundEmbedded.uri}; ${details.join('; ')}]`
        : `[embedded ${type} ${boundEmbedded.uri}]`;
      return wrapFloating([{
        text: label,
        ids: [object.sourceId],
        generated: true,
        evidenceUris,
        ...(evidenceRoutes.length ? { evidenceRoutes } : {}),
      }]);
    }
    if (asset) {
      const formula = reasons.some(isFormulaIssue) || Array.isArray(attr.embeddedMath) && attr.embeddedMath.length > 0;
      return wrapFloating(previewSegments(object, ctx, reasons.length ? { message: reasons.join(' | '), formula } : undefined));
    }
    if (attr.linkedPicture) return wrapFloating(marker(object, ctx, 'The linked picture has no stored pixels.',
      captionedMarker('linked image unavailable', pictureCaption(attr), ctx.width)));
    if (reasons.length) return wrapFloating(marker(object, ctx, reasons.join(' | ')));
  }
  if (object.kind === 'equation' || object.kind === 'symbol') {
    const known = reps(object, ctx).some(rep => rep.correctness === 'known-error');
    return marker(object, ctx, known ? 'known-error conversion withheld from reading' : 'no admitted text representation');
  }
  if (object.kind === 'field' && record(attr.formField)) {
    const ff = attr.formField;
    if (ff.kind === 'checkbox') {
      return [{ text: ff.checked === true ? '[x]' : '[ ]', ids: [object.sourceId], generated: true }];
    }
    if (ff.kind === 'dropdown' && attr.resultStatus === 'form-field' && typeof ff.selectedText === 'string' && ff.selectedText.length > 0) {
      return [{ text: ff.selectedText, ids: [object.sourceId], generated: true }];
    }
  }
  if (object.kind === 'field' && attr.resultStatus === 'missing') {
    const label = attr.fieldType === 'TOC' && !ctx.portable ? '[saved contents unavailable · index.txt]' : undefined;
    return marker(object, ctx, `${typeof attr.fieldClass === 'string' ? attr.fieldClass + ' field; ' : ''}saved field result unavailable; instruction not executed`, label);
  }
  if (leaves.has(object.kind)) return marker(object, ctx, 'source text has no admitted representation');
  if (nontext.has(object.kind) || attr.disposition === 'unresolved' && !object.childIds.length) {
    let customLabel: string | undefined;
    let vector: string[] | undefined;
    const isDrawing = drawingContent(object, ctx);
    const renderableDrawing = isDrawing && Boolean(drawingLocatorKey(attr.drawingLocator)) && (hasSourceXml(object) || !!attr.binaryDiagram);
    const graph = isDrawing && !ctx.options.review ? wordRelations(object, ctx) : undefined;
    const diagram = graph && (ctx.portable ? relationLines(graph, { width: ctx.width })
      : !containingCell(object, ctx) && compactDrawing(graph, ctx.width));
    if (graph) {
      const address = wordObjectPath(object.route);
      customLabel = diagram ? ctx.portable ? '[diagram]' : `[diagram ${address}]`
        : `[${graphSummary(graph)} · read ${address}]`;
    } else if (isDrawing && !ctx.options.review) {
      const grouped = drawingLabelGroups(ctx).byDrawingId.get(object.sourceId);
      const plan = drawingLayout(object);
      const labels = !plan && grouped?.size ? drawingLabelList(grouped, attr.wordPicture === true) : undefined;
      if (renderableDrawing && plan) {
        const source = schematicReading(plan, grouped ?? new Map(), ctx.width);
        const kind = attr.vectorLayout ? 'diagram' : 'schematic';
        const prefix = ctx.portable ? kind : kind + ' ' + displayRoute(wordObjectImageRoute(object), 'read_image');
        const details = ctx.portable ? source.geometry : source.brief;
        if (attr.vectorLayout) {
          customLabel = '[' + prefix + (plan.partial ? ' · partial geometry' : '') + ']';
          vector = source.panels ? [...source.summary] : [];
          if (!source.panels) {
            packed(vector, '', source.summary, Math.min(ctx.width, 160));
            if (vector.length && customLabel.length + vector[0]!.length + 1 <= Math.min(ctx.width, 160)) customLabel += ' ' + vector.shift();
          }
        } else customLabel = '[' + [prefix, details].filter(Boolean).join(' · ') + ']';
      } else if (renderableDrawing && !ctx.portable) {
        const imageRoute = displayRoute(wordObjectImageRoute(object), 'read_image');
        customLabel = `[drawing ${imageRoute}${labels ? '; labels: ' + labels : ''}]`;
      } else if (object.locator.kind === 'doc-binary' && !ctx.portable) {
        customLabel = labels ? `[drawing · labels: ${labels}]` : '[drawing]';
      } else if (labels) {
        customLabel = `[drawing not rendered · labels: ${labels} · issues.txt]`;
      }
    }
    const parts: Segment[] = vector
      ? [{ ids: [object.sourceId], generated: true, text: '\n' + [customLabel, ...vector].join('\n') + '\n', diagram: 'text' }]
      : diagram
      ? [{ ids: [object.sourceId], text: '\n' + customLabel!, generated: true, diagram: 'text' }, ...diagramParts(diagram, object)]
      : marker(object, ctx, 'source content is unresolved or unsupported', customLabel);
    if ((graph || vector) && parts[0] && !ctx.portable) {
      const route = wordObjectPath(object.route) + '/reading.txt';
      parts[0].evidenceRoutes = [route];
      parts[0].evidenceUris = [markerRef(ctx, object, route, vector ? 'Diagram layout' : 'Shape relations', 'text')];
    } else if (renderableDrawing && !ctx.portable) {
      const imageRoute = wordObjectImageRoute(object);
      const imageUri = markerRef(ctx, object, imageRoute, 'Drawing preview', 'image');
      if (parts[0]) {
        parts[0].evidenceRoutes = [...(parts[0].evidenceRoutes ?? []), imageRoute];
        parts[0].evidenceUris = [...(parts[0].evidenceUris ?? []), imageUri];
      }
    }
    const anchoredTo = (object.kind === 'drawing' || object.kind === 'unresolved' || object.kind === 'picture' || object.kind === 'ole' || object.kind === 'object')
      ? floatingAnchor(object) : undefined;
    if (anchoredTo) {
      alert(ctx, 'READING_ORDER_ANCHORED',
        'Floating drawing or picture follows its source anchor paragraph; absolute placement remains unverified.', 'info');
      return parts.map(part => ({ ...part, anchoredTo }));
    }
    return parts;
  }
  if (!object.childIds.length && !['paragraph', 'table', 'row', 'cell', 'body', 'story'].includes(object.kind) && !containers.has(object.kind)) return marker(object, ctx, 'source kind is unsupported');
  const result: Segment[] = [];
  if (object.kind === 'paragraph' && ctx.structuralRevisionSourceIds.has(object.sourceId)) {
    const detailsRoute = wordEvidencePath(object.route);
    const reviewRoute = 'all/reading.txt';
    const details = markerRef(ctx, object, detailsRoute, 'Structural revision source', 'data');
    const review = ref(ctx, reviewRoute, 'Review source revisions', 'text');
    const text = ctx.portable ? `[结构修订未完整解释; Details: ${details}; Review: ${review}] `
      : `[revision ${reviewRoute}; 结构修订未完整解释] `;
    result.push({
      text, ids: [object.sourceId], generated: true,
      evidenceUris: [details, review], evidenceRoutes: [detailsRoute, reviewRoute],
      revisionRoutes: { details: detailsRoute, review: reviewRoute },
    });
  }
  const externalHref = ctx.portable && object.kind === 'link' && attr.external === true
    && typeof attr.target === 'string' && /^(?:https?:|mailto:)/i.test(attr.target.trim()) ? attr.target.trim() : undefined;
  for (const id of object.childIds) {
    const child = ctx.objects.get(id)!;
    if (child.kind === 'table') {
      result.push(tableSegment(child, ctx, next));
    } else {
      const children = segments(child, ctx, next);
      if (child.kind === 'paragraph' && result.length && children.length) result.push({ text: '\n', ids: [object.sourceId], generated: true });
      const field = object.kind === 'field' ? object : object.kind === 'field-fragment' && typeof attr.fieldId === 'string' ? ctx.objects.get(attr.fieldId) : undefined;
      for (const segment of children) {
        const source = ctx.objects.get(segment.ids.at(-1)!)!;
        const inside = !field || fieldContainsSource(field, source);
        const owners = inside ? [object.sourceId, ...(field && field !== object ? [field.sourceId] : [])] : [];
        result.push({ ...segment, ids: [...owners, ...segment.ids], ...(externalHref && !segment.tableBlock ? { externalHref } : {}) });
      }
    }
  }
  if (object.kind === 'content-control' && record(attr.control)) {
    const ctrl = attr.control;
    const combinedText = result.map(part => part.text).join('').trim();
    if (ctrl.kind === 'checkbox') {
      const box = ctrl.checked === true ? '[x]' : '[ ]';
      const onlyBoxGlyph = !combinedText || /^(?:[☐☑☒☐☑☒□■]|\[unknown symbol\])$/u.test(combinedText);
      if (onlyBoxGlyph) {
        return [{ text: box, ids: [object.sourceId], generated: true }];
      }
      return [{ text: `${box} `, ids: [object.sourceId], generated: true }, ...result];
    }
    if (ctrl.kind === 'date' && !combinedText && typeof ctrl.fullDate === 'string' && ctrl.fullDate.trim()) {
      return [{ text: ctrl.fullDate.trim().slice(0, 10), ids: [object.sourceId], generated: true }];
    }
  }
  if (object.kind === 'paragraph') {
    const { heading, numbering, level } = paragraphSemantics(object);
    if (ctx.manyComments) groupComments(result);
    const originalLength = result.length;
    if (heading) {
      let retained = 0;
      for (const part of result) {
        const source = part.shapeCaption || part.resourceLink?.kind === 'unresolved' ? ctx.objects.get(part.ids.at(-1)!) : undefined;
        if (source?.storyId === object.storyId && source.attributes.drawingDecoration) continue;
        result[retained++] = part;
      }
      result.length = retained;
    }
    if (result.some(part => part.pictureSign)) {
      const cell = containingCell(object, ctx), table = cell?.attributes.tableId;
      if (!cell) placePictureSigns(result, object.sourceId);
      else if (typeof table === 'string' && stack.has(table)) {
        // Deferring to the row avoids assigning a floating symbol to its
        // anchor cell before examining the fixed column boundaries.
        for (const part of result) if (part.pictureSign) delete part.anchoredTo;
      }
    }
    if (result.some(part => part.arrow)) placeParagraphArrow(result, object.sourceId);
    const anchored = result.filter(part => part.anchoredTo === object.sourceId);
    if (anchored.length) {
      const body = result.filter(part => part.anchoredTo !== object.sourceId);
      let drawings: Segment | undefined, count = 0;
      for (const { anchoredTo, ...part } of anchored) {
        if (part.pictureSign) {
          floatingSign(body, part, ctx);
          continue;
        }
        const simple = !ctx.portable && part.resourceLink?.kind === 'unresolved' && part.text === '[drawing]';
        if (simple && drawings) {
          drawings.text = '[' + (++count) + ' drawings]';
          drawings.ids.push(...part.ids);
          continue;
        }
        drawings = simple ? part : undefined;
        count = 1;
        if (part.resourceLink?.kind === 'unresolved' && body.length && !body.at(-1)!.text.endsWith('\n')) {
          body.push({ text: '\n', ids: part.ids, generated: true });
        }
        body.push(part);
      }
      result.splice(0, result.length, ...body);
    }
    if (result.some(part => part.shapeCaption)) groupSimpleShapes(result, !containingCell(object, ctx));
    const hasText = result.some(part => part.text.trim());
    const hasNumbering = numbering?.status === 'unresolved' || typeof attr.resolvedMarker === 'string' && attr.resolvedMarker.length > 0;
    const prefix: Segment[] = [];
    if (heading && (hasText || result.length === originalLength && hasNumbering) && !containingCell(object, ctx)) {
      prefix.push({ text: `${'#'.repeat(heading)} `, ids: [object.sourceId], generated: true, structural: 'heading' });
    }
    if (numbering?.status === 'unresolved') {
      if (level) prefix.push({ text: '  '.repeat(level), ids: [object.sourceId], generated: true, structural: 'list' });
      if (ctx.portable) {
        prefix.push(...marker(object, ctx, 'Automatic numbering requires source numbering evidence.', '[list number unresolved]'));
      } else {
        prefix.push({ text: '[list number unresolved]', ids: [object.sourceId], generated: true });
      }
      prefix.push({ text: ' ', ids: [object.sourceId], generated: true });
    } else if (typeof attr.resolvedMarker === 'string' && attr.resolvedMarker) {
      prefix.push({ text: `${'  '.repeat(level)}${escapeWordText(attr.resolvedMarker)} `, ids: [object.sourceId], generated: true, structural: 'list' });
    } else if (hasText && numbering && numbering.status !== 'resolved') {
      prefix.push({ text: `${'  '.repeat(level)}- `, ids: [object.sourceId], generated: true, structural: 'list' });
    }
    const pagination = savedPagination(object, result, ctx);
    if (pagination) prefix.push(pagination);
    result.unshift(...prefix);
  }
  if (ctx.options.review && attr.revision) {
    const revision = record(attr.revision) ? attr.revision.kind ?? 'unknown' : attr.revision;
    result.unshift({ text: `[Revision ${escapeWordText(String(revision))}] `, ids: [object.sourceId], generated: true });
  }
  if (object.kind === 'ruby') {
    alert(ctx, 'WORD_RUBY_UNSUPPORTED', `${object.route}: ruby relationship is retained in data; reading contains source children.`, 'warning', { sourceIds: [object.sourceId] });
    result.unshift({ text: '[Ruby structure — see source data] ', ids: [object.sourceId], generated: true });
  }
  return result;
}

export function visibleSourceIds(roots: string[], ctx: Context) {
  const ids = new Set<string>();
  const visit = (id: string) => {
    if (ids.has(id)) return;
    const object = ctx.objects.get(id)!;
    if (excluded(object)) return;
    ids.add(id);
    if (typeof object.attributes.storyRef === 'string') {
      const story = ctx.stories.get(object.attributes.storyRef);
      if (story && (story.kind === 'textbox' || shortNoteContent(story, ctx))) story.rootIds.forEach(visit);
      return;
    }
    if (reading(object, ctx) || nontext.has(object.kind)) return;
    object.childIds.forEach(visit);
  };
  roots.forEach(visit);
  return ids;
}

function buildTableEvidence(object: WordObject, ctx: Context, cellRawParts?: Map<string, Segment[]>): TableIR {
  const offset = object.attributes.coordinateBase === 0 ? 1 : 0;
  const cells = tableCells(object, ctx).map(cell => {
    const ids = visibleSourceIds([cell.sourceId], ctx);
    const pictures = [...ids].map(id => ctx.objects.get(id)!).filter(item => visualOnly(item, ctx));
    const rawParts = cellRawParts?.get(cell.sourceId) ?? segments(cell, ctx, new Set());
    const rawText = rawParts.filter(part => !part.generated || part.text === '\n').map(part => part.text).join('');
    return {
      text: rawText, rawText, sourceObject: cell.sourceId,
      ...(typeof cell.attributes.backgroundColor === 'string' && { backgroundColor: cell.attributes.backgroundColor }),
      start_row_offset_idx: Number(cell.attributes.row) + offset - 1,
      start_col_offset_idx: Number(cell.attributes.column ?? cell.attributes.col) + offset - 1,
      row_span: Number(cell.attributes.rowSpan ?? 1), col_span: Number(cell.attributes.columnSpan ?? cell.attributes.colSpan ?? 1),
      visualOnly: pictures.length > 0 && !rawText.trim(),
      imageSources: pictures.map(item => ({ sourceObject: item.sourceId, route: item.route })),
      latexEscaping: 'raw',
      ...([...ids].find(id => ctx.objects.get(id)!.kind === 'equation') ? { formulaSource: [...ids].find(id => ctx.objects.get(id)!.kind === 'equation'), associationConfidence: 'source-cell-containment' } : {}),
    };
  });
  return {
    self_ref: object.route, sourceObject: object.sourceId,
    visualOnly: cells.some(cell => cell.visualOnly) && cells.every(cell => !cell.rawText.trim()),
    imageCells: cells.filter(cell => cell.imageSources.length).map(cell => ({ row: cell.start_row_offset_idx, column: cell.start_col_offset_idx, sourceObject: cell.sourceObject, imageSources: cell.imageSources })),
    data: { table_cells: cells }, ...(ctx.tableContracts.has(object.sourceId) ? { projection: ctx.tableContracts.get(object.sourceId) } : {}),
  };
}

export function wordTableEvidence(object: WordObject, ctx: Context): TableIR {
  return buildTableEvidence(object, ctx);
}

export function projectWordTable(object: WordObject, ctx: Context, stack = new Set<string>()): WordProjectedTable {
  if (stack.has(object.sourceId) || stack.size >= 128) fail('Word table traversal is cyclic or too deep.');
  const next = new Set(stack).add(object.sourceId);
  const rawCells = tableCells(object, ctx);
  const offset = object.attributes.coordinateBase === 0 ? 1 : 0;
  const unsupportedChild = hasUnsupportedTableChild(object, ctx);
  const rawPartsByCell = new Map<string, Segment[]>();
  const cells: WordProjectedTableCell[] = [];
  let columns = 0;
  let validGrid = rawCells.length > 0;
  let hasMerges = false;
  let hasNestedTable = false;
  let ambiguousMerge = false;
  let signs = false;
  for (const cell of rawCells) {
    const parts = segments(cell, ctx, next);
    rawPartsByCell.set(cell.sourceId, parts);
    signs ||= parts.some(part => part.pictureSign);
  }
  if (signs) placeTableSigns(object, rawCells, rawPartsByCell, (parts, sign) => floatingSign(parts, sign, ctx));
  for (const cell of rawCells) {
    const attr = cell.attributes;
    const row = Number(attr.row) + offset;
    const col = Number(attr.column ?? attr.col) + offset;
    const rowSpan = Number(attr.rowSpan ?? 1);
    const colSpan = Number(attr.columnSpan ?? attr.colSpan ?? 1);
    const continuation = isMergeContinuation(attr);
    const rawParts = rawPartsByCell.get(cell.sourceId)!;
    const parts = ctx.portable ? scriptSegments(rawParts) : scriptSegments(escapeWordSourceSegments(rawParts), ctx.width);
    const nested = parts.some(part => !!part.tableBlock);
    const hasText = rawParts.some(part => !!part.tableBlock || part.text.length > 0);
    if (![row, col, rowSpan, colSpan].every(integer)) validGrid = false;
    else columns = Math.max(columns, col + colSpan - 1);
    if (rowSpan > 1 || colSpan > 1 || attr.merge) hasMerges = true;
    if (nested) hasNestedTable = true;
    if (continuation && hasText) ambiguousMerge = true;
    cells.push({ object: cell, row, col, rowSpan, colSpan, continuation, parts, hasNestedTable: nested, hasText });
  }
  const cellById = new Map(cells.map(cell => [cell.object.sourceId, cell]));
  const entries: WordProjectedTableEntry[] = [];
  const walkEntries = (item: WordObject) => {
    for (const id of item.childIds) {
      const child = ctx.objects.get(id)!;
      if (child.kind === 'row') { walkEntries(child); continue; }
      if (child.kind === 'cell') {
        const projected = cellById.get(child.sourceId);
        if (projected) entries.push({ kind: 'cell', cell: projected });
        continue;
      }
      entries.push({
        kind: 'unsupported',
        warning: marker(object, ctx, 'table grid structure is unsupported; ordered source cells follow'),
        blocks: projectWordBlocks([child.sourceId], ctx, next),
      });
    }
  };
  walkEntries(object);
  const evidence = buildTableEvidence(object, ctx, rawPartsByCell);
  return { object, cells, entries, evidence, unsupportedChild, ambiguousMerge, hasMerges, hasNestedTable, validGrid, columns, stack: [...next] };
}

function classifyListMarker(object: WordObject, parts: Segment[], numbering: Record<string, unknown>): WordListMarker {
  if (numbering.status === 'unresolved') {
    const unresolvedSegments = parts.filter(part => part.ids.at(-1) === object.sourceId && part.generated && part.structural !== 'list'
      && (part.resourceLink?.kind === 'unresolved' || part.text === '[list number unresolved]'));
    return { kind: 'unresolved', segments: unresolvedSegments };
  }
  const resolved = typeof object.attributes.resolvedMarker === 'string' ? object.attributes.resolvedMarker : '';
  if (resolved) return { kind: 'resolved', text: resolved };
  if (numbering.status === 'resolved') return { kind: 'empty' };
  return { kind: 'fallback-bullet' };
}

export function projectWordBlocks(ids: string[], ctx: Context, stack = new Set<string>()): WordProjectedBlock[] {
  const blocks: WordProjectedBlock[] = [];
  for (const id of ids) projectObjectInto(ctx.objects.get(id)!, ctx, blocks, stack);
  return blocks;
}

function projectObjectInto(object: WordObject, ctx: Context, out: WordProjectedBlock[], stack: Set<string>) {
  if (stack.has(object.sourceId) || stack.size >= 128) fail('Word source traversal is cyclic or too deep.');
  if (object.sourceId === ctx.fieldScope) {
    out.push({ kind: 'field-scope', object, paragraphs: scopedFieldParts(object, ctx, stack) });
    return;
  }
  if (excluded(object) && !ctx.options.review) {
    const parts = segments(object, ctx, stack);
    if (parts.length) out.push({ kind: 'inline', object, parts });
    return;
  }
  if (object.kind === 'table') {
    out.push({ kind: 'table', object, table: projectWordTable(object, ctx, stack) });
    return;
  }
  if (object.kind === 'paragraph') {
    const parts = segments(object, ctx, stack);
    const { heading: sourceHeading, numbering, level } = paragraphSemantics(object);
    const heading = hasHeading(parts, object) ? sourceHeading : undefined;
    if (heading) {
      out.push({ kind: 'heading', object, level: heading, parts });
      return;
    }
    if (numbering) {
      const numFmt = typeof numbering.numFmt === 'string' ? numbering.numFmt : undefined;
      const ordered = numFmt !== 'bullet';
      const tag = ordered ? 'ol' : 'ul';
      const counters = record(numbering.numberingState) ? numbering.numberingState : {};
      const startValue = Number(counters[String(level)]);
      const start = ordered && integer(startValue) ? startValue : undefined;
      const listKey = `${numbering.numId ?? ''}:${level}:${tag}`;
      const listMarker = classifyListMarker(object, parts, numbering);
      out.push({
        kind: 'list-item', object, listKey, ordered, ...(start !== undefined ? { start } : {}),
        level, ...(numFmt !== undefined ? { numFmt } : {}),
        ...(typeof numbering.status === 'string' ? { numberingStatus: numbering.status } : {}),
        marker: listMarker, parts,
      });
      return;
    }
    out.push({ kind: 'paragraph', object, parts });
    return;
  }
  if (object.childIds.length === 0 || nontext.has(object.kind) || reading(object, ctx)) {
    out.push({ kind: 'inline', object, parts: segments(object, ctx, stack) });
    return;
  }
  const next = new Set(stack).add(object.sourceId);
  const first = out.length;
  for (const childId of object.childIds) projectObjectInto(ctx.objects.get(childId)!, ctx, out, next);
  if (object.kind === 'content-control') contentsRows(out, first, ctx);
}

export function projectWordDocument(ids: string[], ctx: Context): WordProjectedDocument {
  const groups: WordProjectedGroup[] = [];
  const blocks: WordProjectedBlock[] = [];
  for (const id of ids) {
    const groupBlocks: WordProjectedBlock[] = [];
    projectObjectInto(ctx.objects.get(id)!, ctx, groupBlocks, new Set());
    groups.push({ id, blocks: groupBlocks });
    blocks.push(...groupBlocks);
  }
  const occurrences = [...ctx.resourceMarkers.entries()].map(([key, segment]) => ({ key, segment }));
  return { groups, blocks, occurrences };
}
