import { BinaryBody, type StreamRange } from './doc-binary-body.js';
import { BinaryLists } from './doc-binary-lists.js';
import { BinaryStories, type StoryRange } from './doc-binary-stories.js';
import { BinaryDrawings } from './doc-binary-drawings.js';
import { BinaryImages, imageFailure } from './doc-binary-images.js';
import { BinaryFormatting, type DocFormatRun } from './doc-binary-formatting.js';
import { arrangeBinaryTables, type DocParagraph } from './doc-binary-tables.js';
import { DocArtifactBudgetError } from './doc-binary-artifacts.js';
import type { OriginalDocInventory } from './doc-binary-inventory.js';
import { decodeDocCompressedByte, DocBinaryTextError, type DocTextPieces } from './doc-binary-pieces.js';
import { DOC_ARTIFACT_LIMIT, type DocBinaryConfig, type OriginalDocSource } from './doc-binary-source.js';
import { createDocBinarySymbolResolver, type DocBinarySymbolResolver } from './doc-binary-symbols.js';
import { publishDocFieldPicture } from './doc-field-picture.js';
import type { DocFieldEntry, DocFieldEquation } from './doc-fields-types.js';
import { DocumentError, memoryFailure } from '../errors.js';
import { isPuaCode, symbolMarker } from '../font/symbol-maps.js';
import { CachedWordPictureError } from '../word/word-cached-picture.js';
import type { WordGraph, WordObject } from '../word/word-types.js';

interface TextUnit { cp: number; code: number; compressed: boolean; range: StreamRange }

const hex = (value: number, length: number) => value.toString(16).toUpperCase().padStart(length, '0');

function admittedFields(entries: readonly DocFieldEntry[], sha256: string) {
  const mappedResults = new Map<number, DocFieldEntry | null>(), mappedEq = new Map<number, DocFieldEntry | null>();
  for (const field of entries) {
    if (field.originalSha256 !== sha256 || field.mappingStatus !== 'mapped'
      || (field.currentViewAdmission !== 'accepted' && field.currentViewAdmission !== 'excluded')) continue;
    const span = field.cachedResultCpRange;
    if (Array.isArray(span) && span.length === 2 && span[1] === span[0] + 1 && field.separatorCp === span[0] - 1 && field.endCp === span[1]) {
      mappedResults.set(span[0], mappedResults.has(span[0]) ? null : field);
    }
    if (field.sourceKind === 'eq-instruction' && field.fieldType === 49 && field.depth === 0 && field.separatorCp === null
      && Number.isInteger(field.beginCp) && Number.isInteger(field.endCp)) {
      mappedEq.set(field.beginCp, mappedEq.has(field.beginCp) ? null : field);
    }
  }
  return { mappedResults, mappedEq };
}

function* textUnits(body: BinaryBody, parsed: DocTextPieces, range: StoryRange, formatting: BinaryFormatting): Generator<TextUnit> {
  const { document } = body.source;
  if (range.start >= range.end) return;
  for (let i = formatting.structures.piece(range.start).index; i < parsed.pieces.length; i++) {
    const piece = parsed.pieces[i]!;
    const end = Math.min(piece.cpEnd, range.end), start = Math.max(piece.cpStart, range.start);
    if (start >= end) break;
    const begin = piece.offset + (start - piece.cpStart) * piece.width;
    if (piece.compressed && document.subarray(begin, begin + end - start).some(byte => byte >= 128 && decodeDocCompressedByte(byte) === undefined)) {
      body.issue('DOC_COMPRESSED_ENCODING_UNVERIFIED',
        'Unassigned compressed text bytes in 0x80-0x9F retain visible byte markers; no character mapping is defined by MS-DOC FcCompressed.',
        undefined, { pieceIndex: piece.index, offset: piece.offset });
    }
    for (let cp = start, offset = begin; cp < end; cp++, offset += piece.width) {
      const code = piece.compressed ? document[offset]! : document.readUInt16LE(offset);
      yield { cp, code, compressed: piece.compressed, range: { pieceIndex: piece.index, offset, byteLength: piece.width } };
    }
  }
}

function addInstructionEquation(body: BinaryBody, parent: WordObject, field: DocFieldEntry) {
  const equation = field.equation, hidden = field.currentViewAdmission === 'excluded';
  const complete = Boolean(equation?.text && equation.status === 'ready' && equation.sourceCoverage === 'accounted' && !equation.diagnostics?.length);
  const marker = body.object('field', undefined, [], field.beginCp, field.endCp! + 1, parent, { excluded: hidden, partial: !complete });
  marker.locator.originalField = field.locator;
  Object.assign(marker.attributes, { originalField: field, embeddedMath: [equation ?? {}], fieldType: 'EQ', fieldClass: 'math',
    instruction: field.instruction ?? '', resultStatus: 'missing' });
  if (complete && !hidden) body.reading(marker, 'latex', equation!.text!, false, equation!.provenance);
  else if (!hidden) body.issue('EQ_FIELD_PARTIAL', 'Original EQ instruction has no complete static interpretation; its source position and evidence are retained.', marker);
}

function addResultEquation(body: BinaryBody, parent: WordObject, unit: TextUnit, field: DocFieldEntry, equation: DocFieldEquation, text: string) {
  const partial = Boolean(equation.diagnostics?.length || equation.status === 'partial' || equation.sourceCoverage === 'partial');
  const marker = body.object('equation', undefined, [unit.range], unit.cp, unit.cp + 1, parent, { partial });
  Object.assign(marker.attributes, { originalField: field, embeddedMath: [equation] });
  body.reading(marker, 'latex', text, partial, equation.provenance);
  if (partial) body.issue('DOC_FIELD_MATH_PARTIAL', 'The original field equation is only partially decoded; its source identity and diagnostics are retained.', marker);
}

async function addResultPicture(body: BinaryBody, parent: WordObject, unit: TextUnit, field: DocFieldEntry,
  config: DocBinaryConfig) {
  const marker = body.object('picture', undefined, [unit.range], unit.cp, unit.cp + 1, parent);
  marker.attributes.originalField = field;
  try {
    await publishDocFieldPicture(body.graph, marker, field, config);
    body.issue('DRAWING_LAYOUT_NOT_RECONSTRUCTED',
      'The saved preview retains cached pixels and the OfficeArt source crop. Drawing effects and page placement remain in the source evidence.', marker, {}, false);
  } catch (error) {
    const exhausted = memoryFailure(error);
    if (exhausted) throw exhausted;
    if (error instanceof DocArtifactBudgetError || error instanceof DocumentError && error.code === 'DOCUMENT_WORKER_PROTOCOL'
      || !(error instanceof CachedWordPictureError || error instanceof DocumentError)) throw error;
    marker.attributes.disposition = 'unresolved';
    body.issue('DOC_FIELD_PICTURE_UNAVAILABLE', 'Verified original cached picture could not be published as source pixels.', marker,
      { errorType: error.code === 'DOCUMENT_TOO_LARGE' || error.code === 'DOCUMENT_BACKEND_UNAVAILABLE' ? 'DocumentError' : 'ValueError',
        failureCode: error.code ?? null, ...(error.code === 'DOCUMENT_BACKEND_UNAVAILABLE' && {
          failureReason: error instanceof CachedWordPictureError ? error.detail : error.reason, retryable: true,
        }) });
  }
}

interface ReadingContext {
  body: BinaryBody;
  parsed: DocTextPieces;
  fields: ReturnType<typeof admittedFields>;
  config: DocBinaryConfig;
  formatting: BinaryFormatting;
  images: BinaryImages;
  drawings: BinaryDrawings;
  stories: BinaryStories;
  lists: BinaryLists;
  symbols?: DocBinarySymbolResolver | null;
}

async function readStory(context: ReadingContext, story: StoryRange): Promise<void> {
  const { body, parsed, formatting, config, images, drawings, stories } = context;
  const paragraphs: DocParagraph[] = [];
  const spans: { object: WordObject; run: DocFormatRun }[] = [];
  let active: DocFormatRun | undefined;
  let paragraph = body.object('paragraph', undefined, [], story.start, story.start);
  let buffered: string[] = [], ranges: StreamRange[] = [], groupStart = 0, groupEnd = 0, groupExcluded = false, groupPartial = false;
  let symbolFacts: Record<string, unknown>[] = [];
  const fields: boolean[] = [], { mappedResults, mappedEq } = context.fields;
  const unmappedSymbols = new Set<string>();
  const getSymbols = () => {
    if (context.symbols === undefined) {
      context.symbols = createDocBinarySymbolResolver(body.source.document, body.source.table, parsed, config) ?? null;
    }
    return context.symbols;
  };

  function flush() {
    if (buffered.length) {
      const object = body.object('text', buffered.join(''), ranges, groupStart, groupEnd, paragraph,
        { excluded: groupExcluded, partial: groupPartial, symbols: symbolFacts });
      if (active && !groupExcluded) spans.push({ object, run: active });
      buffered = [];
      ranges = [];
      symbolFacts = [];
    }
  }

  function finishParagraph(end: number, mark?: number) {
    flush();
    paragraph.locator.cpEnd = end;
    const format = mark === 7 || mark === 13 ? formatting.paragraph(end - 1, mark) : undefined;
    if (format) {
      paragraph.locator.papx = format.offset;
      if (!format.row && format.ilfo) context.lists.attach(paragraph, format);
      if (format.outlineLvl !== undefined) paragraph.attributes.outlineLvl = format.outlineLvl;
      if (format.istd) paragraph.attributes.styleIndex = format.istd;
    }
    for (const { object, run } of spans) {
      const style = formatting.text(run, format?.character ?? {});
      if (Object.keys(style).length) object.attributes.style = style;
      if (style.deletedRevision || style.insertedRevision) object.attributes.revision = style.deletedRevision ? 'del' : 'ins';
      if (style.hidden || style.webHidden || style.specVanish || style.deletedRevision || style.fieldHidden) {
        object.attributes.disposition = 'excluded';
        object.attributes.excludedFromDefault = true;
        if (style.fieldHidden) object.attributes.hidden = true;
      }
      if (run.offset !== undefined) object.locator.firstChpx = run.offset;
    }
    spans.length = 0;
    paragraphs.push({ object: paragraph, format, mark });
  }

  function add(value: string, cp: number, width: number, sourceRanges: StreamRange[], excluded: boolean, uncertain = false,
    symbol?: Record<string, unknown>) {
    const { offset, byteLength, pieceIndex } = sourceRanges[0]!;
    const run = formatting.character(cp, offset, byteLength, pieceIndex);
    if (groupExcluded !== excluded || !excluded && active?.signature !== run.signature || buffered.length >= 2048) flush();
    if (!buffered.length) active = run;
    if (!buffered.length) {
      groupStart = cp;
      groupExcluded = excluded;
      groupPartial = false;
    }
    groupEnd = cp + width;
    groupPartial ||= uncertain;
    buffered.push(value);
    if (symbol) symbolFacts.push({ cp, width, ...symbol });
    for (const span of sourceRanges) {
      const last = ranges.at(-1);
      if (last && span.pieceIndex === last.pieceIndex && span.offset === last.offset + last.byteLength) last.byteLength += span.byteLength;
      else ranges.push({ ...span });
    }
  }

  function utf16Invalid(unit: TextUnit, excluded: boolean) {
    add(`[DOC unpaired UTF-16 0x${hex(unit.code, 4)}]`, unit.cp, 1, [unit.range], excluded, true);
    body.issue('DOC_UTF16_INVALID', 'Unpaired UTF-16 code unit remains visible.', undefined, { offset: unit.range.offset });
  }

  let pending: { unit: TextUnit; excluded: boolean } | undefined;
  for (const unit of textUnits(body, parsed, story, formatting)) {
    const { cp, code, compressed, range } = unit, excluded = fields.includes(false);
    if (pending) {
      const old = pending;
      pending = undefined;
      if (!compressed && code >= 0xdc00 && code <= 0xdfff) {
        const scalar = String.fromCharCode(old.unit.code, code);
        const point = scalar.codePointAt(0)!;
        const unresolved = isPuaCode(point);
        add(unresolved ? symbolMarker(point) : scalar, old.unit.cp, 2, [old.unit.range, range], old.excluded, unresolved,
          unresolved ? { sourceCode: point, kind: 'unmapped' } : undefined);
        continue;
      }
      utf16Invalid(old.unit, old.excluded);
    }
    if (!compressed && code >= 0xd800 && code <= 0xdbff) {
      pending = { unit, excluded };
      continue;
    }
    if (code === 0x13 || code === 0x14 || code === 0x15) {
      flush();
      if (code === 0x13) {
        const field = !fields.length && mappedEq.get(cp);
        if (field) addInstructionEquation(body, paragraph, field);
        if (fields.length >= 256) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Binary Word field nesting exceeds its budget.');
        fields.push(false);
      } else if (fields.length && (code === 0x15 || !fields.at(-1))) {
        if (code === 0x14) fields[fields.length - 1] = true;
        else fields.pop();
      } else {
        const marker = body.object('unresolved', `[DOC orphan field control 0x${hex(code, 2)}]`, [range], cp, cp + 1, paragraph, { partial: true });
        body.issue('DOC_FIELD_CONTROL_INVALID', 'Malformed field control remains visible; no instruction was evaluated.', marker);
      }
      body.object('text', `\\u${hex(code, 4)}`, [range], cp, cp + 1, paragraph, { excluded: true });
    } else if ((code === 13 || code === 7 || code === 12 || code === 14) && !excluded) {
      if (code === 12 || code === 14) paragraph.attributes.breakAfter = code === 12 ? 'page' : 'column';
      finishParagraph(cp + 1, code);
      if (cp + 1 < story.end) paragraph = body.object('paragraph', undefined, [], cp + 1, cp + 1);
    } else if ((code === 2 || code === 5) && !excluded) {
      flush();
      if (['footnote', 'endnote', 'comment'].includes(story.story.kind)) {
        if (cp !== story.start && story.story.attributes?.noteId) {
          add(String(story.story.attributes.noteId), cp, 1, [range], false);
        }
        continue;
      }
      const target = stories.notes.get(cp);
      const note = body.object('note', undefined, [range], cp, cp + 1, paragraph);
      if (target) {
        Object.assign(note.attributes, { storyRef: target.id, noteId: target.attributes?.noteId });
        target.attributes!.anchorId = note.sourceId;
      } else body.issue('DOC_NOTE_UNMAPPED', 'Source note reference could not be associated with its text.', note);
    } else if ((code === 1 || code === 8) && !excluded) {
      flush();
      const field = code === 1 ? mappedResults.get(cp) : undefined;
      const equation = field?.equation;
      if (field?.currentViewAdmission === 'excluded') {
        const marker = body.object('object', undefined, [range], cp, cp + 1, paragraph, { excluded: true });
        marker.attributes.originalField = field;
      } else if (field?.sourceKind === 'cached-picture') {
        await addResultPicture(body, paragraph, unit, field, config);
      } else if (field && equation?.text && equation.status !== 'unavailable') {
        addResultEquation(body, paragraph, unit, field, equation, equation.text);
      } else {
        const run = formatting.character(cp, range.offset, range.byteLength, range.pieceIndex);
        if (code === 8) {
          const items = await drawings.add(paragraph, cp, range, run);
          if (items?.length) {
            for (const object of items) spans.push({ object, run });
            continue;
          }
        }
        const marker = body.object('picture', undefined, [range], cp, cp + 1, paragraph, { partial: true });
        if (field) marker.attributes.originalField = field;
        spans.push({ object: marker, run });
        let reason: string | undefined;
        try {
          const blip = code === 1 && images.inline(run);
          reason = blip ? await images.save(marker, blip) : 'source-unavailable';
        } catch (error) { reason = imageFailure(error); }
        if (reason) body.issue('DOC_INLINE_OBJECT_UNMAPPED',
          'Embedded object has no verified preview. Its source position is retained.', marker, { reason });
      }
    } else if ((code === 30 || code === 31) && !excluded) {
      add(code === 30 ? '\u2011' : '\u00ad', cp, 1, [range], false);
    } else if (!compressed && code >= 0xdc00 && code <= 0xdfff) {
      utf16Invalid(unit, excluded);
    } else if (compressed && code >= 128) {
      const mapped = decodeDocCompressedByte(code);
      if (mapped !== undefined) add(String.fromCharCode(mapped), cp, 1, [range], excluded);
      else add(`[DOC byte 0x${hex(code, 2)}]`, cp, 1, [range], excluded, true);
    } else if (code === 0x28) {
      const resolved = getSymbols()?.resolvePlaceholder(cp, range.offset, range.byteLength);
      if (resolved?.kind === 'decoded') {
        add(resolved.text, cp, 1, [range], excluded, false, { sourceCode: code, ...resolved });
      } else if (resolved?.kind === 'unmapped') {
        add(resolved.marker, cp, 1, [range], excluded, true, { sourceCode: code, ...resolved });
        const key = `${resolved.font}\0${resolved.charCode}`;
        if (!unmappedSymbols.has(key) && unmappedSymbols.size < 64) {
          unmappedSymbols.add(key);
          body.issue('DOC_BINARY_SYMBOL_UNMAPPED',
            `Binary DOC symbol ${resolved.font} U+${resolved.charCode} has no verified Unicode mapping and retains a visible marker.`,
            undefined, { font: resolved.font, charCode: resolved.charCode, cp });
        }
      } else {
        add('(', cp, 1, [range], excluded);
      }
    } else if (!compressed && isPuaCode(code)) {
      const resolved = getSymbols()?.resolvePua(cp, range.offset, range.byteLength, code);
      if (resolved?.kind === 'decoded') {
        add(resolved.text, cp, 1, [range], excluded, false, { sourceCode: code, ...resolved });
      } else {
        add(symbolMarker(code), cp, 1, [range], excluded, true, { sourceCode: code, kind: 'unmapped', ...resolved });
      }
    } else if (code >= 9 && code <= 12) {
      add(code === 9 ? '\t' : '\n', cp, 1, [range], excluded);
    } else if (code < 32 || (code >= 0x7f && code <= 0x9f)) {
      add(`[DOC control 0x${hex(code, 2)}]`, cp, 1, [range], excluded, true);
    } else {
      add(String.fromCharCode(code), cp, 1, [range], excluded);
    }
  }
  if (pending) utf16Invalid(pending.unit, pending.excluded);
  flush();
  if (paragraphs.at(-1)?.object !== paragraph) finishParagraph(story.end);
  if (fields.length) {
    const marker = body.object('unresolved', '[DOC unterminated field; instruction withheld]', [], story.end, story.end, paragraph,
      { partial: true, generated: true });
    body.issue('DOC_FIELD_CONTROL_INVALID', 'Unterminated field instructions remain excluded; saved results are not evaluated.', marker);
  }
  arrangeBinaryTables(body, paragraphs);
}

export async function scanBinaryDoc(source: OriginalDocSource, parsed: DocTextPieces | DocBinaryTextError | DocumentError,
  legacy: OriginalDocInventory, config: DocBinaryConfig, parts = new Map<string, Buffer>()): Promise<WordGraph> {
  if (source.document.length < 12) throw new DocumentError('DOCUMENT_CORRUPT', 'Original DOC FIB is truncated.');
  if (source.encrypted) throw new DocumentError('DOCUMENT_ENCRYPTED', 'Encrypted binary Word text is unavailable.');
  if (parsed instanceof DocumentError) throw parsed;
  const body = new BinaryBody(source, legacy, config.maxWordObjects ?? 200_000, config.maxArtifactBytes ?? DOC_ARTIFACT_LIMIT);
  for (const warning of source.file.warnings) body.issue('DOC_CFB_RECOVERY', warning);
  if (parsed instanceof DocBinaryTextError) {
    const marker = body.object('unresolved', '[DOC binary text unavailable: ' + parsed.message + ']', [], 0, 0, undefined,
      { partial: true, generated: true });
    body.issue('DOC_BINARY_TEXT_UNAVAILABLE', parsed.message, marker, { offset: parsed.offset,
      stream: parsed.stream === 'Table' ? source.tableName : parsed.stream });
  } else {
    const { pieces, ...structure } = parsed;
    body.graph.source!.binaryText = structure;
    Object.assign(body.graph.inventory as object, { textPieces: pieces });
    const formatting = new BinaryFormatting(source, parsed, config);
    const stories = new BinaryStories(parsed, formatting);
    const images = new BinaryImages(source, body.graph, parts, config);
    const drawings = new BinaryDrawings(body, formatting, images, stories);
    const context = { body, parsed, formatting, config, images, stories, drawings, lists: new BinaryLists(formatting, source.table),
      fields: admittedFields(legacy.fieldEvidence.entries, source.sha256) };
    await readStory(context, { story: body.story, start: 0, end: parsed.mainChars });
    for (const story of stories.extra) {
      body.startStory(story.story);
      await readStory(context, story);
    }
    drawings.reconcile();
    if (stories.missing.size) body.issue('DOC_BINARY_OTHER_STORIES',
      'Some story boundaries could not be verified.', undefined, { missing: [...stories.missing] });
    if (formatting.issues.size) body.issue('DOC_FORMATTING_PARTIAL', 'Some source formatting runs could not be verified.',
      undefined, { diagnostics: Object.fromEntries(formatting.issues) });
  }
  return body.finish();
}
