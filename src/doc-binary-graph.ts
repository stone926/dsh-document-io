import { createHash } from 'node:crypto';
import { DocArtifactBudgetError } from './doc-binary-artifacts.js';
import type { OriginalDocInventory } from './doc-binary-inventory.js';
import { DocBinaryTextError, type DocTextPieces } from './doc-binary-pieces.js';
import { DOC_ARTIFACT_LIMIT, type DocBinaryConfig, type OriginalDocSource } from './doc-binary-source.js';
import { createDocBinarySymbolResolver, type DocBinarySymbolResolver } from './doc-binary-symbols.js';
import { publishDocFieldPicture } from './doc-field-picture.js';
import type { DocFieldEntry, DocFieldEquation } from './doc-fields-types.js';
import { DocumentError, memoryFailure } from './errors.js';
import { isPuaCode, symbolMarker } from './symbol-maps.js';
import { CachedWordPictureError } from './word-cached-picture.js';
import type { WordGraph, WordObject, WordRepresentation, WordStory } from './word-types.js';

interface StreamRange { pieceIndex: number; offset: number; byteLength: number }
interface TextUnit { cp: number; code: number; compressed: boolean; range: StreamRange }

const hex = (value: number, length: number) => value.toString(16).toUpperCase().padStart(length, '0');

const DOC_COMPRESSED_CP1252 = new Map<number, number>([
  [0x82, 0x201a], [0x83, 0x0192], [0x84, 0x201e], [0x85, 0x2026], [0x86, 0x2020], [0x87, 0x2021],
  [0x88, 0x02c6], [0x89, 0x2030], [0x8a, 0x0160], [0x8b, 0x2039], [0x8c, 0x0152],
  [0x91, 0x2018], [0x92, 0x2019], [0x93, 0x201c], [0x94, 0x201d], [0x95, 0x2022], [0x96, 0x2013],
  [0x97, 0x2014], [0x98, 0x02dc], [0x99, 0x2122], [0x9a, 0x0161], [0x9b, 0x203a], [0x9c, 0x0153],
  [0x9f, 0x0178],
]);

export function decodeDocCompressedByte(byte: number): number | undefined {
  if (byte < 0x80 || byte >= 0xa0) return byte;
  return DOC_COMPRESSED_CP1252.get(byte);
}

class BinaryBody {
  private readonly counts = new Map<string, number>();
  private diagnosticBytes = 0;
  readonly story: WordStory = { id: 'binary-body', kind: 'body', route: 'body', rootIds: [], attributes: { origin: 'original-binary' } };
  readonly graph: WordGraph;

  constructor(readonly source: OriginalDocSource, legacy: OriginalDocInventory, private readonly maxObjects: number,
    private readonly maxArtifactBytes: number) {
    const { sha256 } = source;
    const parts = legacy.streams.map(stream => ({ name: stream.path, bytes: stream.bytes, parseStatus: 'inventoried',
      disposition: 'binary-evidence', referencedBy: [], storyIds: [] }));
    this.graph = { schemaVersion: 'word-graph-v1', source: { format: 'doc', originalFormat: 'doc', origin: 'original-binary',
      sha256, originalSha256: sha256, mainPart: 'WordDocument' }, stories: [this.story], objects: [], representations: [], issues: [],
      inventory: { parts, relationships: [], branches: [], complete: true }, coverage: {}, legacy };
  }

  issue(code: string, message: string, object?: WordObject, details: Record<string, unknown> = {}, knownLoss = true): void {
    this.diagnosticBytes += Buffer.byteLength(code) + Buffer.byteLength(message);
    if (this.diagnosticBytes > this.maxArtifactBytes) {
      throw new DocArtifactBudgetError('Word diagnostics exceed the graph artifact budget.');
    }
    const id = `binary-issue-${this.graph.issues.length + 1}`;
    this.graph.issues.push({ id, code, severity: 'warning', message, scope: object ? 'object' : 'package', knownLoss, details,
      ...(object && { sourceId: object.sourceId, source: object.locator }) });
    object?.issueIds.push(id);
  }

  object(kind: string, text: string | undefined, ranges: StreamRange[], cpStart: number, cpEnd: number,
    parent?: WordObject, { excluded = false, partial = false, generated = false } = {}): WordObject {
    if (this.graph.objects.length >= this.maxObjects) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Binary Word graph exceeds its object budget.');
    const { sha256 } = this.source;
    const ordinal = (this.counts.get(kind) ?? 0) + 1;
    this.counts.set(kind, ordinal);
    const plural = kind === 'unresolved' ? kind : kind === 'picture' ? 'figures' : kind + 's';
    const route = `binary/body/${plural}/${ordinal}`;
    const locator = generated ? { kind: 'generated-diagnostic', origin: 'original-binary', sourceSha256: sha256 }
      : { kind: 'doc-binary', origin: 'original-binary', stream: 'WordDocument', cpStart, cpEnd, ranges, precision: 'stream-byte-range' };
    const sourceId = 'bin-src-' + createHash('sha256').update([sha256, route, cpStart, cpEnd].join('\0')).digest('hex').slice(0, 24);
    const attributes = { disposition: excluded ? 'excluded' : partial || generated ? 'unresolved' : 'represented', binaryTextOnly: true,
      ...(generated && { generatedDiagnostic: true }), ...(excluded && { excludedFromDefault: true, fieldInstruction: true }),
      ...(text !== undefined && { text }) };
    const item: WordObject = { sourceId, kind, storyId: this.story.id, parentId: parent?.sourceId ?? null, route,
      locator, childIds: [], representationIds: [], issueIds: [], attributes };
    this.graph.objects.push(item);
    (parent?.childIds ?? this.story.rootIds).push(sourceId);
    if (text !== undefined) {
      this.reading(item, 'text', text, partial || generated, { backend: 'ms-doc-live-text-pieces', activation: 'none', fields: 'saved-results-only' });
    }
    return item;
  }

  reading(object: WordObject, kind: string, text: string, partial: boolean, provenance: Record<string, unknown>): void {
    const id = `binary-rep-${this.graph.representations.length + 1}`, { sourceId } = object;
    const representation: WordRepresentation = { id, sourceId, ownerId: sourceId, kind, role: 'reading', text,
      status: 'ready', execution: 'ready', admission: 'accepted', correctness: 'not-independently-verified',
      sourceCoverage: partial ? 'partial' : 'accounted', provenance };
    object.representationIds.push(id);
    this.graph.representations.push(representation);
  }

  finish(): WordGraph {
    const dispositions: Record<string, number> = {};
    for (const item of this.graph.objects) {
      const key = String(item.attributes.disposition);
      dispositions[key] = (dispositions[key] ?? 0) + 1;
    }
    this.graph.coverage = { status: 'partial-binary-reading', sourceCoverage: 'partial', semanticFidelity: 'not-proven',
      responsibilityCount: this.graph.objects.length, dispositions, binaryTextOnly: true };
    return this.graph;
  }
}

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

function* textUnits(body: BinaryBody, parsed: DocTextPieces): Generator<TextUnit> {
  const { document } = body.source;
  for (const piece of parsed.pieces) {
    const end = Math.min(piece.cpEnd, parsed.mainChars);
    if (piece.cpStart >= end) break;
    if (piece.compressed && document.subarray(piece.offset, piece.offset + end - piece.cpStart).some(byte => byte >= 128 && decodeDocCompressedByte(byte) === undefined)) {
      body.issue('DOC_COMPRESSED_ENCODING_UNVERIFIED',
        'Unassigned compressed text bytes in 0x80-0x9F retain visible byte markers; no character mapping is defined by MS-DOC FcCompressed.',
        undefined, { pieceIndex: piece.index, offset: piece.offset });
    }
    for (let cp = piece.cpStart, offset = piece.offset; cp < end; cp++, offset += piece.width) {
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
  const marker = body.object('object', undefined, [unit.range], unit.cp, unit.cp + 1, parent, { partial });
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

async function readBody(body: BinaryBody, parsed: DocTextPieces, entries: readonly DocFieldEntry[],
  config: DocBinaryConfig): Promise<void> {
  let paragraph = body.object('paragraph', undefined, [], 0, 0);
  let buffered: string[] = [], ranges: StreamRange[] = [], groupStart = 0, groupEnd = 0, groupExcluded = false, groupPartial = false;
  const fields: boolean[] = [], { mappedResults, mappedEq } = admittedFields(entries, body.source.sha256);
  let symbolsChecked = false;
  let symbols: DocBinarySymbolResolver | undefined;
  const unmappedSymbols = new Set<string>();
  const getSymbols = () => {
    if (!symbolsChecked) {
      symbolsChecked = true;
      symbols = createDocBinarySymbolResolver(body.source.document, body.source.table, parsed, config);
    }
    return symbols;
  };

  function flush() {
    if (buffered.length) {
      body.object('text', buffered.join(''), ranges, groupStart, groupEnd, paragraph, { excluded: groupExcluded, partial: groupPartial });
      buffered = [];
      ranges = [];
    }
  }

  function add(value: string, cp: number, width: number, sourceRanges: StreamRange[], excluded: boolean, uncertain = false) {
    if (groupExcluded !== excluded || buffered.length >= 2048) flush();
    if (!buffered.length) {
      groupStart = cp;
      groupExcluded = excluded;
      groupPartial = false;
    }
    groupEnd = cp + width;
    groupPartial ||= uncertain;
    buffered.push(value);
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
  for (const unit of textUnits(body, parsed)) {
    const { cp, code, compressed, range } = unit, excluded = fields.includes(false);
    if (pending) {
      const old = pending;
      pending = undefined;
      if (!compressed && code >= 0xdc00 && code <= 0xdfff) {
        const scalar = String.fromCharCode(old.unit.code, code);
        const point = scalar.codePointAt(0)!;
        const unresolved = isPuaCode(point);
        add(unresolved ? symbolMarker(point) : scalar, old.unit.cp, 2, [old.unit.range, range], old.excluded, unresolved);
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
    } else if (code === 13 && !excluded) {
      flush();
      paragraph.locator.cpEnd = cp + 1;
      paragraph = body.object('paragraph', undefined, [], cp + 1, cp + 1);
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
        const marker = body.object('object', undefined, [range], cp, cp + 1, paragraph, { partial: true });
        body.issue('DOC_INLINE_OBJECT_UNMAPPED',
          'Inline object occurrence is retained; its original CP and bytes are in the source locator. No equation was guessed for this position.', marker);
      }
    } else if (code === 7 && !excluded) {
      add('[DOC table boundary]', cp, 1, [range], false, true);
    } else if (!compressed && code >= 0xdc00 && code <= 0xdfff) {
      utf16Invalid(unit, excluded);
    } else if (compressed && code >= 128) {
      const mapped = decodeDocCompressedByte(code);
      if (mapped !== undefined) add(String.fromCharCode(mapped), cp, 1, [range], excluded);
      else add(`[DOC byte 0x${hex(code, 2)}]`, cp, 1, [range], excluded, true);
    } else if (code === 0x28) {
      const resolved = getSymbols()?.resolvePlaceholder(cp, range.offset, range.byteLength);
      if (resolved?.kind === 'decoded') {
        add(resolved.text, cp, 1, [range], excluded);
      } else if (resolved?.kind === 'unmapped') {
        add(resolved.marker, cp, 1, [range], excluded, true);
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
        add(resolved.text, cp, 1, [range], excluded);
      } else {
        add(symbolMarker(code), cp, 1, [range], excluded, true);
      }
    } else if (code >= 9 && code <= 12) {
      add(code === 9 ? '\t' : code === 12 ? '[DOC page break]' : '\n', cp, 1, [range], excluded, code === 12);
    } else if (code < 32 || (code >= 0x7f && code <= 0x9f)) {
      add(`[DOC control 0x${hex(code, 2)}]`, cp, 1, [range], excluded, true);
    } else {
      add(String.fromCharCode(code), cp, 1, [range], excluded);
    }
  }
  if (pending) utf16Invalid(pending.unit, pending.excluded);
  flush();
  paragraph.locator.cpEnd = parsed.mainChars;
  if (fields.length) {
    const marker = body.object('unresolved', '[DOC unterminated field; instruction withheld]', [], parsed.mainChars, parsed.mainChars, paragraph,
      { partial: true, generated: true });
    body.issue('DOC_FIELD_CONTROL_INVALID', 'Unterminated field instructions remain excluded; saved results are not evaluated.', marker);
  }
}

export async function scanBinaryDoc(source: OriginalDocSource, parsed: DocTextPieces | DocBinaryTextError | DocumentError,
  legacy: OriginalDocInventory, config: DocBinaryConfig, failure?: Record<string, unknown>): Promise<WordGraph> {
  if (source.document.length < 12) throw new DocumentError('DOCUMENT_CORRUPT', 'Original DOC FIB is truncated.');
  if (source.encrypted) throw new DocumentError('DOCUMENT_ENCRYPTED', 'Encrypted binary Word text is unavailable.');
  if (parsed instanceof DocumentError) throw parsed;
  const body = new BinaryBody(source, legacy, config.maxWordObjects ?? 200_000, config.maxArtifactBytes ?? DOC_ARTIFACT_LIMIT);
  body.issue('DOC_BINARY_READING_LIMITATIONS',
    'Binary fallback reads live main-story text and admitted source-bound fields. Unmapped inline objects, table structure, ordinary-text formatting and hidden/deleted revisions, other stories and pagination remain unresolved.');
  if (failure && Object.keys(failure).length) {
    body.issue('DOC_NORMALIZATION_UNAVAILABLE', 'Office normalization failed; original binary text and source evidence are retained.', undefined, { failure });
    const banner = body.object('paragraph', undefined, [], 0, 0, undefined, { generated: true });
    const message = `${failure.code ?? 'unknown'}: ${failure.message ?? 'No failure message was supplied.'}`
      .replace(/[\x00-\x1f\x7f-\x9f]/g, char => '\\u' + hex(char.charCodeAt(0), 4));
    body.object('text', `[DOC original binary text fallback; normalization failure ${message}; partial main-story reading. Unmapped objects, table structure, ordinary-text formatting and revisions, other stories and pagination remain unresolved.]`,
      [], 0, 0, banner, { generated: true });
  }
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
    if (parsed.mainChars < parsed.totalChars) body.issue('DOC_BINARY_OTHER_STORIES',
      'Text outside the main-story CP range remains in the original streams.', undefined, { mainChars: parsed.mainChars, totalChars: parsed.totalChars });
    await readBody(body, parsed, legacy.fieldEvidence.entries, config);
  }
  return body.finish();
}
