import type { BinaryStories } from './doc-binary-stories.js';
import type { DocTextPieces } from './doc-binary-pieces.js';
import { DEFAULT_MAX_BINARY_FIELDS, readDocFields } from './doc-fields.js';
import { applyDocFieldVisibility } from './doc-styles.js';
import { bindOriginalFields, docFieldLink, type OriginalDocInventory } from './doc-binary-inventory.js';
import type { BinaryFormatting } from './doc-binary-formatting.js';
import { imageFailure, type BinaryImages, type SourceBlip } from './doc-binary-images.js';
import { equationHash, EquationError } from '../word/word-equation-stream.js';
import { decodeEquationNative } from '../word/word-mtef.js';
import type { BinaryBody, StreamRange } from './doc-binary-body.js';
import type { DocBinaryConfig } from './doc-binary-source.js';
import { DocArtifactBudgetError } from './doc-binary-artifacts.js';
import { publishDocFieldPicture } from './doc-field-picture.js';
import type { DocFieldEntry, DocFieldEquation, DocFieldScope } from './doc-fields-types.js';
import { DocumentError, memoryFailure } from '../errors.js';
import { CachedWordPictureError } from '../word/word-cached-picture.js';
import type { WordObject } from '../word/word-types.js';

type ResultUnit = { cp: number; range: StreamRange };

const fieldTables: Record<DocFieldScope['part'], number> = {
  headers: 17, footnotes: 18, annotations: 19, endnotes: 48, textboxes: 57, headerTextboxes: 59,
};

// Other story PLCs have local character positions. Keep absolute CPs for
// all FKP lookups and refuse a binding that crosses a story boundary.
export function storyFields(body: BinaryBody, stories: BinaryStories, parsed: DocTextPieces,
  config: DocBinaryConfig, inventory: OriginalDocInventory) {
  const { document, table, file, sha256 } = body.source;
  const { entries: main, issues, ...primary } = inventory.fieldEvidence;
  const fields: DocFieldEntry[] = [], tables = [];
  const diagnostics: { code: string; message: string; story?: DocFieldScope['part'] }[] = [...issues];
  const max = config.maxWordBinaryFields ?? config.maxWordObjects ?? DEFAULT_MAX_BINARY_FIELDS;
  const parts = Object.keys(fieldTables) as DocFieldScope['part'][];
  for (const part of parts.sort((a, b) => stories.start[a] - stories.start[b])) {
    const pair = fieldTables[part], start = stories.start[part], length = parsed.storyLengths[part];
    if (!length || start + length > parsed.totalChars) continue;
    const scope = { part, start, pair }, source = { ...parsed, mainChars: start + length };
    const { entries, issues: localIssues, ...details } = readDocFields(file, document, table, source, config, { scope, decodeEquations: false });
    if (!details.fieldTable?.byteLength) continue;
    const ranges = stories.slots.filter(slot => slot.part === part);
    let index = 0, outside = 0;
    const withinStory = entries.filter(entry => {
      if (entry.endCp === null) return false;
      while (index < ranges.length && ranges[index]!.end <= entry.beginCp) index++;
      const range = ranges[index];
      if (!range || range.start > entry.beginCp || entry.endCp >= range.end) { outside++; return false; }
      if (range.story) entry.storyRoute = range.story.route;
      return true;
    });
    if (main.length + fields.length + withinStory.length > max) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Word fields exceed their document budget.');
    for (const issue of localIssues) diagnostics.push({ ...issue, story: part });
    if (outside) diagnostics.push({ code: 'DOC_FIELD_STORY_BOUNDARY',
      message: `${part}: ${outside} field(s) outside a verified story range.` });
    tables.push({ ...details, start, length, count: withinStory.length });
    if (!withinStory.length) continue;
    for (const issue of applyDocFieldVisibility(document, table, source, withinStory, config)) diagnostics.push({ ...issue, story: part });
    for (const field of withinStory) {
      field.story = part;
      if (field.locator) field.locator.story = part;
      fields.push(field);
    }
  }
  if (!tables.length) return admittedFields(main, sha256);
  bindOriginalFields(body.source, inventory, fields, main.length);
  const entries = main.concat(fields);
  // All evidence consumers, including preview delivery, resolve the same
  // field IDs. Keep the main-only inventory reusable for layout preparation.
  body.graph.legacy = { ...inventory, fieldEvidence: { entries, issues: diagnostics,
    stories: [{ ...primary, story: 'body', start: 0, length: parsed.mainChars, count: main.length }, ...tables] } };
  return admittedFields(entries, sha256);
}

function admittedFields(entries: readonly DocFieldEntry[], sha256: string) {
  const mappedResults = new Map<number, DocFieldEntry | null>(), mappedEq = new Map<number, DocFieldEntry | null>();
  const frames = new Map<number, DocFieldEntry | null>();
  for (const field of entries) {
    // SHAPE can save a floating drawing followed by an empty picture
    // frame in the same result. INCLUDEPICTURE can have just a frame.
    if (field.originalSha256 === sha256 && field.depth === 0 && !field.containsNestedField
        && field.separatorCp !== null && field.endCp !== null &&
        (field.fieldType === 95 && field.endCp === field.separatorCp + 3
          || field.fieldType === 67 && field.endCp === field.separatorCp + 2)) {
      const cp = field.endCp - 1;
      frames.set(cp, frames.has(cp) ? null : field);
    }
    if (field.sourceKind === 'saved-field' || field.originalSha256 !== sha256 || field.mappingStatus !== 'mapped'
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
  return { mappedResults, mappedEq, frames, entries };
}

export function addInstructionEquation(body: BinaryBody, parent: WordObject, field: DocFieldEntry) {
  const equation = field.equation, hidden = field.currentViewAdmission === 'excluded';
  const complete = Boolean(equation?.text && equation.status === 'ready' && equation.sourceCoverage === 'accounted' && !equation.diagnostics?.length);
  const marker = body.object('field', undefined, [], field.beginCp, field.endCp! + 1, parent, { excluded: hidden, partial: !complete });
  marker.locator.originalField = field.locator;
  Object.assign(marker.attributes, { originalField: docFieldLink(field), embeddedMath: [equation ?? {}], fieldType: 'EQ', fieldClass: 'math',
    instruction: field.instruction ?? '', resultStatus: 'missing' });
  if (complete && !hidden) {
    const text = equation!.text!;
    body.reading(marker, /^[①-⑳]$/u.test(text) ? 'text' : 'latex', text, false, equation!.provenance);
  }
  else if (!hidden) body.issue('EQ_FIELD_PARTIAL', 'Original EQ instruction has no complete static interpretation; its source position and evidence are retained.', marker);
}

function verifiedEquation(body: BinaryBody, field: DocFieldEntry, equation: DocFieldEquation,
  preview: NonNullable<ReturnType<BinaryImages['equationPreview']>>) {
  const original = equation.provenance;
  if (original.mtefVersion !== 3 || !field.storagePath || !original.sourceFullyParsed
    || !equation.diagnostics?.some(issue => issue.code === 'MTEF_CHAR_ENCODING')) return;
  const source = body.source.file.stream(field.storagePath + '/Equation Native');
  if (!source || source.size > 65536) return;
  const stream = source.read(0, source.size);
  if (equationHash(stream) !== original.streamSha256) return;
  const decoded = decodeEquationNative(stream, 'original', { ...preview, sha256: equationHash(preview.data) });
  if (decoded.diagnostics.length || !decoded.text.trim() || decoded.sourceCoverage !== 'accounted') return;
  return { ...equation, ...decoded, status: 'ready' as const, provenance: { ...original, ...decoded.provenance } };
}

export async function addResultEquation(body: BinaryBody, parent: WordObject, unit: ResultUnit, field: DocFieldEntry,
  equation: DocFieldEquation, images: BinaryImages, formatting: BinaryFormatting, diagramLabel = false) {
  let partial = Boolean(equation.diagnostics?.length || equation.status === 'partial' || equation.sourceCoverage === 'partial');
  let blip: SourceBlip | undefined;
  if (partial || diagramLabel) {
    try {
      const { offset, byteLength, pieceIndex } = unit.range;
      const saved = images.inline(formatting.character(unit.cp, offset, byteLength, pieceIndex));
      if (saved?.key) {
        blip = saved;
        const preview = partial ? images.equationPreview(blip) : undefined;
        if (preview?.blank && equation.provenance.mathematicalContent === 'empty-source' && equation.provenance.sourceFullyParsed) {
          const marker = body.object('field', undefined, [unit.range], unit.cp, unit.cp + 1, parent);
          marker.attributes.originalField = docFieldLink(field);
          field.emptyPreview = { ...blip.locator, sha256: equationHash(preview.data) };
          body.reading(marker, 'text', `[empty equation · ${field.route}]`, false, { ...equation.provenance, emptyPreview: field.emptyPreview });
          return;
        }
        const resolved = preview?.text && verifiedEquation(body, field, equation, preview);
        if (resolved) {
          field.equation = resolved;
          equation = resolved;
          partial = false;
        }
      }
    } catch (error) {
      if (!(error instanceof EquationError)) imageFailure(error);
    }
  }
  const marker = body.object('equation', undefined, [unit.range], unit.cp, unit.cp + 1, parent, { partial });
  Object.assign(marker.attributes, { originalField: docFieldLink(field), embeddedMath: [equation] });
  body.reading(marker, 'latex', equation.text!, partial, equation.provenance);
  if (blip) {
    try { await images.save(marker, blip); }
    catch (error) { imageFailure(error); }
  }
  if (partial) body.issue('DOC_FIELD_MATH_PARTIAL', 'The original field equation is only partially decoded; its source identity and diagnostics are retained.', marker);
}

export async function addResultPicture(body: BinaryBody, parent: WordObject, unit: ResultUnit, field: DocFieldEntry,
  config: DocBinaryConfig) {
  const marker = body.object('picture', undefined, [unit.range], unit.cp, unit.cp + 1, parent);
  marker.attributes.originalField = docFieldLink(field);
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
