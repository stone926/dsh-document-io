import type { BinaryStories } from './doc-binary-stories.js';
import type { DocTextPieces } from './doc-binary-pieces.js';
import { DEFAULT_MAX_BINARY_FIELDS, readDocFields } from './doc-fields.js';
import { applyDocFieldVisibility } from './doc-styles.js';
import type { DocFieldScope } from './doc-fields-types.js';
import type { BinaryBody, StreamRange } from './doc-binary-body.js';
import type { DocBinaryConfig } from './doc-binary-source.js';
import { DocArtifactBudgetError } from './doc-binary-artifacts.js';
import { publishDocFieldPicture } from './doc-field-picture.js';
import type { DocFieldEntry, DocFieldEquation } from './doc-fields-types.js';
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
  config: DocBinaryConfig, main: DocFieldEntry[]) {
  const entries = main.slice(), { document, table, file, sha256 } = body.source;
  const ranges = [...stories.extra].sort((a, b) => a.start - b.start);
  const max = config.maxWordBinaryFields ?? config.maxWordObjects ?? DEFAULT_MAX_BINARY_FIELDS;
  for (const part of Object.keys(fieldTables) as DocFieldScope['part'][]) {
    const pair = fieldTables[part], start = stories.start[part], length = parsed.storyLengths[part];
    if (!length || start + length > parsed.totalChars) continue;
    const scope = { part, start, pair }, source = { ...parsed, mainChars: start + length };
    const result = readDocFields(file, document, table, source, config, { scope });
    let index = 0;
    const mapped = result.entries.filter(entry => {
      if (entry.mappingStatus !== 'mapped' || entry.endCp === null) return false;
      while (index < ranges.length && ranges[index]!.end <= entry.beginCp) index++;
      const range = ranges[index];
      return range && range.start <= entry.beginCp && entry.endCp < range.end;
    });
    if (!mapped.length) continue;
    if (entries.length + mapped.length > max) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Word fields exceed their document budget.');
    applyDocFieldVisibility(document, table, source, mapped, config);
    for (const field of mapped) {
      Object.assign(field, { originalSha256: sha256, story: part, sourceId: 'binary-field-' + field.beginCp });
      if (field.locator) field.locator.sourceSha256 = sha256;
      entries.push(field);
    }
  }
  return admittedFields(entries, sha256);
}

export function admittedFields(entries: readonly DocFieldEntry[], sha256: string) {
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
  return { mappedResults, mappedEq, frames };
}

export function addInstructionEquation(body: BinaryBody, parent: WordObject, field: DocFieldEntry) {
  const equation = field.equation, hidden = field.currentViewAdmission === 'excluded';
  const complete = Boolean(equation?.text && equation.status === 'ready' && equation.sourceCoverage === 'accounted' && !equation.diagnostics?.length);
  const marker = body.object('field', undefined, [], field.beginCp, field.endCp! + 1, parent, { excluded: hidden, partial: !complete });
  marker.locator.originalField = field.locator;
  Object.assign(marker.attributes, { originalField: field, embeddedMath: [equation ?? {}], fieldType: 'EQ', fieldClass: 'math',
    instruction: field.instruction ?? '', resultStatus: 'missing' });
  if (complete && !hidden) {
    const text = equation!.text!;
    body.reading(marker, /^[①-⑳]$/u.test(text) ? 'text' : 'latex', text, false, equation!.provenance);
  }
  else if (!hidden) body.issue('EQ_FIELD_PARTIAL', 'Original EQ instruction has no complete static interpretation; its source position and evidence are retained.', marker);
}

export function addResultEquation(body: BinaryBody, parent: WordObject, unit: ResultUnit, field: DocFieldEntry, equation: DocFieldEquation, text: string) {
  const partial = Boolean(equation.diagnostics?.length || equation.status === 'partial' || equation.sourceCoverage === 'partial');
  const marker = body.object('equation', undefined, [unit.range], unit.cp, unit.cp + 1, parent, { partial });
  Object.assign(marker.attributes, { originalField: field, embeddedMath: [equation] });
  body.reading(marker, 'latex', text, partial, equation.provenance);
  if (partial) body.issue('DOC_FIELD_MATH_PARTIAL', 'The original field equation is only partially decoded; its source identity and diagnostics are retained.', marker);
}

export async function addResultPicture(body: BinaryBody, parent: WordObject, unit: ResultUnit, field: DocFieldEntry,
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
