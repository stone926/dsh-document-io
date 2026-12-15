import { createHash } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import type { CfbFile } from '../cfb/cfb-file.js';
import type { DocTextPieces } from './doc-binary-pieces.js';
import { declineBookmark } from './doc-bookmark-types.js';
import type { DocBookmarkCandidateAccounting, DocBookmarkConfig, DocBookmarkDiagnostic, DocBookmarkMarker } from './doc-bookmark-types.js';
import { DOC_EQ_HASH_ALGORITHM, docEqInstructionSha256 } from './doc-eq.js';
import { bookmarkEquationReading } from './doc-field-equation.js';
import { DEFAULT_MAX_BINARY_FIELDS, readDocFields } from './doc-fields.js';
import { docUpperBound } from './doc-fields-structures.js';
import type { DocFieldEntry, DocFieldPicture, DocFieldResult } from './doc-fields-types.js';
import { applyDocFieldVisibility } from './doc-styles.js';
import type { DecodedEquation } from '../word/word-equation-stream.js';
import { decodeEquationNative } from '../word/word-mtef.js';

type Facts = Record<string, unknown>;
type Candidate = Facts & { beginCp: number; endCp: number };
type SourceField = Candidate & { sourceId: string };
const MAX_DIAGNOSTICS = 64;
const NATIVE_STREAM_LIMIT = 1_000_028;

export const hashBookmarkBytes = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');
export const isBookmarkHash = (value: unknown): value is string => typeof value === 'string' && value.length === 64 && /^[0-9a-f]+$/.test(value);
export const isFieldFacts = (value: unknown): value is Facts => value !== null && typeof value === 'object' && !Array.isArray(value);
const facts = (value: unknown): Facts => isFieldFacts(value) ? value : {};
const nonempty = (value: unknown) => Array.isArray(value) ? value.length > 0 : isFieldFacts(value) ? Object.keys(value).length > 0 : Boolean(value);
const sameKeys = (left: Facts, right: Facts, keys: readonly string[]) => keys.every(key => isDeepStrictEqual(left[key], right[key]));

function isEligible(field: Facts): boolean {
  if (field.mappingStatus !== 'mapped' || field.currentViewAdmission !== 'accepted' || nonempty(field.diagnostics)) return false;
  if (field.sourceKind === 'cached-picture') {
    const picture = facts(field.picture);
    const role = facts(facts(picture.provenance).displayRole);
    return field.depth === 0 && picture.status === 'ready' && role.status === 'verified' && role.role === 'primary-display-pib';
  }
  if (!isFieldFacts(field.equation)) return false;
  const equation = field.equation;
  if (field.sourceKind === 'eq-instruction') {
    return field.depth === 0 && field.separatorCp == null && (equation.status === 'ready' || equation.status === 'partial');
  }
  return bookmarkEquationReading(equation) !== null;
}

function candidate(field: Facts): Candidate {
  if (!Number.isSafeInteger(field.beginCp) || !Number.isSafeInteger(field.endCp)
      || (field.sourceKind !== 'eq-instruction' && !Number.isSafeInteger(field.separatorCp))) {
    declineBookmark('DOC_BOOKMARK_FIELD_INVALID', 'Candidate field CPs are incomplete or malformed.');
  }
  return field as Candidate;
}

function marker(prefix: string, originalSha256: string, field: SourceField, binding: Partial<DocBookmarkMarker>): DocBookmarkMarker {
  const entry = { beginCp: field.beginCp, endCpExclusive: field.endCp + 1, fieldSourceId: field.sourceId, ...binding };
  const values = { originalSha256, ...entry };
  const ordered = Object.fromEntries(Object.entries(values).sort(([a], [b]) => a < b ? -1 : a > b ? 1 : 0));
  const ascii = JSON.stringify(ordered).replace(/[^\x00-\x7e]/g, code => '\\u' + code.charCodeAt(0).toString(16).padStart(4, '0'));
  const suffix = createHash('sha256').update(ascii).digest('hex').slice(0, 24);
  return { name: prefix + suffix, ...entry };
}

function codeAt(document: Buffer, parsed: DocTextPieces, starts: readonly number[], cp: number): number {
  const piece = parsed.pieces[docUpperBound(starts, cp) - 1];
  if (!piece || cp >= piece.cpEnd) declineBookmark('DOC_BOOKMARK_FIELD_INVALID', 'Candidate CP is outside live text pieces.', { cp });
  return document.readUIntLE(piece.offset + (cp - piece.cpStart) * piece.width, piece.width);
}

function verifiedPicture(field: SourceField, current: DocFieldEntry, config: DocBookmarkConfig): DocFieldPicture {
  const picture = facts(field.picture);
  const fresh = current.picture;
  const mismatch = () => declineBookmark('DOC_BOOKMARK_PICTURE_MISMATCH', 'Cached picture identity does not match independently verified source bytes.', { beginCp: field.beginCp });
  if (current.sourceKind !== 'cached-picture' || current.fieldType !== 35 || field.fieldType !== 35 || current.depth !== 0
      || current.diagnostics.length || !fresh) return mismatch();
  if (!sameKeys(picture, { ...fresh }, ['status', 'mediaType', 'sha256', 'payloadBase64', 'width', 'height', 'byteLength', 'crop'])
      || !sameKeys(facts(picture.provenance), fresh.provenance, ['stream', 'picLocation', 'ranges', 'picf', 'shape', 'fbse', 'blip', 'png', 'identity', 'displayRole', 'crop'])) {
    return mismatch();
  }
  const limit = config.maxWordPictureBytes ?? config.maxImageBytes ?? 32 * 1024 ** 2;
  if (fresh.byteLength > limit || fresh.payloadBase64.length > 4 * Math.ceil(limit / 3)) {
    declineBookmark('DOCUMENT_TOO_LARGE', 'Original cached picture exceeds its byte budget.');
  }
  const bytes = Buffer.from(fresh.payloadBase64, 'base64');
  if (bytes.toString('base64') !== fresh.payloadBase64 || bytes.length !== fresh.byteLength || hashBookmarkBytes(bytes) !== fresh.sha256) return mismatch();
  return fresh;
}

function eqDigest(field: SourceField, current: DocFieldEntry | undefined): string {
  const digest = field.instructionSha256;
  if (current?.sourceKind !== 'eq-instruction' || current.depth !== 0 || current.separatorCp !== null || field.separatorCp != null
      || current.endCp !== field.endCp || !isBookmarkHash(digest) || field.instructionHashAlgorithm !== DOC_EQ_HASH_ALGORITHM
      || current.instructionSha256 !== digest || typeof field.instruction !== 'string' || !Array.isArray(field.instructionRuns)
      || docEqInstructionSha256(field.instruction, field.instructionRuns) !== digest) {
    declineBookmark('DOC_BOOKMARK_EQ_MISMATCH', 'EQ instruction identity does not match independently verified source bytes.', { beginCp: field.beginCp });
  }
  return digest;
}

export function prepareBookmarkCandidates(
  cfb: CfbFile, document: Buffer, table: Buffer, parsed: DocTextPieces, fields: Facts[], originalHash: string, config: DocBookmarkConfig,
) {
  const diagnostics: DocBookmarkDiagnostic[] = [];
  const mapping: DocBookmarkMarker[] = [];
  const limit = config.maxWordBookmarkFieldCandidates ?? config.maxWordObjects ?? DEFAULT_MAX_BINARY_FIELDS;
  const candidates = fields.filter(isEligible).map(candidate).sort((a, b) => a.beginCp - b.beginCp || a.endCp - b.endCp);
  const accounting: DocBookmarkCandidateAccounting = {
    candidateLimit: limit, suppliedFieldCount: fields.length, candidateCount: candidates.length,
    consideredCandidateCount: 0, omittedCandidateCount: Math.max(0, candidates.length - limit),
    degradedCandidateCount: 0, degradedEquationTotalBytes: 0, rejectedEquationStreamCandidateCount: 0, knownLosses: [],
  };
  if (accounting.omittedCandidateCount) {
    const notice = { code: 'DOC_BOOKMARK_CANDIDATES_TRUNCATED',
      message: 'Field entries produced more annotatable candidates than the configured candidate budget; only the first candidates in source CP order are annotated.',
      details: { budgetKey: 'maxWordBookmarkFieldCandidates', limit, omittedCandidateCount: accounting.omittedCandidateCount } };
    diagnostics.push(notice);
    accounting.knownLosses.push({ ...notice, knownLoss: true, severity: 'warning' });
  }
  if (!candidates.length || limit <= 0) return { mapping, diagnostics, accounting };
  const verified: DocFieldResult = readDocFields(cfb, document, table, parsed, config, { decodeEquations: false });
  applyDocFieldVisibility(document, table, parsed, verified.entries, config);
  const byCp = new Map(verified.entries.map(entry => [entry.beginCp, entry]));
  const ids = new Set<string>(), cps = new Set<number>();
  const reasons = new Map<string, number>();
  const cache = new Map<string, { digest: string; equation: Pick<DecodedEquation, 'text' | 'sourceCoverage' | 'diagnostics'> }>();
  const starts = parsed.pieces.map(piece => piece.cpStart);
  let equationBytes = 0;

  function diagnose(field: SourceField, code: string, message: string, details: Facts): void {
    if (diagnostics.length < MAX_DIAGNOSTICS) diagnostics.push({ code, message, details: {
      fieldSourceId: field.sourceId, beginCp: field.beginCp, ...details,
    } });
  }

  function degrade(field: SourceField, code: string, message: string, details: Facts): void {
    accounting.degradedCandidateCount++;
    reasons.set(code, (reasons.get(code) ?? 0) + 1);
    diagnose(field, code, message, details);
  }

  function admissionDetails(current: DocFieldEntry): Facts {
    const issues = current.visibilityEvidence?.diagnostics;
    return { mappingStatus: current.mappingStatus, currentViewAdmission: current.currentViewAdmission,
      visibilityDiagnostics: Array.isArray(issues) ? issues.slice(0, 4).map(issue => facts(issue).code) : [] };
  }

  for (const item of candidates.slice(0, limit)) {
    accounting.consideredCandidateCount++;
    if (Object.hasOwn(item, 'originalSha256') && item.originalSha256 !== originalHash) {
      declineBookmark('DOC_BOOKMARK_SOURCE_HASH_MISMATCH', 'Field evidence belongs to a different original DOC.');
    }
    const { beginCp, endCp, separatorCp, sourceId } = item;
    if (typeof sourceId !== 'string' || !sourceId || [...sourceId].length > 256 || ids.has(sourceId) || cps.has(beginCp)) {
      declineBookmark('DOC_BOOKMARK_FIELD_INVALID', 'Candidate field identity is incomplete or duplicated.');
    }
    const field: SourceField = { ...item, sourceId };
    ids.add(sourceId);
    cps.add(beginCp);
    const current = byCp.get(beginCp);
    if (field.sourceKind === 'eq-instruction') {
      const digest = eqDigest(field, current);
      if (!current || !['accepted', 'not-established'].includes(current.currentViewAdmission)) {
        declineBookmark('DOC_BOOKMARK_EQ_MISMATCH', 'EQ instruction display admission does not match independently verified source bytes.', { beginCp });
      }
      if (current.currentViewAdmission !== 'accepted' || current.mappingStatus !== 'mapped' || current.diagnostics.length
          || !sameKeys(facts(field.equation), facts(current.equation), ['status', 'sourceCoverage', 'text', 'diagnostics'])) {
        degrade(field, 'DOC_BOOKMARK_EQ_REPRESENTATION_DEGRADED',
          'Candidate keeps its source structure but its fresh EQ representation could not be re-established; this field is not annotated.', admissionDetails(current));
        continue;
      }
      mapping.push(marker('dshEq_', originalHash, field, { sourceKind: 'eq-instruction', instructionSha256: digest }));
      continue;
    }
    if (!current || current.mappingStatus !== 'mapped' || !sameKeys(current, field, ['separatorCp', 'endCp', 'storagePath'])) {
      declineBookmark('DOC_BOOKMARK_FIELD_MISMATCH', 'Candidate field does not match freshly verified source structure.', { beginCp });
    }
    if (!['accepted', 'not-established'].includes(current.currentViewAdmission)) {
      declineBookmark('DOC_BOOKMARK_FIELD_MISMATCH', 'Fresh source admission excludes this candidate field.', { beginCp });
    }
    if (current.currentViewAdmission !== 'accepted') {
      degrade(field, 'DOC_BOOKMARK_ADMISSION_DEGRADED',
        'Candidate keeps its source structure but its fresh current-view admission could not be re-established; this field is not annotated.', admissionDetails(current));
      continue;
    }
    if (typeof separatorCp !== 'number' || endCp !== separatorCp + 2 || codeAt(document, parsed, starts, separatorCp + 1) !== 1) continue;
    if (field.sourceKind === 'cached-picture') {
      const picture = verifiedPicture(field, current, config);
      mapping.push(marker('dshPic_', originalHash, field, {
        sourceKind: 'cached-picture', pictureSha256: picture.sha256, picLocation: picture.provenance.picLocation,
      }));
      continue;
    }
    const storage = current.storagePath;
    if (!storage) declineBookmark('DOC_BOOKMARK_FIELD_MISMATCH', 'Candidate field does not bind a native equation storage.', { beginCp });
    const requested = storage + '/Equation Native';
    const equation = facts(field.equation);
    const declaredHash = equation.streamSha256 || facts(equation.provenance).streamSha256;
    if (!isBookmarkHash(declaredHash)) {
      declineBookmark('DOC_BOOKMARK_EQUATION_HASH_MISSING', 'Field equation lacks a complete native-stream hash.', { beginCp });
    }
    let checked = cache.get(requested);
    if (!checked) {
      const entry = cfb.entry(requested);
      const native = entry && cfb.stream(entry);
      if (!entry || !native) declineBookmark('DOC_BOOKMARK_STREAM_MISSING', 'Required CFB stream is absent.', { stream: requested });
      const stream = storage + '/' + entry.name;
      const maxStream = Math.min(config.maxWordBookmarkEquationBytes ?? NATIVE_STREAM_LIMIT, NATIVE_STREAM_LIMIT);
      if (native.size > maxStream) {
        accounting.rejectedEquationStreamCandidateCount++;
        diagnose(field, 'DOC_BOOKMARK_EQUATION_STREAM_REJECTED',
          'Candidate native equation stream exceeds its single-object byte profile; this field is not annotated.',
          { stream, streamBytes: native.size, budgetKey: 'maxWordBookmarkEquationBytes', limit: maxStream });
        continue;
      }
      const maxTotal = config.maxWordBookmarkEquationTotalBytes ?? config.maxArtifactBytes ?? 256 * 1024 ** 2;
      if (equationBytes + native.size > maxTotal) {
        degrade(field, 'DOC_BOOKMARK_EQUATION_TOTAL_DEGRADED',
          'Candidate keeps its source structure but the cumulative native-equation byte budget is exhausted; this field is not annotated.',
          { stream, streamBytes: native.size, budgetKey: 'maxWordBookmarkEquationTotalBytes', limit: maxTotal, consumedBytes: equationBytes });
        accounting.degradedEquationTotalBytes += native.size;
        continue;
      }
      equationBytes += native.size;
      const payload = native.read(0, native.size);
      const { text, sourceCoverage, diagnostics } = decodeEquationNative(payload);
      checked = { digest: hashBookmarkBytes(payload), equation: { text, sourceCoverage, diagnostics } };
      cache.set(requested, checked);
    }
    if (checked.digest !== declaredHash || bookmarkEquationReading(checked.equation) === null
      || !sameKeys(checked.equation, equation, ['text', 'sourceCoverage', 'diagnostics'])) {
      declineBookmark('DOC_BOOKMARK_EQUATION_MISMATCH', 'Candidate native-stream digest or decoded equation body does not match the fresh source interpretation.', { beginCp });
    }
    mapping.push(marker('dshEq_', originalHash, field, { streamSha256: checked.digest, storagePath: storage }));
  }
  if (mapping.some((entry, index) => index > 0 && mapping[index - 1]!.endCpExclusive > entry.beginCp)) {
    declineBookmark('DOC_BOOKMARK_FIELD_INVALID', 'Eligible field ranges overlap.');
  }
  const skipped = accounting.degradedCandidateCount + accounting.rejectedEquationStreamCandidateCount;
  if (skipped) {
    accounting.knownLosses.push({ code: 'DOC_BOOKMARK_CANDIDATES_DEGRADED', knownLoss: true, severity: 'warning',
      message: `${skipped} of ${accounting.candidateCount} candidate field(s) keep their source structure but were not annotated; candidates accepted before the limit keep their markers.`,
      details: { degradedCandidateCount: accounting.degradedCandidateCount,
        rejectedEquationStreamCandidateCount: accounting.rejectedEquationStreamCandidateCount, candidateCount: accounting.candidateCount,
        annotatedCount: mapping.length, reasons: Object.fromEntries([...reasons].sort()) } });
  }
  return { mapping, diagnostics, accounting };
}
