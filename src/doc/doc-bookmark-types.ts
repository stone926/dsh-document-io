import type { DocTextLimits } from './doc-binary-pieces.js';
import type { DocFieldConfig } from './doc-fields-types.js';

export interface DocBookmarkConfig extends DocTextLimits, DocFieldConfig {
  maxInputBytes?: number;
  maxUncompressedBytes?: number;
  maxArtifactBytes?: number;
  maxArchiveEntries?: number;
  maxXmlDepth?: number;
  maxImageBytes?: number;
  maxImagePixels?: number;
  maxImageDimension?: number;
  maxWordObjects?: number;
  maxWordBookmarks?: number;
  maxWordBookmarkAppendBytes?: number;
  maxWordBookmarkAppendSectors?: number;
  maxWordBookmarkChainSectors?: number;
  maxWordBookmarkDirectoryDepth?: number;
  maxWordBookmarkDirectoryEntries?: number;
  maxWordBookmarkEquationBytes?: number;
  maxWordBookmarkEquationTotalBytes?: number;
  maxWordBookmarkFieldCandidates?: number;
  maxWordBookmarkPathCharacters?: number;
  maxWordBookmarkPreparedBytes?: number;
  maxWordBookmarkSectors?: number;
  maxWordBookmarkStreamBytes?: number;
}

export interface DocBookmarkDiagnostic {
  code: string;
  message: string;
  details: Record<string, unknown>;
}

export interface DocBookmarkLoss extends DocBookmarkDiagnostic {
  knownLoss: true;
  severity: 'warning';
}

export interface DocBookmarkCandidateAccounting {
  candidateLimit: number;
  suppliedFieldCount: number;
  candidateCount: number;
  consideredCandidateCount: number;
  omittedCandidateCount: number;
  degradedCandidateCount: number;
  degradedEquationTotalBytes: number;
  rejectedEquationStreamCandidateCount: number;
  knownLosses: DocBookmarkLoss[];
}

export interface DocBookmarkMarker {
  name: string;
  beginCp: number;
  endCpExclusive: number;
  fieldSourceId: string;
  sourceKind?: 'eq-instruction' | 'cached-picture';
  instructionSha256?: string;
  pictureSha256?: string;
  picLocation?: number;
  streamSha256?: string;
  storagePath?: string;
}

export class DocBookmarkError extends Error {
  constructor(readonly code: string, message: string, readonly details: Record<string, unknown> = {}) {
    super(message);
  }
}

export function declineBookmark(code: string, message: string, details?: Record<string, unknown>): never {
  throw new DocBookmarkError(code, message, details);
}

export function requireBookmarkRange(data: Buffer, offset: number, byteLength: number): void {
  if (offset < 0 || byteLength < 0 || offset + byteLength > data.length) {
    declineBookmark('DOC_BOOKMARK_RANGE_INVALID', 'Preparation structure is outside its stream.', { offset, byteLength });
  }
}
