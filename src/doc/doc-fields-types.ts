import type { OfficeImageCrop } from '../office/office-image-crop.js';

export interface DocFieldPiece {
  cpStart: number;
  cpEnd: number;
  offset: number;
  width: number;
  compressed?: boolean;
}

export interface DocFieldSource {
  mainChars: number;
  pieces: readonly DocFieldPiece[];
  clx: { offset: number; byteLength: number };
}

export type DocFieldConfig = Partial<Record<
  | 'maxInputBytes' | 'maxUncompressedBytes' | 'maxArtifactBytes' | 'maxArchiveEntries' | 'maxXmlDepth'
  | 'maxImageBytes' | 'maxImagePixels' | 'maxImageDimension' | 'maxWordObjects'
  | 'maxWordBinaryFields' | 'maxWordFieldRecords' | 'maxWordFieldChpxPages' | 'maxWordFieldPieceVisits'
  | 'maxWordFieldEquationBytes' | 'maxWordFieldEquationTotalBytes' | 'maxWordFieldEquationResultBytes'
  | 'maxWordFieldDepth' | 'maxWordFieldControlScanCharacters' | 'maxWordFieldPrcRecords'
  | 'maxWordFieldChpxBteRecords' | 'maxWordFieldSprmsPerRun'
  | 'maxWordPictureDataBytes' | 'maxWordPictureBytes' | 'maxWordPictureRecords' | 'maxWordPictureDepth'
  | 'maxWordPicturePngChunks' | 'maxWordPicturePixels' | 'maxWordPictureBitmapBytes'
  | 'maxWordFieldPictureTotalBytes' | 'maxWordFieldPictureInstructionCharacters' | 'maxWordFieldPictureResultBytes'
  | 'maxWordFieldVisibilityWork' | 'maxWordFieldVisibilityBteRecords' | 'maxWordFieldVisibilitySprms'
  | 'maxWordFieldStyleBytes' | 'maxWordFieldStyles' | 'maxWordFieldStyleDepth'
  | 'maxWordFieldVisibilityPages' | 'maxWordFieldVisibilityEvidenceBytes'
  | 'maxWordEqFontTableBytes' | 'maxWordEqFonts' | 'maxWordEqInstructionCharacters', number>>;

export type DocCpRange = [number, number];
export type DocFieldAdmission = 'accepted' | 'excluded' | 'not-established';
export type DocFieldVisibility = 'visible' | 'excluded' | 'unknown';

export interface DocFieldDiagnostic {
  code: string;
  message: string;
  details: Record<string, unknown>;
  beginCp?: number;
}

export interface DocFieldPair {
  stream: string;
  offset: number;
  byteLength: number;
  pairIndex: number;
}

export interface DocByteRange {
  offset: number;
  endExclusive: number;
  byteLength: number;
}

export interface DocPictureProperty {
  propertyId: number;
  propertySource: 'shapePrimaryOptions' | 'shapeTertiaryOptions1';
  propertyRange: DocByteRange;
}

export interface DocFieldPicture {
  status: 'ready';
  mediaType: 'image/png';
  sha256: string;
  payloadBase64: string;
  width: number;
  height: number;
  byteLength: number;
  crop?: OfficeImageCrop | null;
  provenance: Record<string, unknown> & {
    stream: 'Data';
    picLocation: number;
    displayRole: {
      status: 'verified' | 'unverified';
      role: 'primary-display-pib' | 'unresolved';
      properties: DocPictureProperty[];
    };
  };
}

export interface DocInstructionRun extends Record<string, unknown> {
  start: number;
  end: number;
  sourceCpRange: DocCpRange;
  style: Record<string, unknown>;
}

export interface DocFieldEquation extends Record<string, unknown> {
  status?: 'ready' | 'partial' | 'unavailable';
  sourceCoverage?: 'accounted' | 'partial';
  text?: string;
  stream?: string;
  streamBytes?: number;
  streamSha256?: string;
  diagnostics?: { code: string; message: string; offset?: number }[];
  provenance: Record<string, unknown>;
}

export interface DocFieldLocator extends Record<string, unknown> {
  kind: 'doc-binary-field';
  stream: 'WordDocument';
  cpStart: number;
  cpEnd: number;
  beginCp: number;
  endCp: number;
  separatorCp: number | null;
  resultCpStart: number | null;
  resultCpEnd: number;
}

export interface DocFieldViewProof extends Record<string, unknown> {
  status: 'accepted' | 'excluded';
  currentViewVisibility: 'visible' | 'excluded';
}

export interface DocFieldEntry extends Record<string, unknown> {
  beginCp: number;
  separatorCp: number | null;
  endCp: number | null;
  endFlags?: number;
  fieldType: number;
  fieldTypeName: string | null;
  depth: number;
  containsNestedField: boolean;
  parentBeginCp: number | null;
  mappingStatus: 'mapped' | 'unmapped';
  storagePath: string | null;
  equation: DocFieldEquation | null;
  picture: DocFieldPicture | null;
  diagnostics: DocFieldDiagnostic[];
  currentViewVisibility: DocFieldVisibility;
  currentViewAdmission: DocFieldAdmission;
  provenance: Record<string, unknown>;
  locator?: DocFieldLocator;
  cachedResultCpRange?: DocCpRange | null;
  sourceKind?: 'cached-picture' | 'eq-instruction' | 'saved-field';
  savedText?: string;
  resultSourceId?: string;
  hyperlink?: import('../word/word-hyperlink.js').WordHyperlink;
  instruction?: string;
  instructionRuns?: DocInstructionRun[];
  instructionSha256?: string;
  instructionEvidence?: Record<string, unknown>;
  eqVisibilityEvidence?: DocFieldViewProof;
  visibilityEvidence?: Record<string, unknown>;
  mapping?: { status: 'mapped' | 'unmapped'; method: string };
}

export interface DocFieldScope {
  part: 'headers' | 'footnotes' | 'annotations' | 'endnotes' | 'textboxes' | 'headerTextboxes';
  pair: number;
  start: number;
}

export interface DocFieldResult extends Record<string, unknown> {
  entries: DocFieldEntry[];
  issues: DocFieldDiagnostic[];
  story: 'body' | DocFieldScope['part'];
  mappingMethod: string;
  currentViewVisibility: DocFieldVisibility;
  currentViewAdmission: DocFieldAdmission;
  boundaries: string[];
  specifications: Record<string, string>;
  fieldTable?: DocFieldPair;
  chpxTable?: DocFieldPair;
}
