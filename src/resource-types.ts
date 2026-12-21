import type { ReadingNote } from './read-window-types.js';
import type { GridOptions, Selection, LineBlock, WorksheetReading, TableContinuationContext, WorkbookIR, TableIR, Provenance } from './grid-types.js';
import type { ContainerPreparation, DocFieldVisibilityPreparation, ServiceArgs, Source } from './service-types.js';
import type { WordEvidenceRoute, WordPreviewPlan } from './word/word-types.js';
import type { EbookImageInputs } from './ebook/ebook-image-source.js';
import type { PptxTableLayers } from './pptx/pptx-layout-types.js';

export interface EmbeddedOfficeOrigin {
  root: { sourcePath: string; sourceIdentity: string; sourceHash: string; world: string };
  depth: number;
  bytes: number;
  parentAlias: string;
  filename?: string;
  semanticName?: string;
  addressSha256?: string;
}
export interface ResourceSource { sourcePath: string; sourceIdentity: string; sourceHash: string; scope: string; world: string; embedding?: EmbeddedOfficeOrigin }
export interface SourceDto { displayPath: string; format: string; mount: string; locationKind: string; version?: number; versionRoot?: string }
export interface SourceChangeNotice { sourceChanged?: true; versionHistoryHelp?: true; sheetReorderedNote?: string }
export interface LineRange { start: number; end: number }
export type ReferenceTarget =
  { status: 'available'; uri: string; reason: null } |
  { status: 'unavailable'; uri: null; reason: string } |
  { status: 'blocked'; uri: string | null; reason: string | null };
export type ReferenceDto = { label: string; kind: string } & ReferenceTarget;
export type ResourceReference = ReferenceDto & {
  inline: boolean;
  lines?: LineRange[];
  scope?: 'document';
  itemCount?: number;
  role?: 'navigation' | 'evidence' | 'poster';
};
export type UnitKind = 'page' | 'slide' | 'sheet' | 'section';
export interface AlertUnit { kind: UnitKind; index: number }
export type AlertImpact = 'blocking' | 'degraded' | 'deferred-visual' | 'none';
export type AlertParams = Record<string, string | number | boolean>;
export interface AlertDto { code: string; message: string; severity: string }
export interface ResourceAlert extends AlertDto {
  unit?: AlertUnit;
  source?: string;
  impact?: AlertImpact;
  count?: number;
  lines?: LineRange[];
  params?: AlertParams;
}
export interface UnitSpan { unit: number; startLine: number; endLine: number; label?: string }
export interface ReadingLandmark { line: number; label: string }
export interface TextUnits { kind: UnitKind; total: number; spans: UnitSpan[] }
export interface ReadingRecipe {
  version: string; selection: Selection | null; lineWidth: number;
  recoveryMode?: import('./recovery-policy.js').RecoveryMode;
  renderDpi: number;
  grid: GridOptions; backend: string | null; intent: string;
}
export interface RubyLineSpan {
  start: number;
  end: number;
  base: string;
  reading: string;
}
export interface TextResource {
  type?: 'text'; lines: string[]; selection?: string; representation?: string;
  storedLines?: import('./stored-lines.js').StoredLines;
  lineWindow?: { start: number; total: number; context?: { number: number; text: string }[]; merges?: string[] };
  references: ResourceReference[]; alerts: ResourceAlert[]; blocks?: LineBlock[];
  itemCount?: number;
  reportSections?: import('./resource-report.js').ReportSections;
  workbookSheets?: WorksheetReading[];
  unreadSheets?: string[];
  tableContexts?: TableContinuationContext[];
  rubyLines?: Record<number, RubyLineSpan[]>;
  softHyphens?: Record<number, number[]>;
  tableFormat?: 'pipe' | 'text' | 'records';
  tableWindow?: import('./grid-types.js').TableWindow;
  processedUnits?: number; totalUnits?: number | null; sealed?: boolean; raw?: unknown; digest?: string;
  coverage?: Record<string, unknown>;
  sourceAccounting?: SourceAccounting;
  units?: TextUnits;
  outlineLandmarks?: ReadingLandmark[];
  semanticQuality?: 'known-loss' | 'not-verified';
  artifactText?: string;
  rawArtifact?: string;
  jsonText?: true;
  ebookEvidence?: import('./ebook/ebook-evidence.js').EbookEvidence;
  workbookEvidence?: import('./xlsx/workbook-evidence.js').WorkbookEvidence;
  presentationEvidence?: import('./pptx/presentation-evidence.js').PresentationEvidence;
  pdfSlice?: { artifact: string; startLine: number; endLine: number };
  pageSpans?: PdfPageSpan[];
}
export interface PdfPageSpan { page: number; startLine: number; endLine: number }
export interface PdfPageIndexEntry extends PdfPageSpan { visual?: import('./pdf/pdf-structure.js').PdfVisualIndex; images?: import('./pdf/pdfium-engine.js').PdfiumImageObject[]; markerLine: number; readingRange: { startLine: number; endLine: number }; sourceTextArtifact: string; sourceTextPointer: string; mapping: string }
export interface PdfTextSelection {
  pageCount: number; totalLines: number; pages: PdfPageIndexEntry[];
  artifacts: Record<string, string>; semanticQuality: 'known-loss' | 'not-verified';
  readingChunks?: import('./pdf/pdf-reading-artifact.js').PdfReadingChunk[];
  blocks?: LineBlock[];
  softHyphens?: Record<number, number[]>;
  hiddenLines?: number[];
}
export interface Crop { coordOrigin: 'BOTTOMLEFT'; l: number; t: number; r: number; b: number }
export type WorksheetVisibility = 'visible' | 'hidden' | 'veryHidden';
export interface WorksheetRenderPreparation {
  hiddenSheetRevealed: boolean;
  revealedRowRecords: number;
  revealedColumnSpans: number;
  defaultRowsHidden: boolean;
  defaultColumnsHidden: boolean;
  worksheetFilterRemoved: boolean;
  sourceSha256: string;
  inputSha256: string;
  renderedSha256: string;
}
export interface ImageMetadata {
  slideRegion?: { left: number; top: number; width: number; height: number; overlay: boolean; sourceObject: string;
    parent: { width: number; height: number; sha256: string } };
  mimeType?: ImageAttachmentData['mimeType'];
  width: number; height: number; dpi?: number; renderer?: string; warnings?: string[]; missingFonts?: string[];
  pageKind?: string | null; page?: number; pageCount?: number;
  renderFingerprint?: string; selection?: Selection; sourceSlideHidden?: boolean; sourceWorksheetOrder?: number;
  worksheetVisibility?: WorksheetVisibility; worksheetRenderPreparation?: WorksheetRenderPreparation;
}
export interface ImageVariant {
  artifact: string;
  imageHash: string;
  renderIdentity: string;
  renderFingerprint?: string;
  metadata: ImageMetadata;
}
export interface ImageResource {
  tablePreview?: true;
  inkComposite?: true;
  slideRegion?: import('./pptx/pptx-region.js').SlideRegion;
  type: 'image'; page?: number; crop?: Crop; renderFingerprint?: string; selection: string;
  selectionArgs?: Selection; evidenceKind?: string; artifact?: string; imageHash?: string;
  metadata?: ImageMetadata; renderIdentity?: string; digest?: string; route?: string;
  expectedPageCount?: number;
  variants?: Record<string, ImageVariant>;
  ebookSource?: EbookImageInputs;
  wordPreview?: WordPreviewPlan;
}
export type PublishedResource = TextResource | ImageResource;
export interface ResourceFailure { unit: number | string; code: string; message: string; stage: string; committedUnits: number; recovery: unknown; budget?: Record<string, number>; backend?: string;
  configuration?: string }
export interface Journal extends TextResource { processedUnits: number; totalUnits: number | null; sealed: boolean; blocked?: { code: string; message: string } }
export interface ResourceState {
  mount: string; alias?: string; key: string; source: ResourceSource; format: string; recipe: ReadingRecipe;
  resources: Record<string, PublishedResource>; pages: Record<string, string>; journal: Journal;
  failures: Record<string, ResourceFailure>;
  parserFingerprint?: string; sourcePageCount?: number | null;
  presentationPictures?: Record<string, import('./artifact-packs.js').PackLocation>;
  pdf?: { selections: Record<string, PdfTextSelection>; structure?: string };
  workbook?: { sheetNames: string[]; chartSheets?: number[] };
  word?: { graphArtifact?: string; generation: string; projections: Record<string, string>;
    bodyIndex?: string | false;
    inventoryWindows?: Partial<Record<import('./word/word-inventory-windows.js').WordInventoryRoute, string>>;
    evidence?: Partial<Record<WordEvidenceRoute, { identity: string; artifact: string }>>;
    metadataQuality?: { graphArtifact: string; knownLoss: boolean };
    previews?: Record<string, string>;
    layout?: { pdfArtifact: string; generation?: string; pageCount: number; warnings: string[]; fingerprint: string;
      containerPreparation?: ContainerPreparation; docFieldVisibilityPreparation?: DocFieldVisibilityPreparation } };
}
export interface BoundResource {
  sheetNameConflict?: string;
  state: ResourceState; source: Source; args: ServiceArgs; version: number; useStableAlias?: true; refreshed?: true;
}
export interface ExtractedObject {
  previewName?: import('./pptx/pptx-types.js').PptxPicture['previewName'];
  previewLabels?: import('./pptx/pptx-types.js').PptxPicture['previewLabels'];
  media?: import('./pptx/pptx-types.js').PptxText['media'];
  prov?: Provenance[]; self_ref?: string; sourceObject?: string; description?: string; title?: string; shapeName?: string;
  modelPreview?: string;
  ink?: import('./pptx/pptx-layout-types.js').SlideInk;
  inkLayer?: import('./pptx/pptx-layout-types.js').InkLayer;
  plainPlacement?: true; sourceOrdinal?: number; equationPreview?: 'complete' | 'partial' | 'text';
}
export interface ExtractedTable extends TableIR, PptxTableLayers {
  geometryTrusted?: boolean;
  sourceOrdinal?: number; labelSources?: string[]; formulaSources?: string[];
}
export interface PresentationSectionRef {
  name: string;
  slides: number[];
}

export interface ExtractedStructure extends Partial<WorkbookIR>, TableIR {
  tables?: ExtractedTable[]; pictures?: ExtractedObject[]; texts?: ExtractedObject[]; pages?: Record<string, unknown>;
  sections?: PresentationSectionRef[];
}
interface PictureEvidence {
  mimeType?: ImageAttachmentData['mimeType'];
  pictureIndex: number; image?: Buffer; imageHash?: string;
  artifact?: string; width?: number; height?: number; reason?: string;
  ebookSource?: ImageResource['ebookSource'];
  sourceImage?: Record<string, unknown>;
}
export type PreparedPicture = PictureEvidence & (
  { evidenceKind: 'embedded-asset'; width: number; height: number } |
  { evidenceKind?: undefined; reason: string }
);
export interface SourceAccounting {
  scope: string; responsibilityCount: number | null; represented: number | null; unresolved: number | null;
  formCount?: number; hiddenCount?: number; hiddenSummary?: string; commentCount?: number; mediaCount?: number; mediaEntry?: string;
  unexplainedPartCount: number | null; issueCount: number; issueKinds: number;
  accountingBasis?: string; unexplainedPartCountBasis?: string; knownLossCount?: number; knownLossCountBasis?: string; reportedKnownLossIssueCount?: number;
  readingImpact?: { blocking: number; degraded: number; 'deferred-visual': number; none: number }; semanticQuality?: string;
  visualOnlyObjectCount?: number; uniqueVisualObjectCount?: number; savedPreviewAvailableCount?: number; externalStoryCount?: number; externalStoryCharacterCount?: number;
  issuesUri: string; coverageUri: string;
}
export interface ImageAttachmentData {
  attachmentRef: string;
  mimeType: 'image/png' | 'image/jpeg' | 'image/webp' | 'image/gif';
  width: number;
  height: number;
  bytes: number;
  name?: string;
  originalDimensions?: { width: number; height: number };
  observation?: string;
}
export interface ImageReadItem {
  resourceUri: string;
  label: ImageLabel;
  image: ImageAttachmentData;
}
export interface ImageReadResult extends SourceChangeNotice {
  kind: 'docio-image';
  root: string;
  source: SourceDto;
  /** Every distinct source in query order; present only for multi-source batches. */
  sources?: SourceDto[];
  dpi?: number;
  unitTotal?: number;
  images: ImageReadItem[];
  panels?: { resourceUri: string; caption: string }[];
  notes: ReadingNote[];
}
export type ImageBackground = 'white' | 'gray' | 'dark';

export interface ImageLabel {
  background?: ImageBackground;
  format: string;
  unitKind?: UnitKind;
  index?: number;
  total?: number;
  sheet?: string;
  range?: string;
  evidence: 'source schematic (simplified styles)' | 'source schematic (partial labels, simplified styles)'
    | 'rendered page' | 'isolated drawing' | 'isolated drawing (saved VML alternate)' | 'embedded image' | 'ink composite' | 'saved preview' | 'page crop' | 'worksheet range' | 'printed page' | 'overview';
}
export type {
  ExportAssetRecord,
  ExportAssetsManifest,
  ExportAssetsSummary,
  ExportCategory,
  ExportDeliveryKind,
  ExportEvidenceSummary,
  ExportFormat,
  ExportOutputPlan,
  ExportResult,
  DirectoryExportResult,
  FileExportResult,
  PreparedExport,
} from './export/types.js';
export interface ExportFile { name: string; data: Buffer; encoding?: 'utf8' | 'binary'; width?: number; height?: number; page?: number }
export interface ResourceRenderResult extends ImageMetadata {
  image: Buffer; resourceUri: string; source: SourceDto; mount: string; evidenceKind: string;
  sourceHash?: string;
  label: ImageLabel; selectionLabel?: string; representation: string; alerts?: ResourceAlert[];
}
export interface ResourceRenderBatchResult {
  items: ResourceRenderResult[];
  root: string;
  source: SourceDto;
  sourceHash?: string;
  dpi?: number;
  unitTotal?: number;
  alerts: ResourceAlert[];
}
export interface BundleCoverage {
  selectedProcessingComplete: boolean; projectionComplete: boolean;
  assets: 'not-applicable' | 'not-requested' | 'complete' | 'partial';
  semanticQuality: 'known-loss' | 'not-verified';
}
export interface BundleFile { relativePath: string; bytes: number; sha256: string }
