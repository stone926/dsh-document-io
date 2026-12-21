import type { ReadingNote } from '../read-window-types.js';
import type { BundleCoverage, BundleFile, ExportFile, ResourceAlert, SourceDto } from '../resource-types.js';
import type { OfficeConversionExportFormat } from '../document-formats.js';

export type ExtractExportFormat = 'text' | 'markdown' | 'html' | 'json' | 'csv' | 'tsv';
export type RenderExportFormat = 'png';
export type RawExportFormat = 'original' | 'xml';
export type ExportFormat = OfficeConversionExportFormat | ExtractExportFormat | RenderExportFormat | RawExportFormat;
export type ExportCategory = 'convert' | 'extract' | 'render' | 'raw';
export type OutputTargetKind = 'file' | 'directory' | 'managed';
export type ExportDeliveryKind = 'file' | 'directory';

export interface ExportAssetsPlan {
  enabled: boolean;
  externalDir?: string;
}

export interface ExportEvidencePlan {
  enabled: boolean;
  externalDir?: string;
}

export interface ExportOutputPlan {
  kind: OutputTargetKind;
  rawOutput?: string;
  assets: ExportAssetsPlan;
  evidence: ExportEvidencePlan;
  preferDirectoryWhenManaged: boolean;
}

export interface ExportAssetRecord {
  status: 'available' | 'unavailable';
  relativePath: string | null;
  mediaType?: string;
  bytes?: number;
  sha256?: string;
  sourceUri?: string;
  sourceRoute?: string;
  label?: string;
  evidenceKind?: string;
  reason?: string;
  message?: string;
}

export interface ExportAssetsManifest {
  items: ExportAssetRecord[];
}

export interface PreparedExport {
  format: ExportFormat;
  category: ExportCategory;
  source: SourceDto;
  representation: string;
  selection: string;
  defaultFileName: string;
  main: string | null;
  recalculated?: true;
  pageCount?: number;
  dpi?: number;
  mainFiles: ExportFile[];
  assetFiles: ExportFile[];
  assetRecords: ExportAssetRecord[];
  evidenceFiles: ExportFile[];
  coverage: BundleCoverage;
  alerts: ResourceAlert[];
}

export interface ExportAssetsSummary {
  directory: string;
  fileCount: number;
  bytes: number;
  files: BundleFile[];
}

export interface ExportEvidenceSummary {
  directory: string;
  manifestPath: string;
  fileCount: number;
  bytes: number;
  files: BundleFile[];
}

export interface ExportResultBase {
  kind: 'docio-export';
  status: 'complete' | 'partial-assets';
  source: SourceDto;
  format: ExportFormat;
  category: ExportCategory;
  representation: string;
  selection: string;
  recalculated?: true;
  pageCount?: number;
  dpi?: number;
  assets?: ExportAssetsSummary;
  assetCoverage?: { available: number; unavailable: number };
  evidence?: ExportEvidenceSummary;
  coverage: BundleCoverage;
  notes: ReadingNote[];
}

export interface FileExportResult extends ExportResultBase {
  delivery: 'file';
  file: {
    path: string;
    bytes: number;
    sha256: string;
  };
}

export interface DirectoryExportResult extends ExportResultBase {
  delivery: 'directory';
  directory: {
    path: string;
    mainFilePath?: string;
    fileCount: number;
    payloadBytes: number;
    totalBytes: number;
    files: BundleFile[];
  };
}

/** One ordered entry of a batch export, addressed by its stable index and directory. */
export interface BatchExportTaskResult {
  /** 1-based task ordinal in query order. */
  index: number;
  /** Entry directory name under the batch root, e.g. `0001-report`. */
  entry: string;
  /** Display path of the entry directory. */
  directory: string;
  /** Authorized source display path or canonical resource URI. */
  source: string;
  format: ExportFormat;
  selection: string;
  /** Main exported file relative to the entry directory. */
  mainFile?: string;
  status: 'complete';
  recalculated?: true;
  pageCount?: number;
  dpi?: number;
}

export interface BatchExportManifestTask {
  index: number;
  entry: string;
  directory: string;
  source: {
    id: string;
    path: string;
    displayPath: string;
    queryPath: string;
    format: string;
    mount: string;
    locationKind: string;
    version?: number;
    versionRoot?: string;
    hostVersion?: string;
  };
  presentation: {
    content: 'visible' | 'hidden' | 'all';
    recalc: boolean;
    outline: boolean;
    pages?: string;
    range?: string;
  };
  selection: string;
  representation: string;
  mainFiles: string[];
  files: string[];
  status: 'complete';
  options: { dpi?: number; assets: boolean; evidence: boolean };
  notes: ReadingNote[];
}

export interface BatchExportManifest {
  kind: 'docio-export-batch';
  schemaVersion: 1;
  query: string;
  format: ExportFormat;
  directory: string;
  count: number;
  tasks: BatchExportManifestTask[];
}

/**
 * A batch keeps every source × branch task separate under a new directory with
 * a root manifest. It has no single source, so it carries only aggregated
 * coverage and notes in addition to the compact task list.
 */
export interface BatchExportResult {
  kind: 'docio-export';
  status: 'complete' | 'partial-assets';
  delivery: 'batch';
  format: ExportFormat;
  category: ExportCategory;
  representation: string;
  selection: string;
  coverage: BundleCoverage;
  notes: ReadingNote[];
  batch: {
    directory: string;
    manifestPath: string;
    count: number;
    tasks: BatchExportTaskResult[];
  };
}

export type ExportResult = FileExportResult | DirectoryExportResult | BatchExportResult;
