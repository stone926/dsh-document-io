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
  root: string;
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

export type ExportResult = FileExportResult | DirectoryExportResult;
