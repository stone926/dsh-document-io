import type { Source, SourceSnapshot, ContainerPreparation, DocFieldVisibilityPreparation } from '../service-types.js';

export type NormalizedOfficeFormat = 'docx' | 'xlsx' | 'pptx';
export type OfficeSnapshot = Pick<SourceSnapshot, 'directory' | 'file' | 'hash' | 'version'>;
export interface OfficeInspection {
  pageCount?: number | null;
  slideCount?: number | null;
  mappingVersion?: string;
  warnings?: string[];
  preparedBytes?: Uint8Array;
  containerPreparation?: ContainerPreparation;
  docFieldVisibilityPreparation?: DocFieldVisibilityPreparation;
  [key: string]: unknown;
}
export type ValidateOfficeInput = (bytes: Uint8Array, format: string, signal?: AbortSignal, sourceSlides?: boolean) => Promise<OfficeInspection | undefined>;
export interface OfficeReadResult { bytes: Uint8Array; version: string }
export type OfficeSourceRead = (signal: AbortSignal, maxBytes: number) => Promise<OfficeReadResult>;
export interface NormalizationManifest {
  schema: string; sourceIdentity: string | null; sourceVersion: Source['version'];
  sourceSha256: string; sourceFormat: string; normalizedFormat: string; normalizedSha256: string;
  normalizerFingerprint: string; engineBackend?: string; engineGeneration: string;
  explicitRecalculation: boolean; missingFonts: string[]; warnings: string[];
  containerPreparation?: ContainerPreparation;
  docFieldVisibilityPreparation?: DocFieldVisibilityPreparation;
}
export interface NormalizedOffice {
  file: string; directory: string; format: NormalizedOfficeFormat; hash: string;
  manifest: NormalizationManifest; fingerprint: string; warnings: string[];
}
