import type { SourceSnapshot, ContainerPreparation, DocFieldVisibilityPreparation } from '../service-types.js';

export type OfficeSnapshot = Pick<SourceSnapshot, 'directory' | 'file' | 'hash' | 'version'>;
export interface OfficeInspection {
  pageCount?: number | null;
  slideCount?: number | null;
  warnings?: string[];
  preparedBytes?: Uint8Array;
  containerPreparation?: ContainerPreparation;
  docFieldVisibilityPreparation?: DocFieldVisibilityPreparation;
  [key: string]: unknown;
}
export type ValidateOfficeInput = (bytes: Uint8Array, format: string, signal?: AbortSignal, sourceSlides?: boolean) => Promise<OfficeInspection | undefined>;
export interface OfficeReadResult { bytes: Uint8Array; version: string }
export type OfficeSourceRead = (signal: AbortSignal, maxBytes: number) => Promise<OfficeReadResult>;
