import { DEFAULT_CONFIG } from './config.js';
import { aborted, DocumentError } from './errors.js';
import { createHash } from 'node:crypto';
import { readArtifact } from './cache.js';

export const MAX_EMBEDDED_OFFICE_DEPTH = DEFAULT_CONFIG.maxEmbeddedDepth;
export const EMBEDDED_OFFICE_MANIFEST = 'embedded-documents.json';
export const EMBEDDED_OFFICE_DIRECTORY = 'embedded-documents';
export const EMBEDDED_OFFICE_SCHEMA = 'presentation-embedded-documents-v1';
export const EMBEDDED_OFFICE_FORMATS = ['pptx', 'ppt', 'docx', 'doc', 'xls', 'xlsx', 'pdf'] as const;
export type EmbeddedOfficeFormat = typeof EMBEDDED_OFFICE_FORMATS[number];

export interface EmbeddedOfficePlacement {
  page: number;
  sourceId: string;
  sourceObject: string;
  relationshipId: string;
  relatedPart: string;
  format: EmbeddedOfficeFormat;
  packageBytes: number;
  packageSha256: string;
  sha256: string;
  addressSha256?: string;
  bytes: number;
  file: string;
  wrapper?: string;
  originalFilename?: string;
  uniqueOriginalFilename?: true;
  documentTitle?: string;
  hostTitle?: string;
  semanticName?: string;
  sheetNames?: string[];
}

export interface EmbeddedOfficeNameOccurrence {
  sourceId: string;
  originalFilename: string;
  sha256: string;
}

function invalid(): never {
  throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid embedded Office document evidence.', { stage: 'parse' });
}

const digest = /^[a-f0-9]{64}$/;
const positive = (value: unknown): value is number => typeof value === 'number' && Number.isSafeInteger(value) && value > 0;
const text = (value: unknown, max: number): value is string => typeof value === 'string' && value.length > 0
  && value.length <= max && !/[\u0000-\u001f\u007f]/u.test(value);

export function isEmbeddedOfficeFilename(value: unknown): value is string {
  return typeof value === 'string' && value.length <= 255 && value.trim().length > 0 && value !== '.' && value !== '..'
    && !/[<>:"/\\|?*\p{Cc}\p{Cs}]/u.test(value);
}

export function embeddedOfficeFilenameKey(name: string): string {
  return name.normalize('NFC').toLowerCase().normalize('NFC');
}

export function isEmbeddedOfficeFormat(value: unknown): value is EmbeddedOfficeFormat {
  return typeof value === 'string' && (EMBEDDED_OFFICE_FORMATS as readonly string[]).includes(value);
}

export function isEmbeddedOfficePlacement(value: unknown, maxPartBytes = DEFAULT_CONFIG.maxInputBytes): value is EmbeddedOfficePlacement {
  if (!value || typeof value !== 'object') return false;
  const item = value as Record<string, unknown>;
  return positive(item.page) && positive(item.bytes) && positive(item.packageBytes)
    && item.bytes <= item.packageBytes && item.packageBytes <= maxPartBytes && isEmbeddedOfficeFormat(item.format)
    && text(item.sourceId, 1024) && text(item.sourceObject, 1024) && text(item.relationshipId, 256) && text(item.relatedPart, 1024)
    && (item.wrapper === undefined || text(item.wrapper, 64)) && typeof item.sha256 === 'string' && digest.test(item.sha256)
    && (item.addressSha256 === undefined || typeof item.addressSha256 === 'string' && digest.test(item.addressSha256))
    && (item.originalFilename === undefined || isEmbeddedOfficeFilename(item.originalFilename))
    && (item.uniqueOriginalFilename === undefined || item.uniqueOriginalFilename === true && item.originalFilename !== undefined)
    && (item.documentTitle === undefined || text(item.documentTitle, 160))
    && (item.hostTitle === undefined || text(item.hostTitle, 160))
    && (item.semanticName === undefined || isEmbeddedOfficeFilename(item.semanticName))
    && (item.sheetNames === undefined || Array.isArray(item.sheetNames) && item.sheetNames.length <= 16
      && item.sheetNames.every(name => text(name, 80)))
    && typeof item.packageSha256 === 'string' && digest.test(item.packageSha256)
    && item.file === `${EMBEDDED_OFFICE_DIRECTORY}/${item.sha256}.${item.format}`;
}

export function parseEmbeddedOfficeManifest(bytes: Buffer, maxPartBytes = DEFAULT_CONFIG.maxInputBytes, maxEntries = DEFAULT_CONFIG.maxArchiveEntries): EmbeddedOfficePlacement[] {
  let value: { schema?: unknown; documents?: unknown } | null;
  try { value = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes)); }
  catch { return invalid(); }
  if (!value || value.schema !== EMBEDDED_OFFICE_SCHEMA || !Array.isArray(value.documents) || value.documents.length > maxEntries) return invalid();
  const identities = new Set<string>();
  for (const item of value.documents) {
    if (!isEmbeddedOfficePlacement(item, maxPartBytes) || identities.has(item.sourceId)) return invalid();
    identities.add(item.sourceId);
  }
  return value.documents as EmbeddedOfficePlacement[];
}

export function embeddedOfficeArtifactKey(item: Pick<EmbeddedOfficePlacement, 'sha256' | 'format'>): string {
  return `${EMBEDDED_OFFICE_DIRECTORY}-${item.sha256}.${item.format}`;
}

export async function loadEmbeddedOfficeArtifacts(directory: string, manifestName: string, remaining: number, pageCount: number,
  selected?: readonly number[], signal?: AbortSignal, maxPartBytes = DEFAULT_CONFIG.maxInputBytes, maxEntries = DEFAULT_CONFIG.maxArchiveEntries): Promise<Record<string, Buffer>> {
  if (manifestName !== EMBEDDED_OFFICE_MANIFEST) return invalid();
  const manifest = await readArtifact(directory, manifestName, remaining);
  const artifacts: Record<string, Buffer> = { [manifestName]: manifest };
  const pages = selected && new Set(selected);
  let budget = remaining - manifest.length;
  for (const item of parseEmbeddedOfficeManifest(manifest, maxPartBytes, maxEntries)) {
    aborted(signal);
    if (item.page > pageCount || pages && !pages.has(item.page)) return invalid();
    const key = embeddedOfficeArtifactKey(item);
    const existing = artifacts[key];
    if (existing) {
      if (existing.byteLength !== item.bytes) return invalid();
      continue;
    }
    const payload = await readArtifact(directory, item.file, Math.min(maxPartBytes, item.bytes, budget));
    if (payload.byteLength !== item.bytes || createHash('sha256').update(payload).digest('hex') !== item.sha256) return invalid();
    budget -= payload.length;
    artifacts[key] = payload;
  }
  return artifacts;
}
