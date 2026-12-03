import { randomUUID } from 'node:crypto';
import { DocumentError, abortError, aborted } from './errors.js';
import { officeError } from './office-errors.js';
import type { HostPdf } from './office-provider.js';
import { isWord, isWorkbook, isPresentation } from './document-formats.js';
import { OfficeHost, officeFingerprint } from './office-host.js';
import type { Source } from './service-types.js';
import type { OfficeInspection, ValidateOfficeInput, OfficeReadResult, OfficeSourceRead } from './office-types.js';
interface OfficePdfOptions {
  host: OfficeHost;
  maxInputBytes?: number; maxOutputBytes?: number; validateInput?: ValidateOfficeInput;
  maxInspectionEntries?: number;
}
interface PdfReader { source: Source; signal?: AbortSignal }
interface InspectionEntry { alias: string; readers: Set<PdfReader>; complete: boolean; inspection?: OfficeInspection }
export interface OfficePdfResult extends HostPdf { inspection?: OfficeInspection; backend: string; fingerprint: string }

export async function readOfficeSource(source: Source, signal: AbortSignal | undefined, maxBytes: number): Promise<OfficeReadResult> {
  aborted(signal);
  const before = await source.stat(signal);
  if (!before || before.kind !== 'file') throw new DocumentError('FS_NOT_REGULAR_FILE', 'Office source must be a regular file.');
  if (before.version === undefined || source.version !== before.version) throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Office source version changed.', { stage: 'inspect', reason: 'source-changed', retryable: true });
  if (before.size !== undefined && before.size > maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Office source exceeds its input budget.', { stage: 'inspect', reason: 'input-too-large' });
  const chunks: Buffer[] = [];
  let size = 0;
  for await (const chunk of await source.open(signal, maxBytes + 1)) {
    aborted(signal);
    if (!(chunk instanceof Uint8Array)) throw new TypeError('Office source requires byte chunks');
    size += chunk.byteLength;
    if (size > maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Office source exceeds its input budget.', { stage: 'inspect', reason: 'input-too-large' });
    chunks.push(Buffer.from(chunk));
  }
  const after = await source.stat(signal);
  aborted(signal);
  if (!after || after.version !== before.version || (before.size !== undefined && before.size !== size)) throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Office source changed during its bounded read.', { stage: 'inspect', reason: 'source-changed', retryable: true });
  return { bytes: chunks.length === 1 ? chunks[0]! : Buffer.concat(chunks, size), version: before.version };
}

async function readActiveSource(readers: Set<PdfReader>, signal: AbortSignal, maxBytes: number): Promise<OfficeReadResult> {
  for (const reader of readers) {
    aborted(signal);
    if (reader.signal?.aborted) continue;
    try {
      return await readOfficeSource(reader.source, signal, maxBytes);
    } catch (error) {
      if (readers.has(reader) && !reader.signal?.aborted) throw error;
    }
  }
  throw abortError();
}

export class OfficePdfAdapter {
  host: OfficeHost;
  maxInputBytes: number;
  maxOutputBytes: number;
  validateInput?: ValidateOfficeInput;
  maxInspectionEntries: number;
  inspections: Map<string, InspectionEntry>;
  namespace: string;
  constructor({ host, maxInputBytes = 64 * 1024 * 1024, maxOutputBytes = 128 * 1024 * 1024,
    validateInput, maxInspectionEntries = 128 }: OfficePdfOptions) {
    this.host = host;
    this.maxInputBytes = maxInputBytes;
    this.maxOutputBytes = maxOutputBytes;
    this.validateInput = validateInput;
    if (!Number.isSafeInteger(maxInspectionEntries) || maxInspectionEntries < 1) throw new TypeError('maxInspectionEntries must be a positive integer');
    this.maxInspectionEntries = maxInspectionEntries;
    this.inspections = new Map();
    this.namespace = randomUUID();
  }

  async convert({ source, format, signal, sourceSlides = false }: { source: Source; format: string; signal?: AbortSignal; sourceSlides?: boolean }): Promise<OfficePdfResult> {
    if (!(isWord(format) || isWorkbook(format) || isPresentation(format))) throw new DocumentError('DOCUMENT_UNSUPPORTED_FORMAT', 'Unsupported Office format.', { stage: 'export-pdf', reason: 'unsupported-format' });
    aborted(signal);
    const backend = 'dsh-office-kit';
    const binding = await this.host.bind('convert', signal);
    if (typeof source.version !== 'string') throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Office source must have a verifiable version.', { stage: 'inspect', reason: 'source-changed', retryable: true });
    const identity = JSON.stringify(['dsh-document-io-office-4', 'source-content-1', sourceSlides ? 'source-slides-1' : 'print', this.namespace, source.scope ?? null, source.world ?? null, source.identity]);
    const metadataKey = officeFingerprint([identity, source.version, binding.generation, format]);
    aborted(signal);
    let entry = this.inspections.get(metadataKey);
    if (!entry) {
      while (this.inspections.size >= this.maxInspectionEntries) {
        const victim = [...this.inspections].find(([, value]) => value.readers.size === 0 && value.complete);
        if (!victim) throw new DocumentError('DOCUMENT_BUSY', 'Office source inspection queue is full.', { stage: 'export-pdf', backend: 'dsh-office-kit', reason: 'busy', retryable: true });
        this.inspections.delete(victim[0]);
      }
      entry = { alias: `${identity}:${randomUUID()}`, readers: new Set(), complete: false };
      this.inspections.set(metadataKey, entry);
    }
    const { alias, readers } = entry;
    const reader = { source, signal };
    readers.add(reader);
    const read: OfficeSourceRead = async (sharedSignal, providerLimit) => {
      const result = await readActiveSource(readers, sharedSignal, Math.min(providerLimit, this.maxInputBytes));
      const checked = this.validateInput ? await this.validateInput(result.bytes, format, sharedSignal, sourceSlides) : undefined;
      if (checked) {
        const { preparedBytes, ...inspection } = checked;
        entry!.inspection = inspection;
        if (preparedBytes !== undefined) {
          if (!(preparedBytes instanceof Uint8Array) || !inspection.containerPreparation &&
            !(sourceSlides && inspection.preparedSha256) && !(format === 'doc' && inspection.docFieldVisibilityPreparation)) {
            throw Object.assign(new Error('Missing conversion preparation evidence'), { code: 'invalid-output' });
          }
          if (preparedBytes.length > Math.min(providerLimit, this.maxInputBytes)) throw Object.assign(new Error('Prepared input exceeds the input budget'), { code: 'input-too-large' });
          result.bytes = preparedBytes;
        }
      }
      aborted(sharedSignal);
      return result;
    };
    try {
      const result = await binding.provider.convert({ extension: format, priority: 'foreground', source: {
        key: alias, version: source.version,
        ...(this.validateInput || ['doc', 'xls', 'ppt'].includes(format) || source.size === undefined ? {} : { bytes: source.size }), read,
      } }, signal);
      await this.host.assertCurrent(binding, signal);
      if (!(result?.pdf instanceof Uint8Array) || result.pdf.byteLength > this.maxOutputBytes || Buffer.from(result.pdf.subarray(0, 5)).toString() !== '%PDF-' || typeof result.cacheKey !== 'string' || !result.cacheKey || result.generation !== binding.generation || !Array.isArray(result.missingFonts) || !result.missingFonts.every(font => typeof font === 'string')) {
        throw Object.assign(new Error('Invalid PDF provider output'), { code: (result?.pdf?.byteLength ?? 0) > this.maxOutputBytes ? 'output-too-large' : 'invalid-output' });
      }
      if (this.validateInput && !entry.inspection) throw Object.assign(new Error('Source metadata missing'), { code: 'invalid-output' });
      entry.complete = true;
      this.inspections.delete(metadataKey);
      this.inspections.set(metadataKey, entry);
      return { ...result, inspection: entry.inspection, backend, fingerprint: officeFingerprint([result.cacheKey, result.generation]) };
    } catch (error) { throw officeError(error, backend, 'export-pdf', signal); }
    finally {
      readers.delete(reader);
      if (!entry.complete && readers.size === 0 && this.inspections.get(metadataKey) === entry) this.inspections.delete(metadataKey);
    }
  }

  async dispose() { this.inspections.clear(); }
}
