import { randomUUID } from 'node:crypto';
import { basename, isAbsolute } from 'node:path';
import { hasCfbSignature } from '../cfb/cfb-source.js';
import { isBinaryOfficeFormat } from './office-export.js';
import { DEFAULT_CONFIG } from '../config.js';
import type { OfficeConversionExportFormat, OfficeFormat, RecalculationExportFormat, WorkbookFormat } from '../document-formats.js';
import { DocumentError, aborted, sizeBudgetError } from '../errors.js';
import { officeError } from './office-errors.js';
import { readOwnedOfficeFile } from './office-file-read.js';
import type { OfficeHost } from './office-host.js';
import type { OfficeSnapshot } from './office-types.js';
import type { Source } from '../service-types.js';

const backend = 'dsh-office-kit';
const capabilities = { convert: 'convertTo', recalculate: 'recalculate' } as const;
type Operation = keyof typeof capabilities;
type FileRequest = (
  { operation: 'convert'; extension: OfficeFormat; format: OfficeConversionExportFormat } |
  { operation: 'recalculate'; extension: WorkbookFormat; format: RecalculationExportFormat }
) & {
  snapshot: OfficeSnapshot; source: Source; expectedGeneration: string; signal?: AbortSignal;
};

export async function assertOfficeFileSource(source: Source, version: string | undefined, stage: Operation | 'rasterize', signal?: AbortSignal) {
  aborted(signal);
  const current = await source.stat(signal);
  aborted(signal);
  if (!version || (source.version !== undefined && source.version !== version) || current?.kind !== 'file' || current.version !== version
    || (source.size !== undefined && current.size !== source.size)) {
    throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'The Office source changed during processing. Read it again.',
      { stage, backend, reason: 'source-changed', retryable: true });
  }
}

function changedProvider(stage: Operation) {
  return new DocumentError('DOCUMENT_BACKEND_CHANGED', 'DSH Office Kit was replaced during processing. Retry with the current provider.',
    { stage, backend, reason: 'backend-changed', retryable: true });
}

export class HostOfficeFiles {
  readonly host: OfficeHost;
  readonly maxInputBytes: number;
  readonly maxOutputBytes: number;

  constructor(host: OfficeHost, { maxInputBytes = DEFAULT_CONFIG.maxInputBytes, maxOutputBytes = DEFAULT_CONFIG.maxArtifactBytes } = {}) {
    this.host = host;
    this.maxInputBytes = maxInputBytes;
    this.maxOutputBytes = maxOutputBytes;
  }

  async health(operation: Operation, signal?: AbortSignal) {
    try {
      const binding = await this.host.bind(capabilities[operation], signal);
      return { generation: binding.generation, fingerprint: binding.fingerprint, backend };
    } catch (error) { throw officeError(error, backend, operation, signal); }
  }

  async assertGeneration(operation: Operation, expected: string, signal?: AbortSignal) {
    const current = await this.health(operation, signal);
    if (current.generation !== expected) throw changedProvider(operation);
  }

  async run(request: FileRequest) {
    const { operation, extension, format, snapshot, source, expectedGeneration, signal } = request;
    try {
      const binding = await this.host.bind(capabilities[operation], signal);
      if (binding.generation !== expectedGeneration) throw changedProvider(operation);
      const { provider } = binding;
      const root = provider.outputDirectory;
      if (typeof root !== 'string' || !isAbsolute(root)) {
        throw new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'DSH Office Kit does not expose its absolute Host output directory.',
          { stage: operation, backend, reason: 'unavailable' });
      }
      await assertOfficeFileSource(source, snapshot.version, operation, signal);
      let sourceRead = false;
      const input = await this.host.snapshotSource(snapshot, this.maxInputBytes, signal, bytes => {
        if (operation === 'convert' && isBinaryOfficeFormat(extension) && (bytes.length < 512 || !hasCfbSignature(bytes))) {
          throw new DocumentError('DOCUMENT_INVALID_FORMAT', 'Binary Office export requires the source CFB container.',
            { stage: operation, backend, reason: 'invalid-document' });
        }
        sourceRead = true;
      });
      const output = { owner: this.host.outputOwner(source), name: `${operation}-${randomUUID()}.${format}` };
      const result = request.operation === 'recalculate'
        ? await provider.recalculate({ extension: request.extension, format: request.format, source: input, output }, signal)
        : await provider.convertTo({ extension, format, source: input, output }, signal);
      await this.host.assertCurrent(binding, signal);
      const invalid = () => new DocumentError('DOCUMENT_INVALID_OUTPUT', 'DSH Office Kit returned an invalid file output.',
        { stage: operation, backend, reason: 'invalid-output' });
      if (!sourceRead || !result || typeof result.path !== 'string' || basename(result.path) !== output.name
        || !Number.isSafeInteger(result.bytes) || result.bytes < 1 || !Array.isArray(result.missingFonts)
        || !result.missingFonts.every(font => typeof font === 'string')
        || (result.pageCount !== undefined && (!Number.isSafeInteger(result.pageCount) || result.pageCount < 1))) throw invalid();
      const admit = (size: number) => {
        if (size > this.maxOutputBytes) throw sizeBudgetError('Office output exceeds its size budget', size, this.maxOutputBytes,
          { stage: operation, backend, reason: 'output-too-large' });
      };
      admit(result.bytes);
      const bytes = await readOwnedOfficeFile(root, result.path, { signal, invalid, admit: size => {
        admit(size);
        if (size !== result.bytes) throw invalid();
      } }).catch(error => {
        if (error?.code === 'ENOENT' || error?.code === 'ENOTDIR' || error?.code === 'ELOOP') throw invalid();
        throw error;
      });
      await this.host.assertCurrent(binding, signal);
      await assertOfficeFileSource(source, snapshot.version, operation, signal);
      return {
        bytes,
        missingFonts: [...result.missingFonts],
        ...(result.pageCount !== undefined ? { pageCount: result.pageCount } : {}),
        health: { fingerprint: binding.fingerprint, generation: binding.generation, backend },
      };
    } catch (error) { throw officeError(error, backend, operation, signal); }
  }
}
