import { createHash, randomUUID } from 'node:crypto';
import { copyFile, mkdir, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import type { DocumentService } from '../document-service.js';
import type {
  OfficeConversionExportFormat,
  OfficeFormat,
  WorkbookFormat,
} from '../document-formats.js';
import {
  conversionTargetsFor,
  isOfficeFormat,
  isOpenDocumentFormat,
  isRecalculationExportFormat,
  isWorkbook,
} from '../document-formats.js';
import { aborted, DocumentError, sizeBudgetError } from '../errors.js';
import { assertOfficeFileSource } from './host-office-files.js';
import { officeError } from './office-errors.js';
import { officeFingerprint as fingerprint } from './office-host.js';
import { validateNormalizedOffice, validateOpenDocument } from './office-normalizer.js';
import type { OfficeConversionResult } from './office-export.js';
import { DOC_FIELD_VISIBILITY_PREPARATION, type Source, type SourceSnapshot } from '../service-types.js';
import { recalculateWorkbookFile } from '../xlsx/workbook-recalculator.js';

const PDF_HEADER = Buffer.from('%PDF-');
const CFB_MAGIC = Buffer.from('d0cf11e0a1b11ae1', 'hex');
const BINARY_FORMATS = new Set(['doc', 'xls', 'ppt']);

function digest(bytes: Uint8Array): string {
  return createHash('sha256').update(bytes).digest('hex');
}

async function validateConvertedOutput(
  bytes: Uint8Array,
  targetFormat: OfficeConversionExportFormat,
  service: DocumentService,
  signal: AbortSignal,
): Promise<void> {
  if (bytes.byteLength > service.config.maxArtifactBytes) {
    throw sizeBudgetError('Converted document exceeds its artifact byte budget', bytes.byteLength, service.config.maxArtifactBytes, {
      stage: 'convert',
      backend: 'dsh-office-kit',
      reason: 'output-too-large',
    });
  }
  if (targetFormat === 'pdf') {
    if (bytes.byteLength < 5 || !Buffer.from(bytes.subarray(0, 5)).equals(PDF_HEADER)) {
      throw new DocumentError('DOCUMENT_INVALID_OUTPUT', 'The Office backend produced an invalid PDF output.', {
        stage: 'convert',
        backend: 'dsh-office-kit',
        reason: 'conversion-output-invalid',
      });
    }
    return;
  }
  const limits = {
    maxArchiveEntries: service.config.maxArchiveEntries,
    maxUncompressedBytes: service.config.maxUncompressedBytes,
    signal,
    stage: 'convert' as const,
  };
  if (isOpenDocumentFormat(targetFormat)) {
    await validateOpenDocument(bytes, targetFormat, limits);
    return;
  }
  await validateNormalizedOffice(bytes, targetFormat, limits);
}

export async function convertOfficeDocument(
  service: DocumentService,
  {
    source,
    format,
    targetFormat,
    recalculate = false,
    signal,
  }: {
    source: Source;
    format: OfficeFormat;
    targetFormat: OfficeConversionExportFormat;
    recalculate?: boolean;
    signal?: AbortSignal;
  },
): Promise<OfficeConversionResult> {
  if (!isOfficeFormat(format) || !conversionTargetsFor(format).includes(targetFormat)) {
    throw new DocumentError('DOCUMENT_UNSUPPORTED_FORMAT', `Cannot convert ${format} to ${targetFormat}.`, {
      stage: 'convert',
      reason: 'unsupported-format',
    });
  }
  const activeSignal = service.combinedSignal(signal, service.config.exportTimeoutMs);
  if (recalculate) {
    if (!isWorkbook(format)) {
      throw new DocumentError('INVALID_ARGS', 'recalculate applies only to XLS and XLSX workbooks.', { stage: 'recalculate' });
    }
    if (isRecalculationExportFormat(targetFormat)) {
      const recalculated = await recalculateWorkbookFile(service, source, format as WorkbookFormat, targetFormat, activeSignal);
      return {
        bytes: recalculated.bytes,
        format: targetFormat,
        missingFonts: recalculated.missingFonts,
        warnings: recalculated.warnings,
        recalculated: true,
      };
    }
    if (targetFormat !== 'pdf') {
      throw new DocumentError('INVALID_ARGS', 'recalculate conversion supports xlsx, ods, or pdf.', { stage: 'recalculate' });
    }
    const recalculated = await recalculateWorkbookFile(service, source, format as WorkbookFormat, 'xlsx', activeSignal);
    await service.ready;
    const directory = join(service.root, 'jobs', randomUUID());
    await mkdir(directory, { mode: 0o700 });
    try {
      const file = join(directory, 'recalculated.xlsx');
      await writeFile(file, recalculated.bytes, { flag: 'wx', mode: 0o600, signal: activeSignal });
      const recalculatedSource: Source = {
        ...source,
        version: `recalculated:${recalculated.outputSha256}`,
        size: recalculated.bytes.byteLength,
        stat: async checkSignal => {
          const current = await source.stat(checkSignal);
          if (!current || current.kind !== 'file' || (recalculated.sourceVersion !== undefined && current.version !== recalculated.sourceVersion)) {
            return undefined;
          }
          return { kind: 'file', version: `recalculated:${recalculated.outputSha256}`, size: recalculated.bytes.byteLength };
        },
        open: async function* (openSignal) {
          aborted(openSignal);
          yield recalculated.bytes;
        },
      };
      const pdf = await convertOfficeDocument(service, {
        source: recalculatedSource,
        format: 'xlsx',
        targetFormat: 'pdf',
        recalculate: false,
        signal: activeSignal,
      });
      return {
        bytes: pdf.bytes,
        format: 'pdf',
        ...(pdf.pageCount !== undefined ? { pageCount: pdf.pageCount } : {}),
        missingFonts: [...new Set([...recalculated.missingFonts, ...pdf.missingFonts])],
        warnings: [...new Set([...recalculated.warnings, ...pdf.warnings])],
        recalculated: true,
      };
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  }

  const snapshot = await service.snapshot(source, format, activeSignal);
  let owned = false;
  try {
    let health: Awaited<ReturnType<typeof service.officeFiles.health>> | undefined;
    try {
      health = await service.officeFiles.health('convert', activeSignal);
    } catch (error) {
      if (targetFormat !== 'pdf' || !(error instanceof DocumentError) || error.code !== 'DOCUMENT_BACKEND_UNAVAILABLE') {
        throw error;
      }
      const fallback = await service.officePdf.convert({ source, format, signal: activeSignal });
      await validateConvertedOutput(fallback.pdf, 'pdf', service, activeSignal);
      return {
        bytes: Buffer.from(fallback.pdf),
        format: 'pdf',
        missingFonts: [...fallback.missingFonts],
        warnings: [...(fallback.inspection?.warnings ?? [])],
        recalculated: false,
      };
    }

    const inputPolicy = format === 'doc' ? DOC_FIELD_VISIBILITY_PREPARATION : 'source-content-1';
    const key = fingerprint({
      protocol: 1,
      op: 'convert-file',
      security: service.securityIdentity(source),
      source: snapshot.hash,
      format,
      targetFormat,
      inputPolicy,
      health,
      maxArchiveEntries: service.config.maxArchiveEntries,
      maxUncompressedBytes: service.config.maxUncompressedBytes,
      maxOutputBytes: service.config.maxArtifactBytes,
    });
    const pending = service.flights.run(key, async sharedSignal => {
      owned = true;
      const directory = join(service.root, 'jobs', randomUUID());
      await mkdir(directory, { mode: 0o700 });
      try {
        const hit = await service.cache.get(key, ['converted.bin']);
        aborted(sharedSignal);
        if (hit) return hit;
        const file = join(directory, `source.${format}`);
        await copyFile(snapshot.file, file);
        const prepared: SourceSnapshot = await service.prepareOfficeConversion(
          { ...snapshot, file, directory, outputDir: join(directory, 'output') },
          format,
          sharedSignal,
        );
        const inspection = await service.inspectWorker(format).request(
          'inspect',
          { source: prepared.file, format, config: service.config },
          { signal: sharedSignal, timeoutMs: service.config.exportTimeoutMs },
        );
        const runResult = await service.officeFiles.run({
          operation: 'convert',
          extension: format,
          format: targetFormat,
          snapshot: prepared,
          source,
          expectedGeneration: health.generation,
          signal: sharedSignal,
          validateInput: BINARY_FORMATS.has(format)
            ? bytes => {
                if (bytes.length < 512 || !CFB_MAGIC.equals(bytes.subarray(0, 8))) {
                  throw new DocumentError('DOCUMENT_INVALID_FORMAT', 'Legacy Office input must be a real binary CFB container.', {
                    stage: 'convert',
                    backend: 'dsh-office-kit',
                    reason: 'invalid-document',
                  });
                }
              }
            : undefined,
        });
        await validateConvertedOutput(runResult.bytes, targetFormat, service, sharedSignal);
        await service.officeFiles.assertGeneration('convert', health.generation, sharedSignal);
        await assertOfficeFileSource(source, snapshot.version, 'convert', sharedSignal);
        const metadata = {
          sourceFormat: format,
          targetFormat,
          sourceSha256: snapshot.hash,
          sourceVersion: snapshot.version,
          outputSha256: digest(runResult.bytes),
          missingFonts: runResult.missingFonts,
          ...(runResult.pageCount !== undefined ? { pageCount: runResult.pageCount } : {}),
          warnings: [...new Set([
            ...(inspection.warnings ?? []),
            ...service.preparationWarnings(prepared.containerPreparation),
          ])],
        };
        const artifacts = { 'converted.bin': Buffer.from(runResult.bytes) };
        await service.cache.put(key, metadata, artifacts);
        return { metadata, artifacts };
      } finally {
        if (!service.officeWorker.cleanupFailure) await rm(directory, { recursive: true, force: true });
      }
    }, activeSignal);
    pending.catch(() => {});
    const cached = await pending;
    await service.officeFiles.assertGeneration('convert', health.generation, activeSignal);
    await assertOfficeFileSource(source, snapshot.version, 'convert', activeSignal);
    const bytes = cached.artifacts['converted.bin'];
    if (!Buffer.isBuffer(bytes)) {
      throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Cached converted document bytes are missing.');
    }
    const meta = cached.metadata;
    return {
      bytes: Buffer.from(bytes),
      format: targetFormat,
      ...(typeof meta.pageCount === 'number' ? { pageCount: meta.pageCount } : {}),
      missingFonts: Array.isArray(meta.missingFonts) ? [...(meta.missingFonts as string[])] : [],
      warnings: Array.isArray(meta.warnings) ? [...(meta.warnings as string[])] : [],
      recalculated: false,
    };
  } catch (error) {
    throw officeError(error, 'dsh-office-kit', 'convert', activeSignal);
  } finally {
    if (!owned || !service.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
  }
}
