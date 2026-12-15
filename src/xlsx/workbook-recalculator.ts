import { createHash } from 'node:crypto';
import { rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import type { DocumentService } from '../document-service.js';
import type { RecalculationExportFormat, WorkbookFormat } from '../document-formats.js';
import type { Source, SourceSnapshot } from '../service-types.js';
import type { Selection, WorkbookIR } from '../grid-types.js';
import { readArtifact } from '../cache.js';
import { aborted, DocumentError } from '../errors.js';
import { assertOfficeFileSource } from '../office/host-office-files.js';
import { validateNormalizedOffice, validateOpenDocument } from '../office/office-normalizer.js';
import { officeError } from '../office/office-errors.js';
import { officeFingerprint as fingerprint } from '../office/office-host.js';
import { normalizeSelection } from '../selection.js';
import { validateResult } from '../validate-result.js';
import { currentRecoveryMode } from '../recovery-policy.js';

export interface WorkbookRecalculation {
  raw: WorkbookIR;
  metadata: {
    engineFingerprint: string;
    calculatedAt: string;
    outputSha256: string;
    [key: string]: unknown;
  };
}

export interface RecalculatedWorkbookFile {
  bytes: Buffer;
  format: RecalculationExportFormat;
  outputSha256: string;
  sourceSha256: string;
  sourceVersion?: string;
  engineFingerprint: string;
  engineBackend: string;
  engineGeneration: string;
  missingFonts: string[];
  warnings: string[];
}

export async function recalculateWorkbookFile(
  service: DocumentService,
  source: Source,
  sourceFormat: WorkbookFormat,
  targetFormat: RecalculationExportFormat,
  signal?: AbortSignal,
): Promise<RecalculatedWorkbookFile> {
  const activeSignal = service.combinedSignal(signal);
  const snapshot = await service.snapshot(source, sourceFormat, activeSignal);
  try {
    const health = await service.officeFiles.health('recalculate', activeSignal);
    const key = fingerprint({
      protocol: 1,
      op: 'recalculate-file',
      security: service.securityIdentity(source),
      source: snapshot.hash,
      sourceFormat,
      targetFormat,
      health,
      maxArchiveEntries: service.config.maxArchiveEntries,
      maxUncompressedBytes: service.config.maxUncompressedBytes,
      maxOutputBytes: service.config.maxArtifactBytes,
    });
    const hit = await service.cache.get(key, ['recalculated.bin']);
    aborted(activeSignal);
    if (hit) {
      await service.officeFiles.assertGeneration('recalculate', health.generation, activeSignal);
      await assertOfficeFileSource(source, snapshot.version, 'recalculate', activeSignal);
      const bytes = hit.artifacts['recalculated.bin'];
      if (!Buffer.isBuffer(bytes)) {
        throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Cached recalculated workbook bytes are missing.');
      }
      const meta = hit.metadata;
      return {
        bytes: Buffer.from(bytes),
        format: targetFormat,
        outputSha256: String(meta.outputSha256),
        sourceSha256: snapshot.hash,
        sourceVersion: snapshot.version,
        engineFingerprint: String(meta.engineFingerprint),
        engineBackend: String(meta.engineBackend),
        engineGeneration: String(meta.engineGeneration),
        missingFonts: Array.isArray(meta.missingFonts) ? [...(meta.missingFonts as string[])] : [],
        warnings: Array.isArray(meta.warnings) ? [...(meta.warnings as string[])] : [],
      };
    }
    const prepared: SourceSnapshot = sourceFormat === 'xls'
      ? await service.prepareLegacySnapshot(snapshot, sourceFormat, activeSignal)
      : snapshot;
    const inspection = sourceFormat === 'xlsx'
      ? await service.workbookWorker.request('inspect', { source: prepared.file, format: 'xlsx', config: service.config },
          { signal: activeSignal, timeoutMs: service.config.totalTimeoutMs })
      : await service.inspectWorker(sourceFormat).request('inspect', { source: prepared.file, format: sourceFormat, config: service.config },
          { signal: activeSignal, timeoutMs: service.config.totalTimeoutMs });
    aborted(activeSignal);
    const { bytes: output, missingFonts } = await service.officeFiles.run({
      operation: 'recalculate',
      extension: sourceFormat,
      format: targetFormat,
      snapshot: prepared,
      source,
      expectedGeneration: health.generation,
      signal: activeSignal,
    });
    if (targetFormat === 'xlsx') {
      await validateNormalizedOffice(output, 'xlsx', {
        maxArchiveEntries: service.config.maxArchiveEntries,
        maxUncompressedBytes: service.config.maxUncompressedBytes,
        signal: activeSignal,
        stage: 'recalculate',
      });
    } else {
      await validateOpenDocument(output, 'ods', {
        maxArchiveEntries: service.config.maxArchiveEntries,
        maxUncompressedBytes: service.config.maxUncompressedBytes,
        signal: activeSignal,
        stage: 'recalculate',
      });
    }
    let outputWarnings: string[] = [];
    if (targetFormat === 'xlsx') {
      const outputPath = join(snapshot.directory, `recalculated-${targetFormat}.xlsx`);
      await writeFile(outputPath, output, { flag: 'wx', mode: 0o600, signal: activeSignal });
      const outputInspection = await service.workbookWorker.request('inspect', { source: outputPath, format: 'xlsx', config: service.config },
        { signal: activeSignal, timeoutMs: service.config.totalTimeoutMs });
      outputWarnings = outputInspection.warnings ?? [];
    }
    await service.officeFiles.assertGeneration('recalculate', health.generation, activeSignal);
    await assertOfficeFileSource(source, snapshot.version, 'recalculate', activeSignal);
    const outputSha256 = createHash('sha256').update(output).digest('hex');
    const warnings = [...new Set([
      ...(inspection.warnings ?? []),
      ...outputWarnings,
      ...service.preparationWarnings(prepared.containerPreparation),
    ])];
    const metadata = {
      sourceFormat,
      targetFormat,
      outputSha256,
      sourceSha256: snapshot.hash,
      sourceVersion: snapshot.version,
      engineFingerprint: health.fingerprint,
      engineBackend: health.backend,
      engineGeneration: health.generation,
      missingFonts,
      explicitRecalculation: true,
      warnings,
    };
    const bytes = Buffer.from(output);
    await service.cache.put(key, metadata, { 'recalculated.bin': bytes });
    return {
      bytes,
      format: targetFormat,
      outputSha256,
      sourceSha256: snapshot.hash,
      sourceVersion: snapshot.version,
      engineFingerprint: health.fingerprint,
      engineBackend: health.backend,
      engineGeneration: health.generation,
      missingFonts,
      warnings,
    };
  } catch (error) { throw officeError(error, 'dsh-office-kit', 'recalculate', activeSignal); }
  finally {
    if (!service.workbookWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
  }
}

export async function recalculateWorkbook(service: DocumentService, source: Source, selection: Selection | undefined, signal?: AbortSignal,
  sourceFormat: WorkbookFormat = 'xlsx'): Promise<WorkbookRecalculation> {
  const recoveryMode = currentRecoveryMode(service.config.recoveryMode);
  const activeSignal = service.combinedSignal(signal);
  const normalizedSelection = normalizeSelection('xlsx', selection, service.config);
  const recalculated = await recalculateWorkbookFile(service, source, sourceFormat, 'xlsx', activeSignal);
  const snapshot = await service.snapshot(source, sourceFormat, activeSignal);
  const worker = service.workbookWorker;
  try {
    const outputPath = join(snapshot.directory, 'recalculated.xlsx');
    await writeFile(outputPath, recalculated.bytes, { flag: 'wx', mode: 0o600, signal: activeSignal });
    const result = await worker.request('parse', { source: outputPath, outputDir: snapshot.outputDir, format: 'xlsx',
      ...(normalizedSelection ? { selection: normalizedSelection } : {}), valueOrigin: 'normalized-file', config: service.config, recoveryMode },
    { signal: activeSignal, timeoutMs: service.config.totalTimeoutMs });
    aborted(activeSignal);
    const artifacts = {
      'document.json': await readArtifact(snapshot.outputDir!, result.artifacts?.document, service.config.maxArtifactBytes),
    };
    const { document } = validateResult('parse', result, artifacts, service.config, 'xlsx');
    await service.officeFiles.assertGeneration('recalculate', recalculated.engineGeneration, activeSignal);
    await assertOfficeFileSource(source, snapshot.version, 'recalculate', activeSignal);
    return {
      raw: document as WorkbookIR,
      metadata: {
        engineFingerprint: recalculated.engineFingerprint,
        calculatedAt: new Date().toISOString(),
        outputSha256: recalculated.outputSha256,
        sourceSha256: recalculated.sourceSha256,
        sourceVersion: recalculated.sourceVersion,
        engineBackend: recalculated.engineBackend,
        engineGeneration: recalculated.engineGeneration,
        missingFonts: recalculated.missingFonts,
        explicitRecalculation: true,
        warnings: recalculated.warnings,
      },
    };
  } catch (error) { throw officeError(error, 'dsh-office-kit', 'recalculate', activeSignal); }
  finally {
    if (!worker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
  }
}
