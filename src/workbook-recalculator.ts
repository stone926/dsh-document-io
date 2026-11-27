import { createHash } from 'node:crypto';
import { rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import type { DocumentService } from './document-service.js';
import type { Source } from './service-types.js';
import type { Selection, WorkbookIR } from './grid-types.js';
import { readArtifact } from './cache.js';
import { aborted } from './errors.js';
import { assertOfficeFileSource } from './host-office-files.js';
import { validateNormalizedOffice } from './office-normalizer.js';
import { officeError } from './office-errors.js';
import { normalizeSelection } from './selection.js';
import { validateResult } from './validate-result.js';

export interface WorkbookRecalculation {
  raw: WorkbookIR;
  metadata: {
    engineFingerprint: string;
    calculatedAt: string;
    outputSha256: string;
    [key: string]: unknown;
  };
}

export async function recalculateWorkbook(service: DocumentService, source: Source, selection: Selection | undefined, signal?: AbortSignal): Promise<WorkbookRecalculation> {
  const activeSignal = service.combinedSignal(signal);
  const normalizedSelection = normalizeSelection('xlsx', selection, service.config);
  const snapshot = await service.snapshot(source, 'xlsx', activeSignal);
  const worker = service.workbookWorker;
  try {
    const inspection = await worker.request('inspect', { source: snapshot.file, format: 'xlsx', config: service.config }, { signal: activeSignal, timeoutMs: service.config.metadataTimeoutMs });
    aborted(activeSignal);
    const health = await service.officeFiles.health('recalculate', activeSignal);
    const { bytes: output, missingFonts } = await service.officeFiles.run({ operation: 'recalculate', extension: 'xlsx', format: 'xlsx',
      snapshot, source, expectedGeneration: health.generation, signal: activeSignal });
    await validateNormalizedOffice(output, 'xlsx', { maxArchiveEntries: service.config.maxArchiveEntries ?? 50000,
      maxUncompressedBytes: service.config.maxUncompressedBytes ?? 1024 * 1024 * 1024, signal: activeSignal, stage: 'recalculate' });
    const outputPath = join(snapshot.directory, 'recalculated.xlsx');
    await writeFile(outputPath, output, { flag: 'wx', mode: 0o600, signal: activeSignal });
    const outputInspection = await worker.request('inspect', { source: outputPath, format: 'xlsx', config: service.config }, { signal: activeSignal, timeoutMs: service.config.metadataTimeoutMs });
    const result = await worker.request('parse', { source: outputPath, outputDir: snapshot.outputDir, format: 'xlsx',
      ...(normalizedSelection ? { selection: normalizedSelection } : {}), valueOrigin: 'normalized-file', config: service.config },
    { signal: activeSignal, timeoutMs: service.config.parseTimeoutMs });
    aborted(activeSignal);
    const artifacts = {
      'document.json': await readArtifact(snapshot.outputDir!, result.artifacts?.document, service.config.maxArtifactBytes),
    };
    const { document } = validateResult('parse', result, artifacts, service.config, 'xlsx');
    await service.officeFiles.assertGeneration('recalculate', health.generation, activeSignal);
    await assertOfficeFileSource(source, snapshot.version, 'recalculate', activeSignal);
    return {
      raw: document as WorkbookIR,
      metadata: { engineFingerprint: health.fingerprint, calculatedAt: new Date().toISOString(),
        outputSha256: createHash('sha256').update(output).digest('hex'), sourceSha256: snapshot.hash, sourceVersion: snapshot.version,
        engineBackend: health.backend, engineGeneration: health.generation, missingFonts, explicitRecalculation: true,
        warnings: [...new Set([...(inspection.warnings ?? []), ...(outputInspection.warnings ?? [])])],
      },
    };
  } catch (error) { throw officeError(error, 'dsh-office-kit', 'recalculate', activeSignal); }
  finally {
    if (!worker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
  }
}
