import { createHash } from 'node:crypto';
import type { BundleFile, ExportFile } from '../resource-types.js';
import { publicAlerts } from '../reading-facts.js';
import { checkedExportBytes } from '../export-options.js';
import { DocumentError } from '../errors.js';
import { buildAssetsManifest } from './assets.js';
import type { ExportDeliveryKind, PreparedExport } from './types.js';

export function fileDigest(data: Buffer): string {
  return createHash('sha256').update(data).digest('hex');
}

export function toBundleFile(relativePath: string, data: Buffer): BundleFile {
  return {
    relativePath,
    bytes: data.length,
    sha256: fileDigest(data),
  };
}

function dedupePublicAlerts(alerts: ReturnType<typeof publicAlerts>) {
  const seen = new Set<string>();
  return alerts.filter(item => {
    const key = `${item.code}\u0000${item.severity}\u0000${item.message}`;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

export function assetDelivery(prepared: PreparedExport, assetFiles: readonly BundleFile[]) {
  // One stored asset may satisfy several source occurrences. Count logical
  // records and physical files independently, after successful publication.
  const assetPaths = new Map(assetFiles.map(file => [file.relativePath, file]));
  const requested = prepared.coverage.assets === 'complete' || prepared.coverage.assets === 'partial';
  const items = requested ? prepared.assetRecords : [];
  const available = items.filter(item => {
    if (item.status !== 'available' || !item.relativePath) return false;
    const file = assetPaths.get(item.relativePath);
    return file && (!item.sha256 || item.sha256 === file.sha256);
  }).length;
  const unavailable = items.length - available;
  const status: 'complete' | 'partial-assets' = unavailable || prepared.coverage.assets === 'partial' ? 'partial-assets' : 'complete';
  return {
    status,
    coverage: unavailable ? { ...prepared.coverage, assets: 'partial' as const } : prepared.coverage,
    ...(items.length && { assetCoverage: { available, unavailable } }),
  };
}

export function buildEvidenceManifest(input: {
  prepared: PreparedExport;
  delivery: ExportDeliveryKind;
  outputPath: string;
  mainFiles: readonly BundleFile[];
  assetDirectory?: string;
  assetFiles: readonly BundleFile[];
  evidenceFiles: readonly BundleFile[];
}): Buffer {
  const { prepared, delivery, outputPath, mainFiles, assetDirectory, assetFiles, evidenceFiles } = input;
  const manifest = {
    ...assetDelivery(prepared, assetFiles),
    publication: 'manifest-commit',
    delivery,
    output: outputPath,
    source: prepared.source,
    format: prepared.format,
    category: prepared.category,
    representation: prepared.representation,
    selection: prepared.selection,
    ...(prepared.recalculated ? { recalculated: true } : {}),
    ...(prepared.pageCount !== undefined ? { pageCount: prepared.pageCount } : {}),
    ...(prepared.dpi !== undefined ? { dpi: prepared.dpi } : {}),
    main: delivery === 'file' ? outputPath : prepared.main,
    files: mainFiles,
    ...(assetDirectory ? { assets: { directory: assetDirectory, files: assetFiles } } : {}),
    evidence: evidenceFiles,
    alerts: dedupePublicAlerts(publicAlerts(prepared.alerts)),
  };
  return Buffer.from(JSON.stringify(manifest, null, 2) + '\n', 'utf8');
}

export function prepareEvidenceFiles(prepared: PreparedExport): ExportFile[] {
  const files = [...prepared.evidenceFiles];
  if (prepared.assetRecords.length > 0 && !files.some(file => file.name.toLowerCase() === 'assets.json')) {
    files.push({
      name: 'assets.json',
      data: Buffer.from(JSON.stringify(buildAssetsManifest(prepared.assetRecords), null, 2) + '\n', 'utf8'),
      encoding: 'utf8',
    });
  }
  return files;
}

export function assertSingleFileDeliverable(prepared: PreparedExport, outputPath: string): ExportFile {
  if (prepared.mainFiles.length === 1) {
    return prepared.mainFiles[0]!;
  }
  const names = prepared.mainFiles.slice(0, 4).map(file => file.name).join(', ');
  const more = prepared.mainFiles.length > 4 ? `, +${prepared.mainFiles.length - 4} more` : '';
  throw new DocumentError(
    'INVALID_ARGS',
    `Export produced ${prepared.mainFiles.length} files (${names}${more}), which cannot be written to a single file path "${outputPath}"; pass a directory path (for example without the file extension or with a trailing "/") instead.`,
    { stage: 'export' },
  );
}

export function assertExportTotalBudget(prepared: PreparedExport, maxArtifactBytes: number): number {
  const total = prepared.mainFiles.reduce((sum, file) => sum + file.data.length, 0)
    + prepared.assetFiles.reduce((sum, file) => sum + file.data.length, 0)
    + prepared.evidenceFiles.reduce((sum, file) => sum + file.data.length, 0);
  return checkedExportBytes(total, maxArtifactBytes);
}
