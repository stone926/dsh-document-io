import type { DocumentResources } from '../../document-resources.js';
import type { OfficeConversionExportFormat, OfficeFormat } from '../../document-formats.js';
import {
  conversionTargetsFor,
  isOfficeFormat,
  isRecalculationExportFormat,
  isWorkbook,
} from '../../document-formats.js';
import type { BoundResource, ResourceAlert } from '../../resource-types.js';
import { checkedExportBytes } from '../../export-options.js';
import { distinctLeafAlerts } from '../../reading-facts.js';
import { isBinaryOfficeFormat, missingFontsAlert, safeExportStem } from '../../office/office-export.js';
import { DocumentError } from '../../errors.js';
import { alert } from '../../resource-projection-utils.js';
import type { PreparedExport } from '../types.js';

export async function produceOfficeConversion(
  owner: Pick<DocumentResources, 'config' | 'service' | 'sourceDto'>,
  bound: BoundResource,
  targetFormat: OfficeConversionExportFormat,
  recalculate: boolean,
): Promise<PreparedExport> {
  const { state, source, args } = bound;
  const sourceFormat = state.format;
  if (!isOfficeFormat(sourceFormat)) {
    throw new DocumentError('INVALID_ARGS', `${sourceFormat.toUpperCase()} documents do not support ${targetFormat} format conversion.`, { stage: 'export' });
  }
  const accepted = conversionTargetsFor(sourceFormat);
  if (!accepted.includes(targetFormat)) {
    throw new DocumentError('INVALID_ARGS', `${sourceFormat.toUpperCase()} documents convert to ${accepted.join(', ')}.`, { stage: 'export' });
  }
  if (recalculate) {
    if (!isWorkbook(sourceFormat)) {
      throw new DocumentError('INVALID_ARGS', 'recalculate applies only to XLS and XLSX workbooks.', { stage: 'export' });
    }
    if (!isRecalculationExportFormat(targetFormat) && targetFormat !== 'pdf') {
      throw new DocumentError('INVALID_ARGS', 'recalculate supports xlsx, ods, pdf, csv, tsv, text, markdown, html, and json exports.', { stage: 'export' });
    }
  }
  const converted = await owner.service.convertOfficeFile({
    source,
    format: sourceFormat as OfficeFormat,
    targetFormat,
    recalculate,
    signal: args.signal,
  });
  checkedExportBytes(converted.bytes.length, owner.config.maxArtifactBytes);
  const fileName = `${safeExportStem(state.source.embedding?.filename ?? source.path)}.${targetFormat}`;
  const alerts: ResourceAlert[] = [];
  const fonts = missingFontsAlert(converted.missingFonts);
  if (fonts) alerts.push(fonts);
  if (isBinaryOfficeFormat(sourceFormat)) {
    alerts.push(alert('FONT_COVERAGE_UNVERIFIED', 'Binary Office font coverage is unknown, including when missingFonts is empty.', 'info'));
  }
  for (const warning of converted.warnings) {
    alerts.push(alert('RENDER_WARNING', warning));
  }
  const pageSuffix = converted.pageCount !== undefined ? ` (${converted.pageCount} page${converted.pageCount === 1 ? '' : 's'})` : '';
  const selection = recalculate
    ? `recalculated ${sourceFormat} to ${targetFormat}${pageSuffix}`
    : `${sourceFormat} to ${targetFormat}${pageSuffix}`;
  return {
    format: targetFormat,
    category: 'convert',
    source: owner.sourceDto(state, bound.version),
    representation: recalculate ? 'office-recalculated-export-v2' : 'office-converted-export-v2',
    selection,
    defaultFileName: fileName,
    main: fileName,
    ...(recalculate ? { recalculated: true as const } : {}),
    ...(converted.pageCount !== undefined ? { pageCount: converted.pageCount } : {}),
    mainFiles: [{ name: fileName, data: converted.bytes, encoding: 'binary' }],
    assetFiles: [],
    assetRecords: [],
    evidenceFiles: [],
    coverage: {
      selectedProcessingComplete: true,
      projectionComplete: true,
      assets: 'not-applicable',
      semanticQuality: 'not-verified',
    },
    alerts: distinctLeafAlerts(alerts),
  };
}
