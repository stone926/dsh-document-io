import { basename, extname } from 'node:path';
import type { DocumentResources } from './document-resources.js';
import type {
  OfficeConversionExportFormat,
  OfficeFormat,
  OpenDocumentFormat,
} from './document-formats.js';
import {
  conversionTargetsFor,
  isOfficeFormat,
  isOpenDocumentFormat,
  isRecalculationExportFormat,
  isWorkbook,
} from './document-formats.js';
import type { BoundResource, PreparedBundleExport, ResourceAlert } from './resource-types.js';
import { checkedExportBytes } from './export-options.js';
import { distinctLeafAlerts } from './reading-facts.js';
import { alert, fail } from './resource-projection-utils.js';

export interface OfficeConversionResult {
  bytes: Buffer;
  format: OfficeConversionExportFormat;
  pageCount?: number;
  missingFonts: string[];
  warnings: string[];
  recalculated: boolean;
}

export function safeExportStem(sourcePath?: string): string {
  let stem = basename(sourcePath ?? 'document', extname(sourcePath ?? 'document'))
    .replace(/[<>:"/\\|?*\x00-\x1f]/g, '_')
    .replace(/[. ]+$/g, '')
    .trim()
    .slice(0, 100)
    .replace(/[. ]+$/g, '');
  if (!stem) stem = 'document';
  if (/^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])$/i.test(stem)) stem = `_${stem}`;
  return stem;
}

export function missingFontsAlert(missingFonts: readonly string[]): ResourceAlert | undefined {
  if (!missingFonts.length) return undefined;
  const visible = missingFonts.slice(0, 16).join(', ');
  const suffix = missingFonts.length > 16 ? ` (+${missingFonts.length - 16} more)` : '';
  const fonts = `${visible}${suffix}`;
  return {
    code: 'OFFICE_MISSING_FONTS',
    severity: 'warning',
    message: `Fonts not installed and substituted: ${fonts}.`,
    params: { fonts },
  };
}

export function isBinaryOfficeFormat(format: string): boolean {
  return format === 'doc' || format === 'xls' || format === 'ppt';
}

export function isOdfOutput(format: OfficeConversionExportFormat): format is OpenDocumentFormat {
  return isOpenDocumentFormat(format);
}

export async function exportOfficeConversion(
  owner: Pick<DocumentResources, 'config' | 'service' | 'sourceDto'>,
  bound: BoundResource,
  targetFormat: OfficeConversionExportFormat,
  recalculate: boolean,
): Promise<PreparedBundleExport> {
  const { state, source, args } = bound;
  const sourceFormat = state.format;
  if (!isOfficeFormat(sourceFormat)) {
    fail('INVALID_ARGUMENT', `Format "${targetFormat}" conversion supports DOC, DOCX, XLS, XLSX, PPT, and PPTX documents.`);
  }
  const accepted = conversionTargetsFor(sourceFormat);
  if (!accepted.includes(targetFormat)) {
    fail('INVALID_ARGUMENT', `${sourceFormat.toUpperCase()} documents convert to ${accepted.join(', ')}.`);
  }
  if (recalculate) {
    if (!isWorkbook(sourceFormat)) {
      fail('INVALID_ARGUMENT', 'recalculate applies only to XLS and XLSX workbooks.');
    }
    if (!isRecalculationExportFormat(targetFormat) && targetFormat !== 'pdf') {
      fail('INVALID_ARGUMENT', 'recalculate supports xlsx, ods, pdf, csv, tsv, text, markdown, html, and json exports.');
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
    main: fileName,
    files: [{ name: fileName, data: converted.bytes, encoding: 'binary' }],
    source: owner.sourceDto(state, bound.version),
    representation: recalculate ? 'office-recalculated-export-v1' : 'office-converted-export-v1',
    selection,
    coverage: {
      selectedProcessingComplete: true,
      projectionComplete: true,
      assets: 'not-applicable',
      semanticQuality: 'not-verified',
    },
    alerts: distinctLeafAlerts(alerts),
  };
}
