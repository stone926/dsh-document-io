import { mediaOriginalRoute } from '../image/media-containers.js';
import { basename, extname } from 'node:path';
import {
  conversionTargetsFor,
  isOfficeConversionFormat,
  isOfficeFormat,
  isWorkbook,
  OFFICE_CONVERSION_EXPORT_FORMATS,
} from '../document-formats.js';
import type { ExportCategory, ExportFormat } from './types.js';

export const SOURCE_FORMAT_HINT = 'Use format="original" for raw bytes or format="xml" for Word object XML';

const EXTRACT_EXPORT_FORMATS = Object.freeze([
  'text', 'markdown', 'html', 'json', 'csv', 'tsv',
] as const);

const RENDER_EXPORT_FORMATS = Object.freeze(['png'] as const);

const RAW_EXPORT_FORMATS = Object.freeze(['original', 'xml'] as const);

export const ALL_EXPORT_FORMATS: readonly ExportFormat[] = Object.freeze([
  ...OFFICE_CONVERSION_EXPORT_FORMATS,
  ...EXTRACT_EXPORT_FORMATS,
  ...RENDER_EXPORT_FORMATS,
  ...RAW_EXPORT_FORMATS,
]);

const ASSET_CAPABLE_FORMATS = new Set<ExportFormat>(['text', 'markdown', 'html', 'json']);
const DEFAULT_ASSET_FORMATS = new Set<ExportFormat>(['markdown', 'html']);
export const TABLE_EXPORT_FORMATS = new Set<ExportFormat>(['csv', 'tsv']);

const FIXED_FORMAT_EXTENSIONS: Readonly<Record<Exclude<ExportFormat, 'original'>, readonly string[]>> = Object.freeze({
  pdf: ['.pdf'],
  docx: ['.docx'],
  odt: ['.odt'],
  xlsx: ['.xlsx'],
  ods: ['.ods'],
  pptx: ['.pptx'],
  odp: ['.odp'],
  text: ['.txt'],
  markdown: ['.md', '.markdown'],
  html: ['.html', '.htm'],
  json: ['.json'],
  csv: ['.csv'],
  tsv: ['.tsv'],
  png: ['.png'],
  xml: ['.xml'],
});

export function isExportFormat(value: unknown): value is ExportFormat {
  return typeof value === 'string' && (ALL_EXPORT_FORMATS as readonly string[]).includes(value);
}

export function exportCategoryFor(format: ExportFormat): ExportCategory {
  if (isOfficeConversionFormat(format)) return 'convert';
  if (format === 'png') return 'render';
  if (format === 'original' || format === 'xml') return 'raw';
  return 'extract';
}

export function supportsAssets(format: ExportFormat): boolean {
  return ASSET_CAPABLE_FORMATS.has(format);
}

export function defaultAssetsEnabled(format: ExportFormat, sourceFormat?: string): boolean {
  if (sourceFormat === 'pdf') return false;
  return DEFAULT_ASSET_FORMATS.has(format);
}

export function validFileExtensions(
  format: ExportFormat,
  sourceFormat?: string,
  route?: string,
  embeddedFilename?: string,
): readonly string[] {
  if (format !== 'original') {
    return FIXED_FORMAT_EXTENSIONS[format];
  }
  if (route?.endsWith('/payload.bin')) return ['.bin'];
  const media = route && mediaOriginalRoute.exec(route);
  if (media) return ['.' + media[3]];
  const exts = new Set<string>();
  if (sourceFormat) exts.add(`.${sourceFormat.toLowerCase()}`);
  const embeddedExt = embeddedFilename ? extname(embeddedFilename).toLowerCase() : '';
  if (embeddedExt) exts.add(embeddedExt);
  return [...exts];
}

function defaultFileExtension(
  format: ExportFormat,
  sourceFormat?: string,
  route?: string,
  embeddedFilename?: string,
): string {
  return validFileExtensions(format, sourceFormat, route, embeddedFilename)[0] ?? '.bin';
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

export function defaultMainFileName(
  format: ExportFormat,
  sourcePath?: string,
  sourceFormat?: string,
  route?: string,
  embeddedFilename?: string,
): string {
  const stem = safeExportStem(embeddedFilename ?? sourcePath);
  const ext = defaultFileExtension(format, sourceFormat, route, embeddedFilename);
  return `${stem}${ext}`;
}

export function supportsRecalculateFormat(format: ExportFormat): boolean {
  return format !== 'png' && format !== 'original' && format !== 'xml'
    && (!isOfficeConversionFormat(format) || format === 'xlsx' || format === 'ods' || format === 'pdf');
}

export function conversionTargets(sourceFormat: string): readonly string[] {
  return isOfficeFormat(sourceFormat) ? conversionTargetsFor(sourceFormat) : [];
}

export function isWorkbookFormat(sourceFormat: string): boolean {
  return isWorkbook(sourceFormat);
}
