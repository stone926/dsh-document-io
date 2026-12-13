import { extname } from 'node:path';
import { DocumentError } from '../errors.js';
import { MAX_TOOL_RENDER_DPI, MIN_RENDER_DPI, validToolDpi } from '../config.js';
import { isOfficeConversionFormat, isWord } from '../document-formats.js';
import type { ResourceNodeLevel } from '../resource-uri.js';
import {
  ALL_EXPORT_FORMATS,
  conversionTargets,
  defaultAssetsEnabled,
  isExportFormat,
  isWorkbookFormat,
  supportsAssets,
  supportsRecalculateFormat,
  TABLE_EXPORT_FORMATS,
  validFileExtensions,
} from './capabilities.js';
import type { ExportFormat, ExportOutputPlan, OutputTargetKind } from './types.js';

export interface ExportRequestInput {
  format?: unknown;
  output?: unknown;
  pages?: unknown;
  sheet?: unknown;
  range?: unknown;
  dpi?: unknown;
  recalculate?: unknown;
  assets?: unknown;
  evidence?: unknown;
  sourceFormat?: string;
  hintFormat?: string;
  route?: string;
  embeddedFilename?: string;
  isResourceUri?: boolean;
  nodeLevel?: ResourceNodeLevel;
  rootUri?: string;
}

function invalid(message: string): never {
  throw new DocumentError('INVALID_ARGS', message, { stage: 'export' });
}

export function classifyOutputPath(
  rawOutput: string,
  format: ExportFormat,
  sourceFormat?: string,
  route?: string,
  embeddedFilename?: string,
): 'file' | 'directory' {
  if (!rawOutput.trim() || rawOutput.includes('\0')) {
    invalid('output must be a non-empty file or directory path');
  }
  if (rawOutput.endsWith('/') || rawOutput.endsWith('\\')) {
    return 'directory';
  }
  const extension = extname(rawOutput).toLowerCase();
  if (!extension) {
    return 'directory';
  }
  const valid = validFileExtensions(format, sourceFormat, route, embeddedFilename);
  return valid.includes(extension) ? 'file' : 'directory';
}

function resolveOptionalPath(value: string, label: string): string {
  if (!value.trim() || value.includes('\0')) {
    invalid(`${label} must be a non-empty directory path`);
  }
  return value;
}

export function planExportOutput(
  format: ExportFormat,
  options: {
    output?: unknown;
    assets?: unknown;
    evidence?: unknown;
    sourceFormat?: string;
    route?: string;
    embeddedFilename?: string;
  },
): ExportOutputPlan {
  let kind: OutputTargetKind = 'managed';
  let rawOutput: string | undefined;
  if (options.output !== undefined) {
    if (typeof options.output !== 'string') {
      invalid('output must be a string path');
    }
    rawOutput = options.output;
    kind = classifyOutputPath(options.output, format, options.sourceFormat, options.route, options.embeddedFilename);
  }

  const assetsInput = options.assets;
  if (assetsInput !== undefined && typeof assetsInput !== 'boolean' && typeof assetsInput !== 'string') {
    invalid('assets must be a boolean or directory path string');
  }
  let assetsEnabled = false;
  let assetsExternalDir: string | undefined;
  if (assetsInput !== undefined && !supportsAssets(format)) {
    invalid('assets applies only to text, markdown, html, and json exports');
  }
  if (supportsAssets(format)) {
    if (kind === 'file') {
      if (assetsInput === true) {
        invalid('When output is a file path, pass an explicit directory path for assets (for example assets="docs/spec-assets") or omit it.');
      }
      if (typeof assetsInput === 'string') {
        assetsEnabled = true;
        assetsExternalDir = resolveOptionalPath(assetsInput, 'assets');
      }
    } else {
      if (typeof assetsInput === 'string') {
        invalid('Directory exports always store assets in <output>/assets; pass a boolean (true or false) or omit assets.');
      }
      assetsEnabled = assetsInput ?? defaultAssetsEnabled(format, options.sourceFormat);
    }
  }

  const evidenceInput = options.evidence;
  if (evidenceInput !== undefined && typeof evidenceInput !== 'boolean' && typeof evidenceInput !== 'string') {
    invalid('evidence must be a boolean or directory path string');
  }
  let evidenceEnabled = false;
  let evidenceExternalDir: string | undefined;
  if (kind === 'file') {
    if (evidenceInput === true) {
      invalid('When output is a file path, pass an explicit directory path for evidence (for example evidence="audit/evidence") or omit it.');
    }
    if (typeof evidenceInput === 'string') {
      evidenceEnabled = true;
      evidenceExternalDir = resolveOptionalPath(evidenceInput, 'evidence');
    }
  } else {
    if (typeof evidenceInput === 'string') {
      invalid('Directory exports always store evidence in <output>/evidence; pass a boolean (true or false) or omit evidence.');
    }
    evidenceEnabled = evidenceInput === true;
  }

  const preferDirectoryWhenManaged = kind === 'managed'
    && ((defaultAssetsEnabled(format, options.sourceFormat) && assetsEnabled) || evidenceEnabled);

  return {
    kind,
    ...(rawOutput !== undefined ? { rawOutput } : {}),
    assets: {
      enabled: assetsEnabled,
      ...(assetsExternalDir !== undefined ? { externalDir: assetsExternalDir } : {}),
    },
    evidence: {
      enabled: evidenceEnabled,
      ...(evidenceExternalDir !== undefined ? { externalDir: evidenceExternalDir } : {}),
    },
    preferDirectoryWhenManaged,
  };
}

export function validateExportOptions(input: ExportRequestInput): { format: ExportFormat; outputPlan: ExportOutputPlan } {
  const choices = ALL_EXPORT_FORMATS.join(', ');
  if (input.format === undefined) {
    invalid(`format is required; use one of ${choices}`);
  }
  if (!isExportFormat(input.format)) {
    if (input.format === 'source') {
      invalid('format="source" has been replaced: use format="original" for raw source bytes or format="xml" for Word object XML.');
    }
    invalid(`format must be one of ${choices}`);
  }
  const format = input.format;

  if (input.dpi !== undefined) {
    if (format !== 'png') invalid('dpi applies only to png exports');
    if (!validToolDpi(input.dpi)) {
      invalid(`dpi must be an integer from ${MIN_RENDER_DPI} to ${MAX_TOOL_RENDER_DPI}`);
    }
  }

  if (input.recalculate !== undefined && typeof input.recalculate !== 'boolean') {
    invalid('recalculate must be a boolean');
  }
  if (input.recalculate === true && !supportsRecalculateFormat(format)) {
    invalid(`recalculate cannot be combined with ${format} exports`);
  }

  if (input.pages !== undefined && TABLE_EXPORT_FORMATS.has(format)) {
    invalid('pages cannot be combined with csv or tsv exports');
  }
  if (input.pages !== undefined && (input.sheet !== undefined || input.range !== undefined)) {
    invalid('pages and sheet/range are mutually exclusive');
  }
  const pdfSelection = format === 'pdf' && (input.sourceFormat ?? input.hintFormat) === 'pdf';
  if (isOfficeConversionFormat(format) && ((!pdfSelection && input.pages !== undefined) || input.sheet !== undefined || input.range !== undefined)) {
    invalid(`${format} conversion exports the entire document and cannot be combined with pages, sheet, or range`);
  }
  if ((format === 'original' || format === 'xml') && (input.pages !== undefined || input.sheet !== undefined || input.range !== undefined)) {
    invalid(`${format} export cannot be combined with pages, sheet, or range`);
  }
  if (input.isResourceUri && input.nodeLevel !== 'A' && (input.pages !== undefined || input.sheet !== undefined || input.range !== undefined)) {
    const selector = input.pages !== undefined ? 'pages' : input.sheet !== undefined ? 'sheet' : 'range';
    const noun = input.nodeLevel === 'B' ? 'unit' : 'leaf';
    if (input.range !== undefined && input.sheet === undefined) {
      const hint = input.rootUri
        ? `; pass both sheet and range on root URI ${JSON.stringify(input.rootUri)} (with range=${JSON.stringify(input.range)})`
        : '';
      invalid(`${selector} cannot be combined with a ${noun} URI${hint}.`);
    }
    let hint = '';
    if (input.rootUri) {
      const suggested: Record<string, unknown> = { file_path: input.rootUri, format };
      if (typeof input.pages === 'string' && input.pages.trim()) suggested.pages = input.pages;
      if (typeof input.sheet === 'string' && input.sheet.length > 0) suggested.sheet = input.sheet;
      if (typeof input.range === 'string' && input.range.trim()) suggested.range = input.range;
      if (input.dpi !== undefined) suggested.dpi = input.dpi;
      if (typeof input.recalculate === 'boolean') suggested.recalculate = input.recalculate;
      if (typeof input.output === 'string' && input.output.trim()) suggested.output = input.output;
      if (typeof input.assets === 'boolean' || (typeof input.assets === 'string' && input.assets.trim())) suggested.assets = input.assets;
      if (typeof input.evidence === 'boolean' || (typeof input.evidence === 'string' && input.evidence.trim())) suggested.evidence = input.evidence;
      hint = ` Try export ${JSON.stringify(suggested)}.`;
    }
    invalid(`${selector} cannot be combined with a ${noun} URI.${hint}`);
  }

  if (input.sourceFormat) {
    if (input.recalculate !== undefined && !isWorkbookFormat(input.sourceFormat)) {
      invalid('recalculate applies only to XLS and XLSX workbooks');
    }
    if (format === 'xml' && !isWord(input.sourceFormat)) {
      invalid('xml export applies only to Word (DOC/DOCX) object resources');
    }
    if (isOfficeConversionFormat(format) && !pdfSelection) {
      const accepted = conversionTargets(input.sourceFormat);
      if (!accepted.length) {
        invalid(`${input.sourceFormat.toUpperCase()} documents do not support ${format} format conversion`);
      }
      if (!accepted.includes(format)) {
        invalid(`${input.sourceFormat.toUpperCase()} documents convert to ${accepted.join(', ')}`);
      }
    }
  }

  const outputPlan = planExportOutput(format, {
    output: input.output,
    assets: input.assets,
    evidence: input.evidence,
    sourceFormat: input.sourceFormat ?? input.hintFormat,
    route: input.route,
    embeddedFilename: input.embeddedFilename,
  });

  return { format, outputPlan };
}
