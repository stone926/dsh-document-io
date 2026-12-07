import type { Context } from '@deepseek-ai/cordis';
import type { JsonSchemaNode, ToolDefinition } from '@deepseek-ai/dsh-tools';
import type { FsVersion } from '@deepseek-ai/dsh-fs';
import type { AdapterCaps } from '../config.js';
import { DEFAULT_CONFIG } from '../config.js';
import {
  conversionTargetsFor,
  isOfficeConversionFormat,
  isWorkbook,
  OFFICE_CONVERSION_EXPORT_FORMATS,
} from '../document-formats.js';
import type { WorkspaceServices } from '../workspace-services.js';
import type { BundleExportResult } from '../resource-types.js';
import { normalizeSelection } from '../selection.js';
import { renderExportText } from '../presentation/export.js';
import { EXPORT_PARAMETER_DESCRIPTIONS, EXPORT_TOOL_DESCRIPTION } from '../presentation/guidance.js';
import { HostDocumentError, toHostError } from './errors.js';
import { saveExport } from './export-files.js';
import type { ToolArgs } from './request.js';
import { requireArguments, validateDpi, validatePath } from './request.js';
import { exportArgumentsV5, exportV5Schema } from './schemas.js';
import {
  assertResourceVersion,
  assertSourceVersion,
  callingWorkspace,
  deadline,
  DOCUMENT_EXTENSIONS,
  documentFormat,
  isDocioPath,
  resolveReadSource,
} from './source.js';

const EXPORT_FORMATS = ['text', 'markdown', 'html', 'json', 'csv', 'tsv', 'png', 'source', ...OFFICE_CONVERSION_EXPORT_FORMATS];
const ASSET_FORMATS = ['text', 'markdown', 'html', 'json'];
const TABLE_FORMATS = ['csv', 'tsv'];

type ExportArgs = ToolArgs & { format: string };

function assertExportOptions(args: ToolArgs): asserts args is ExportArgs {
  const choices = EXPORT_FORMATS.join(', ');
  if (args.format === undefined) {
    throw new HostDocumentError('INVALID_ARGS', `format is required; use one of ${choices}`);
  }
  if (!EXPORT_FORMATS.includes(args.format)) {
    throw new HostDocumentError('INVALID_ARGS', `format must be one of ${choices}`);
  }
  if (args.include_assets !== undefined && !ASSET_FORMATS.includes(args.format)) {
    throw new HostDocumentError(
      'INVALID_ARGS',
      'include_assets applies only to text, markdown, html and json exports',
    );
  }
  if (args.dpi !== undefined) {
    if (args.format !== 'png') {
      throw new HostDocumentError('INVALID_ARGS', 'dpi applies only to png exports');
    }
    validateDpi(args.dpi);
  }
  if (args.recalculate !== undefined && typeof args.recalculate !== 'boolean') {
    throw new HostDocumentError('INVALID_ARGS', 'recalculate must be a boolean');
  }
  if (args.recalculate === true && (args.format === 'png' || args.format === 'source')) {
    throw new HostDocumentError('INVALID_ARGS', 'recalculate cannot be combined with png or source exports');
  }
  if (args.pages !== undefined && TABLE_FORMATS.includes(args.format)) {
    throw new HostDocumentError('INVALID_ARGS', 'pages cannot be combined with csv or tsv exports');
  }
  if (isOfficeConversionFormat(args.format) && (args.pages !== undefined || args.sheet !== undefined || args.range !== undefined)) {
    throw new HostDocumentError('INVALID_ARGS', `${args.format} conversion exports the entire document and cannot be combined with pages, sheet, or range`);
  }
}

export function createExportDefinition(
  ctx: Context,
  service: WorkspaceServices,
  protectedTargets: Set<string>,
  caps: AdapterCaps,
): ToolDefinition {
  const properties = exportArgumentsV5.properties as Record<string, JsonSchemaNode>;
  return {
    name: 'export',
    description: EXPORT_TOOL_DESCRIPTION,
    parameters: {
      ...exportArgumentsV5,
      properties: {
        ...properties,
        file_path: { ...properties.file_path, description: EXPORT_PARAMETER_DESCRIPTIONS.file_path },
        format: { ...properties.format, description: EXPORT_PARAMETER_DESCRIPTIONS.format },
        output_dir: { ...properties.output_dir, description: EXPORT_PARAMETER_DESCRIPTIONS.output_dir },
        pages: { ...properties.pages, description: EXPORT_PARAMETER_DESCRIPTIONS.pages },
        recalculate: { ...properties.recalculate, description: EXPORT_PARAMETER_DESCRIPTIONS.recalculate },
        dpi: { ...properties.dpi, description: EXPORT_PARAMETER_DESCRIPTIONS.dpi },
      },
    },
    output: {
      schema: exportV5Schema,
      render: (_args, output) => [{ type: 'text', text: renderExportText(output as unknown as BundleExportResult) }],
      presentationMeta: (_args, value) => value,
    },
    isConcurrencySafe: () => false,
    presentCall: input => {
      const args = input as Partial<ToolArgs>;
      const file = typeof args?.file_path === 'string' ? args.file_path : '';
      const format = typeof args?.format === 'string' ? args.format : 'file';
      const details: string[] = [];
      if (args?.recalculate === true) details.push('recalculated');
      if (typeof args?.pages === 'string' && args.pages.trim()) details.push(`pages ${args.pages.trim()}`);
      if (typeof args?.sheet === 'string' && args.sheet.trim()) {
        details.push(typeof args.range === 'string' && args.range.trim()
          ? `sheet "${args.sheet}" ${args.range.trim()}`
          : `sheet "${args.sheet}"`);
      }
      const suffix = details.length ? ` (${details.join(', ')})` : '';
      return {
        card: 'generic',
        title: `Export ${file} as ${format}${suffix}`,
        kind: 'other',
        ...(file ? { locations: [{ path: file }] } : {}),
      };
    },
    async execute(input, exec) {
      const args = requireArguments(input, properties);
      const operation = deadline(exec, caps.exportTimeoutMs ?? DEFAULT_CONFIG.exportTimeoutMs);
      try {
        validatePath(args.file_path);
        const workspace = callingWorkspace(exec);
        const format = documentFormat(args.file_path);
        const resolved = await resolveReadSource(ctx, operation.exec, args.file_path, caps, service);
        const { source, target, resource } = resolved;
        assertExportOptions(args);
        const sourceFormat = resource?.format ?? format;
        if (!sourceFormat || !DOCUMENT_EXTENSIONS.has(`.${sourceFormat}`)) {
          throw new HostDocumentError(
            'INVALID_ARGS',
            'export supports PDF, DOCX/DOC, PPTX/PPT, XLSX/XLS and EPUB/AZW3/MOBI documents',
          );
        }
        if (args.recalculate !== undefined && !isWorkbook(sourceFormat)) {
          throw new HostDocumentError('INVALID_ARGS', 'recalculate applies only to XLS and XLSX workbooks');
        }
        if (isOfficeConversionFormat(args.format)) {
          const accepted = conversionTargetsFor(sourceFormat);
          if (!accepted.length) {
            throw new HostDocumentError('INVALID_ARGS', `${sourceFormat.toUpperCase()} documents do not support ${args.format} format conversion`);
          }
          if (!accepted.includes(args.format)) {
            throw new HostDocumentError('INVALID_ARGS', `${sourceFormat.toUpperCase()} documents convert to ${accepted.join(', ')}`);
          }
        }
        if (resource && (args.pages !== undefined || args.sheet !== undefined || args.range !== undefined)) {
          throw new HostDocumentError('INVALID_ARGS', 'a docio resource URI already selects its content');
        }
        const selection = normalizeSelection(resource?.format ?? 'xlsx', args, caps);
        if (args.pages !== undefined && (args.sheet !== undefined || args.range !== undefined)) {
          throw new HostDocumentError('INVALID_ARGS', 'pages and sheet/range are mutually exclusive');
        }
        if (typeof service.exportResource !== 'function') {
          throw new HostDocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'The document exporter is not available');
        }
        operation.stage('export');
        const prepared = await service.exportResource({
          source,
          format: sourceFormat,
          workspace,
          signal: operation.signal,
          exportFormat: args.format,
          selection,
          pages: args.pages,
          dpi: args.dpi,
          recalculate: args.recalculate,
          include_assets: args.include_assets,
          resourceUri: resource?.uri ?? (isDocioPath(args.file_path) ? args.file_path : undefined),
        });
        if (prepared.source.displayPath !== source.path) {
          throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Export source did not match the authorized path');
        }
        assertResourceVersion(args.file_path, prepared.source);
        await assertSourceVersion(source, operation.signal);
        ctx.emit('fs/observed', target, { kind: 'present', version: source.version as FsVersion }, operation.exec);
        protectedTargets.add(target.targetKey);
        return await saveExport(ctx, operation.exec, {
          source,
          workspace,
          prepared,
          outputDir: args.output_dir,
          assertFresh: () => assertSourceVersion(source, operation.signal),
        });
      } catch (error) {
        throw toHostError(operation.error(error), { args });
      } finally {
        operation.close();
      }
    },
  };
}
