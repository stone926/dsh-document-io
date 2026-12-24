import { resolve } from 'node:path';
import type { Context } from '@deepseek-ai/cordis';
import type { JsonSchemaNode, ToolDefinition, ToolRunContext } from '@deepseek-ai/dsh-tools';
import type { FsVersion } from '@deepseek-ai/dsh-fs';
import { DEFAULT_CONFIG } from '../config.js';
import type { AdapterRuntime } from './adapter-runtime.js';
import type { ExportResult } from '../export/types.js';
import { supportsAssets } from '../export/capabilities.js';
import { computeAssetLinkPrefix } from '../export/assets.js';
import { parsePageSelection } from '../view/pages.js';
import { validateExportOptions } from '../export/plan.js';
import { parseResourceUri } from '../resource-registry.js';
import { fixedSelection, parseReferences } from '../view/worksheet-reference.js';
import { renderExportText } from '../presentation/export.js';
import { EXPORT_PARAMETER_DESCRIPTIONS, EXPORT_TOOL_DESCRIPTION } from '../presentation/guidance.js';
import { HostDocumentError, toHostError } from './errors.js';
import { publishExport } from './export-publisher.js';
import { imageHintLimit } from './image-tool.js';
import type { SessionDisclosureTracker } from './session-disclosure.js';
import type { ToolArgs } from './request.js';
import { requireArguments, validatePath } from './request.js';
import { exportArguments, exportSdkSchema } from './schemas.js';
import {
  assertResourceVersion,
  assertSourceVersion,
  deadline,
  DOCUMENT_EXTENSIONS,
  documentFormat,
  isDocioPath,
  requireWorkingDirectory,
  resolveReadSource,
} from './source.js';

const exportWorkspaces = new Map<string, string>();
const MAX_EXPORT_WORKSPACES = 64;

function rememberExportWorkspace(receipt: ExportResult, workspace: string): void {
  const key = receipt.delivery === 'file' ? receipt.file.path : receipt.directory.path;
  exportWorkspaces.delete(key);
  exportWorkspaces.set(key, workspace);
  while (exportWorkspaces.size > MAX_EXPORT_WORKSPACES) {
    const oldest = exportWorkspaces.keys().next().value;
    if (oldest === undefined) break;
    exportWorkspaces.delete(oldest);
  }
}

function lookupExportWorkspace(receipt: ExportResult): string | undefined {
  const key = receipt.delivery === 'file' ? receipt.file?.path : receipt.directory?.path;
  return typeof key === 'string' ? exportWorkspaces.get(key) : undefined;
}

export function createExportDefinition(
  ctx: Context,
  runtime: AdapterRuntime,
  protectedTargets: Set<string>,
  canUseImageTool?: (exec: ToolRunContext) => boolean,
  disclosure?: SessionDisclosureTracker,
): ToolDefinition {
  const properties = exportArguments.properties as Record<string, JsonSchemaNode>;
  return {
    name: 'export',
    description: EXPORT_TOOL_DESCRIPTION,
    parameters: {
      ...exportArguments,
      properties: {
        ...properties,
        file_path: { ...properties.file_path, description: EXPORT_PARAMETER_DESCRIPTIONS.file_path },
        format: { ...properties.format, description: EXPORT_PARAMETER_DESCRIPTIONS.format },
        output: { ...properties.output, description: EXPORT_PARAMETER_DESCRIPTIONS.output },
        pages: { ...properties.pages, description: EXPORT_PARAMETER_DESCRIPTIONS.pages },
        range: { ...properties.range, description: EXPORT_PARAMETER_DESCRIPTIONS.range },
        dpi: { ...properties.dpi, description: EXPORT_PARAMETER_DESCRIPTIONS.dpi },
        recalculate: { ...properties.recalculate, description: EXPORT_PARAMETER_DESCRIPTIONS.recalculate },
        content: { ...properties.content, description: EXPORT_PARAMETER_DESCRIPTIONS.content },
        assets: { ...properties.assets, description: EXPORT_PARAMETER_DESCRIPTIONS.assets },
        evidence: { ...properties.evidence, description: EXPORT_PARAMETER_DESCRIPTIONS.evidence },
      },
    },
    output: {
      schema: exportSdkSchema,
      render: (args, output) => {
        const value = output as unknown as ExportResult;
        const target = (args as Partial<ToolArgs>)?.output === undefined ? 'managed' : value.delivery;
        const workspace = value && typeof value === 'object' ? lookupExportWorkspace(value) : undefined;
        return [{ type: 'text', text: renderExportText(value, target, workspace) }];
      },
      presentationMeta: (_args, value) => value,
    },
    isConcurrencySafe: () => false,
    presentCall: input => {
      const args = input as Partial<ToolArgs>;
      const file = typeof args?.file_path === 'string' ? args.file_path : '';
      const format = typeof args?.format === 'string' ? args.format : 'file';
      const details: string[] = [];
      if (args?.recalculate === true) details.push('recalculated');
      if (args?.content && args.content !== 'visible') details.push(args.content);
      if (typeof args?.pages === 'string' && args.pages.trim()) details.push(`pages ${args.pages.trim()}`);
      if (typeof args?.range === 'string' && args.range.trim()) details.push(args.range.trim());
      if (typeof args?.dpi === 'number' && Number.isSafeInteger(args.dpi)) details.push(`${args.dpi} DPI`);
      if (args?.evidence === true || typeof args?.evidence === 'string') details.push('with evidence');
      const suffix = details.length ? ` (${details.join(', ')})` : '';
      const destination = typeof args?.output === 'string' && args.output.trim() ? ` → ${args.output.trim()}` : '';
      return {
        card: 'generic',
        title: `Export ${file} as ${format}${suffix}${destination}`,
        kind: 'other',
        ...(file ? { locations: [{ path: file }] } : {}),
      };
    },
    execute: runtime.bind(async ({ service, caps }, input, exec) => {
      const recoveryMode = service.config?.recoveryMode ?? caps.recoveryMode;
      const allowImageGuidance = canUseImageTool ? canUseImageTool(exec) : true;
      const args = requireArguments(input, properties);
      const operation = deadline(exec, caps.exportTimeoutMs ?? DEFAULT_CONFIG.exportTimeoutMs);
      try {
        validatePath(args.file_path);
        const pages = args.pages === undefined ? undefined : parsePageSelection(args.pages, caps.maxDocumentPages);
        const workspace = await requireWorkingDirectory(ctx, operation.exec);
        const cwd = workspace;
        const resolved = await resolveReadSource(ctx, operation.exec, args.file_path, caps, service);
        const { source, target, resource } = resolved;
        const sourceFormat = resource?.format ?? documentFormat(args.file_path);
        if (!sourceFormat || !DOCUMENT_EXTENSIONS.has(`.${sourceFormat}`)) {
          throw new HostDocumentError(
            'INVALID_ARGS',
            'export supports PDF, DOCX/DOC, PPTX/PPT, XLSX/XLS, and EPUB/AZW3/MOBI documents',
          );
        }
        const parsedUri = isDocioPath(args.file_path)
          ? parseResourceUri(args.file_path, { maxEmbeddedDepth: caps.maxEmbeddedDepth, preferImage: args.format === 'png' })
          : undefined;
        const route = parsedUri?.route;
        const { format, outputPlan, content } = validateExportOptions({
          format: args.format,
          output: args.output,
          pages: args.pages,
          range: args.range,
          dpi: args.dpi,
          recalculate: args.recalculate,
          content: args.content,
          contentBasis: parsedUri?.contentBasis,
          assets: args.assets,
          evidence: args.evidence,
          sourceFormat: resource ? sourceFormat : undefined,
          hintFormat: sourceFormat,
          route,
          embeddedFilename: source.embedding?.filename,
          isResourceUri: Boolean(resource),
          nodeLevel: parsedUri?.nodeLevel,
          rootUri: parsedUri?.rootUri,
        });
        const refs = typeof args.range === 'string' ? parseReferences(args.range, caps) : undefined;
        const selection = refs?.length === 1 ? fixedSelection(refs[0]!) : undefined;
        const worksheetReferences = selection ? undefined : refs;
        if (typeof service.exportResource !== 'function') {
          throw new HostDocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'The document exporter is not available');
        }
        const assetLinkPrefix = outputPlan.kind === 'file' && outputPlan.assets.enabled && outputPlan.assets.externalDir
          ? computeAssetLinkPrefix(resolve(cwd, outputPlan.rawOutput!), resolve(cwd, outputPlan.assets.externalDir))
          : 'assets';
        const evidenceLinkPrefix = outputPlan.kind === 'file' && outputPlan.evidence.enabled && outputPlan.evidence.externalDir
          ? computeAssetLinkPrefix(resolve(cwd, outputPlan.rawOutput!), resolve(cwd, outputPlan.evidence.externalDir))
          : 'evidence';

        operation.stage('export');
        const prepared = await service.exportResource({
          source,
          recoveryMode,
          format: sourceFormat,
          workspace,
          signal: operation.signal,
          exportFormat: format,
          selection,
          worksheetReferences,
          pages,
          dpi: args.dpi,
          recalculate: args.recalculate,
          content,
          ...(supportsAssets(format) ? { include_assets: outputPlan.assets.enabled } : {}),
          includeEvidence: outputPlan.evidence.enabled,
          assetLinkPrefix,
          evidenceLinkPrefix,
          resourceUri: parsedUri?.canonicalUri ?? resource?.uri ?? (isDocioPath(args.file_path) ? args.file_path : undefined),
        });
        if (prepared.source.displayPath !== source.path) {
          throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Export source did not match the authorized path');
        }
        assertResourceVersion(args.file_path, prepared.source);
        await assertSourceVersion(source, operation.signal);
        ctx.emit('fs/observed', target, { kind: 'present', version: source.version as FsVersion }, operation.exec);
        protectedTargets.add(target.targetKey);
        const visibleImageUnits = prepared.alerts.length && exec.parent === undefined && exec.agent
          ? disclosure?.planDisclosure(exec.agent, prepared.source.mount, prepared.source.version, route ?? 'reading.txt', {
            isDocumentReading: false, targetDpi: caps.renderDpi,
          }).visibleImageUnits : undefined;
        const receipt = await publishExport(ctx, operation.exec, {
          source,
          workspace,
          prepared,
          outputPlan,
          imageGuidance: { visibleImageUnits, imageLimit: imageHintLimit(ctx, caps), allowImageGuidance },
          assertFresh: () => assertSourceVersion(source, operation.signal),
        });
        rememberExportWorkspace(receipt, workspace);
        return receipt;
      } catch (error) {
        throw toHostError(operation.error(error), { args, tool: 'export', allowImageGuidance });
      } finally {
        operation.close();
      }
    }),
  };
}
