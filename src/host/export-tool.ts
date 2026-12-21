import type { Context } from '@deepseek-ai/cordis';
import type { JsonSchemaNode, ToolDefinition } from '@deepseek-ai/dsh-tools';
import type { AdapterRuntime } from './adapter-runtime.js';
import type { ExportResult } from '../export/types.js';
import { renderExportText } from '../presentation/export.js';
import { EXPORT_PARAMETER_DESCRIPTIONS, EXPORT_TOOL_DESCRIPTION } from '../presentation/guidance.js';
import { executeQueryExport, exportCallPresentation } from './query-export.js';
import type { SessionDisclosureTracker } from './session-disclosure.js';
import { exportArguments, exportSdkSchema } from './schemas.js';

export function createExportDefinition(
  ctx: Context,
  runtime: AdapterRuntime,
  protectedTargets: Set<string>,
  canUseImageTool?: (exec: import('@deepseek-ai/dsh-tools').ToolRunContext) => boolean,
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
        query: { ...properties.query, description: EXPORT_PARAMETER_DESCRIPTIONS.query },
        format: { ...properties.format, description: EXPORT_PARAMETER_DESCRIPTIONS.format },
        output: { ...properties.output, description: EXPORT_PARAMETER_DESCRIPTIONS.output },
        dpi: { ...properties.dpi, description: EXPORT_PARAMETER_DESCRIPTIONS.dpi },
        assets: { ...properties.assets, description: EXPORT_PARAMETER_DESCRIPTIONS.assets },
        evidence: { ...properties.evidence, description: EXPORT_PARAMETER_DESCRIPTIONS.evidence },
      },
    },
    output: {
      schema: exportSdkSchema,
      render: (args, output) => {
        const value = output as unknown as ExportResult;
        const outputArg = (args as { output?: unknown })?.output;
        const target = outputArg === undefined ? 'managed' : value.delivery === 'file' ? 'file' : 'directory';
        return [{ type: 'text', text: renderExportText(value, target) }];
      },
      presentationMeta: (_args, value) => value,
    },
    isConcurrencySafe: () => false,
    presentCall: input => exportCallPresentation(input),
    execute: runtime.bind(async ({ service, caps }, input, exec) => {
      const allowImageGuidance = canUseImageTool ? canUseImageTool(exec) : true;
      return executeQueryExport({
        ctx,
        service,
        caps,
        protectedTargets,
        ...(disclosure !== undefined ? { disclosure } : {}),
        allowImageGuidance,
      }, input, exec);
    }),
  };
}
