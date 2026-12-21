import type { Context } from '@deepseek-ai/cordis';
import type { ContentBlock } from '@deepseek-ai/dsh-llm';
import type { ToolDefinition, ToolRunContext } from '@deepseek-ai/dsh-tools';
import { validateJsonSchemaValue } from '@deepseek-ai/dsh-tools';
import type { JsonValue } from '@deepseek-ai/dsh-util-values';
import type { AdapterCaps } from '../config.js';
import type { AdapterRuntime } from './adapter-runtime.js';
import { assertDocioInvariants, assertDocioRead } from '../contracts.js';
import { READ_PARAMETER_DESCRIPTIONS, readLimitDescription, READ_TOOL_DESCRIPTION, SYSTEM_PROMPT_GUIDANCE } from '../presentation/guidance.js';
import { groupLines } from '../view/result.js';
import { readCardWindow } from '../presentation/read-card.js';
import { presentationMeta } from '../presentation/meta.js';
import { renderNavigation } from '../presentation/navigation.js';
import { renderText } from '../presentation/text.js';
import type { WorkspaceServices } from '../workspace-services.js';
import type { SessionDisclosureTracker } from './session-disclosure.js';
import { toHostError } from './errors.js';
import { executeQueryRead } from './query-read.js';
import { readArguments, readTextSchema } from './schemas.js';
import { isRecord } from './values.js';
import { renderView } from '../presentation/view.js';
import type { TextResult } from '../presentation/reading.js';

export interface ReadToolDeps {
  ctx: Context;
  service: WorkspaceServices;
  protectedTargets: Set<string>;
  caps: AdapterCaps;
  canUseImageTool?: (exec: ToolRunContext) => boolean;
  disclosure?: SessionDisclosureTracker;
}

function renderValue(value: unknown): ContentBlock[] {
  try {
    const read = assertDocioRead(value);
    if (read.kind === 'docio-image') throw new TypeError('read returned an unexpected image result.');
    const text = read.kind === 'docio-view' ? renderView(read)
      : read.kind === 'docio-text' ? renderText(read) : renderNavigation(read);
    return [{ type: 'text', text }];
  } catch (error) {
    if (process.env.DOCIO_DEBUG_RENDER) console.error('read output render failed:', error, JSON.stringify(value).slice(0, 4000));
    throw toHostError(error);
  }
}

function queryTitle(input: unknown): string {
  if (!isRecord(input)) return 'Read';
  if (typeof input.resume === 'string') return 'Resume read';
  return 'Read ' + (typeof input.query === 'string' ? input.query.trim().slice(0, 120) : '');
}

function presentReadCall(input: unknown, original: ToolDefinition) {
  if (!isRecord(input)) return original.presentCall?.(input);
  const query = typeof input.query === 'string' ? input.query.trim() : '';
  if (typeof input.resume === 'string') {
    return { card: 'generic' as const, title: 'Resume read' + (typeof input.limit === 'number' ? ` (limit ${input.limit})` : ''), kind: 'read' as const, locations: [] };
  }
  const details: string[] = [];
  if (typeof input.limit === 'number') details.push(`limit ${input.limit}`);
  const title = queryTitle(input) + (details.length ? ' (' + details.join(', ') + ')' : '');
  const path = query.split(/\s*\|\s*|[;()]/u, 1)[0]?.trim().replace(/^['"]|['"]$/gu, '') ?? '';
  return {
    card: 'generic' as const, title, kind: 'read' as const,
    ...(path ? { locations: [{ path }] } : {}),
  };
}

export function createReadDefinition(
  ctx: Context,
  original: ToolDefinition,
  runtime: AdapterRuntime,
  protectedTargets: Set<string>,
  canUseImageTool?: (exec: ToolRunContext) => boolean,
  disclosure?: SessionDisclosureTracker,
): ToolDefinition {
  const parameters = {
    ...readArguments,
    properties: Object.fromEntries(Object.entries(readArguments.properties)
      .map(([name, schema]) => [name, {
        ...schema,
        description: name === 'limit'
          ? readLimitDescription(runtime.caps.readLimit)
          : (READ_PARAMETER_DESCRIPTIONS as Record<string, string>)[name],
      }])),
  };
  return {
    ...original,
    host: undefined,
    guidance: { ...original.guidance, order: 'TOOL_READ', text: SYSTEM_PROMPT_GUIDANCE },
    description: READ_TOOL_DESCRIPTION,
    parameters,
    isConcurrencySafe: input => {
      if (validateJsonSchemaValue(parameters as unknown as import('@deepseek-ai/dsh-tools').JsonSchemaNode, input).length > 0) {
        return false;
      }
      // A query may expand to several files and versions; until the source list
      // is frozen the host schedules the call conservatively.
      return false;
    },
    output: {
      schema: readTextSchema,
      render: (_args, value) => renderValue(value),
      presentationMeta: (_args, value) => {
        const read = assertDocioInvariants(value as unknown as TextResult);
        if (read.kind !== 'docio-view') return presentationMeta(read);
        const groups = groupLines(read);
        const flat = { path: read.path, ...readCardWindow(groups) };
        const extra = !read.source && typeof original.output.presentationMeta === 'function'
          ? original.output.presentationMeta({ file_path: read.path }, flat)
          : undefined;
        return {
          ...(isRecord(extra) ? extra : {}),
          ...flat,
          docio: { kind: read.kind, mode: read.mode, ...(read.query ? { query: read.query } : {}), groups, window: read.window },
        } as unknown as JsonValue;
      },
    },
    presentCall: input => presentReadCall(input, original),
    presentResult: (input, result) => {
      if (!isRecord(input) || (typeof input.query !== 'string' && typeof input.resume !== 'string')) return undefined;
      const legacy = original.presentResult?.({}, result);
      if (legacy) return legacy;
      const record = result as unknown as { isError?: boolean; meta?: unknown; content?: ContentBlock[] };
      if (record.isError || !isRecord(record.meta)) return undefined;
      const meta = record.meta;
      if (typeof meta.path !== 'string' || typeof meta.offset !== 'number'
        || typeof meta.totalLines !== 'number' || !Array.isArray(meta.lines)) return undefined;
      return {
        card: 'read' as const, path: meta.path, offset: meta.offset, lines: meta.lines, totalLines: meta.totalLines,
        ...(typeof meta.lang === 'string' ? { lang: meta.lang } : {}),
        content: (record.content ?? []).filter(block => block.type === 'text'),
      };
    },
    execute: runtime.bind(({ service, caps }, input, exec) => executeQueryRead(
      { ctx, service, protectedTargets, caps, canUseImageTool, disclosure }, input, exec)),
    finalizeContent: (exec, result) => {
      disclosure?.commitDelivered(exec.token, exec.callId, exec.parent, result.isError, result.content);
      return undefined;
    },
  };
}
