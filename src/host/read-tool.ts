import { isOfficeFormat } from '../document-formats.js';
import type { Context } from '@deepseek-ai/cordis';
import type { FsVersion } from '@deepseek-ai/dsh-fs';
import type { ContentBlock } from '@deepseek-ai/dsh-llm';
import type { ToolDefinition, ToolRunContext } from '@deepseek-ai/dsh-tools';
import { HostUnsupportedError, validateJsonSchemaValue } from '@deepseek-ai/dsh-tools';
import type { JsonValue } from '@deepseek-ai/dsh-util-values';
import type { AdapterCaps } from '../config.js';
import type { AdapterRuntime } from './adapter-runtime.js';
import { assertDocioInvariants, assertDocioRead } from '../contracts.js';
import {
  NATIVE_READ_PARAMETER_DESCRIPTIONS,
  READ_PARAMETER_DESCRIPTIONS,
  readLimitDescription,
  readToolDescription,
  SYSTEM_PROMPT_GUIDANCE,
} from '../presentation/guidance.js';
import { groupLines, type ViewResult } from '../view/result.js';
import { readCardWindow } from '../presentation/read-card.js';
import { presentationMeta } from '../presentation/meta.js';
import { cachedContentBlocks, disclosureRecord } from '../presentation/disclosure.js';
import { renderNavigation } from '../presentation/navigation.js';
import { renderText } from '../presentation/text.js';
import type { DocumentDisclosureFlags } from '../presentation/window.js';
import type { WorkspaceServices } from '../workspace-services.js';
import { toHostError } from './errors.js';
import { imageHintLimit } from './image-tool.js';
import { parseReadRequest, type ReadRequest } from './request.js';
import { planReadWithChangeNotice } from './read-change.js';
import { readArguments, readTextSchema } from './schemas.js';
import type { SessionDisclosureTracker } from './session-disclosure.js';
import { assertResourceVersion, assertSourceVersion, deadline, requireWorkingDirectory, resolveReadSource } from './source.js';
import { isRecord } from './values.js';
import type { TextQuery, ViewPlan } from '../view/plan.js';
import { describeFind } from '../view/find.js';
import { withDocumentView } from '../view/reading.js';
import { deliverWindow, type TextResult } from '../presentation/reading.js';
import { disclosureFor, pendingReading } from './read-disclosure.js';
import { withTextResource } from './text-resource.js';
import { renderView } from '../presentation/view.js';

interface ReadTool {
  ctx: Context;
  original: ToolDefinition;
  service: WorkspaceServices;
  protectedTargets: Set<string>;
  caps: AdapterCaps;
  declaredProperties: Record<string, unknown>;
  canUseImageTool?: (exec: ToolRunContext) => boolean;
  disclosure?: SessionDisclosureTracker;
}

function renderValue(value: unknown): ContentBlock[] {
  try {
    const read = assertDocioRead(value);
    if (read.kind === 'docio-image') throw new TypeError('read returned an unexpected image result.');
    return cachedContentBlocks(read, item => {
      const text = item.kind === 'docio-view' ? renderView(item) : item.kind === 'docio-text' ? renderText(item) : renderNavigation(item);
      return [{ type: 'text', text }];
    });
  } catch (error) {
    throw toHostError(error);
  }
}

async function readRemotePlainText(
  original: ToolDefinition,
  args: TextQuery,
  view: ViewPlan,
  caps: AdapterCaps,
  exec: ToolRunContext,
): Promise<ViewResult> {
  if (view.operation.kind !== 'text' || args.resume !== undefined || view.lines.length !== 1) {
    throw new HostUnsupportedError('read', exec.host!.id);
  }
  const span = view.lines[0]!;
  const offset = span.start;
  const maxForSpan = span.end === Infinity ? caps.readLimit : Math.max(1, span.end - span.start + 1);
  const limit = Math.min(args.limit ?? caps.readLimit, maxForSpan);
  const native = await original.execute({ file_path: args.file_path, offset, limit }, exec) as {
    path: string;
    offset: number;
    lines: { number: number; text: string }[];
    totalLines: number;
  };
  const last = native.lines.at(-1)?.number ?? Math.max(0, offset - 1);
  const end = last >= native.totalLines || (span.end !== Infinity && last >= span.end);
  const stop: ViewResult['window']['stop'] = end ? 'end' : native.lines.length >= limit ? 'limit' : 'cap';
  const next = end
    ? null
    : {
        file_path: args.file_path,
        lines: span.end === Infinity ? `${last + 1}-` : `${last + 1}-${span.end}`,
        ...(args.limit !== undefined ? { limit: args.limit } : {}),
      };
  const value: ViewResult = {
    kind: 'docio-view',
    path: native.path,
    mode: 'text',
    notes: [],
    groups: [{ file_path: native.path, totalLines: native.totalLines, hints: [] }],
    lines: native.lines.map(line => ({ number: line.number, text: line.text, role: 'body' as const, group: 0 })),
    totalLines: native.totalLines,
    window: { stop, next },
  };
  assertDocioRead(value);
  return value;
}

async function readText(
  tool: ReadTool,
  request: ReadRequest,
  exec: ToolRunContext,
  allowImageGuidance: boolean,
): Promise<TextResult> {
  const { args, plan: view } = request;
  const { ctx, service, caps } = tool;
  const isPtcChild = exec.parent !== undefined;
  const recoveryMode = service.config?.recoveryMode ?? caps.recoveryMode;
  const operation = deadline(exec, caps.totalTimeoutMs);
  const window = { signal: operation.signal, caps, limit: args.limit, resume: args.resume,
    defaultReading: args.lines === undefined && args.pages === undefined && args.limit === undefined };
  if (request.kind === 'ordinary-text') {
    try {
      if (exec.host !== undefined) {
        return await readRemotePlainText(tool.original, args, view, caps, operation.exec);
      }
      return await withTextResource(ctx, operation.exec, args.file_path, view, caps, async resources => {
        const value = await deliverWindow({ kind: 'sequence', resources, plan: view }, window);
        assertDocioRead(value);
        return value;
      });
    } catch (error) {
      throw toHostError(operation.error(error), { args, tool: 'read', allowImageGuidance });
    } finally {
      operation.close();
    }
  }
  if (exec.host !== undefined) {
    operation.close();
    throw new HostUnsupportedError('read', exec.host.id);
  }
  const { format } = request;
  const canRestart = view.operation.kind === 'text' && !args.resume && !request.isResource
    && view.lines[0]!.start === 1;
  const isExplicitVersion = request.parsedResource?.version !== undefined;
  const deferConsume = exec.token !== undefined && !isPtcChild;
  let sourcePath: string | undefined;
  let sourceFormat = format;
  const prepare = async () => {
    sourcePath = undefined;
    sourceFormat = format;
    operation.stage('authorize');
    const workspace = await requireWorkingDirectory(ctx, operation.exec);
    const { source, target, resource } = await resolveReadSource(ctx, operation.exec, args.file_path, caps, service);
    sourcePath = source.path;
    sourceFormat = resource?.format ?? format;
    operation.stage('parse');
    const serviceArgs = {
      source,
      recoveryMode,
      format: sourceFormat ?? '',
      workspace,
      modelRead: true as const,
      signal: operation.signal,
      resourceUri: request.isResource ? args.file_path : undefined,
    };
    let onConsumeChange: (() => void) | undefined;
    let usedDisclosure: DocumentDisclosureFlags | undefined;
    const value = await withDocumentView(service, serviceArgs, caps, view, window, binding =>
      planReadWithChangeNotice(service, serviceArgs.workspace, binding, operation.signal, notice => {
        usedDisclosure = disclosureFor(binding, notice, tool.disclosure, exec.agent, caps.renderDpi, {
          fullMetadata: isPtcChild,
          token: isPtcChild ? undefined : exec.token,
        });
        usedDisclosure.imageLimit = imageHintLimit(ctx, caps);
        const format = binding.source.format;
        usedDisclosure.allowOffice = !isOfficeFormat(format)
          || service.forWorkspace?.(serviceArgs.workspace)?.officeHost?.available('renderImages') === true;
        usedDisclosure.allowImageGuidance = allowImageGuidance && usedDisclosure.allowOffice;
        return deliverWindow(binding.view, { ...window, disclosure: usedDisclosure,
          summarizeRepetitions: window.defaultReading && !isPtcChild }, notice);
      }, async result => {
        assertDocioRead(result);
        if (!result.source) throw new TypeError('Missing document source');
        assertResourceVersion(args.file_path, result.source);
        await assertSourceVersion(source, operation.signal);
      }, {
        disclosure: tool.disclosure, agent: exec.agent, token: isPtcChild ? undefined : exec.token,
        isExplicitVersion, readOnly: isPtcChild, deferConsume,
        onConsume: fn => { onConsumeChange = fn; },
      }));
    return { source, target, value, usedDisclosure, onConsumeChange };
  };
  try {
    const { source, target, value, onConsumeChange } = await prepare().catch(error => {
      if (canRestart && !operation.signal.aborted && isRecord(error) && error.code === 'DOCUMENT_SOURCE_CHANGED') {
        if (!isPtcChild) tool.disclosure?.releaseInFlight(exec.token);
        return prepare();
      }
      throw error;
    });
    if (tool.disclosure && !isPtcChild && exec.agent) {
      const pending = pendingReading(value, exec.agent, onConsumeChange);
      if (exec.token) tool.disclosure.registerPending(exec.token, pending);
      else tool.disclosure.commitDelivered(undefined, exec.callId, exec.parent, { content: renderValue(value) }, pending);
    }
    tool.protectedTargets.add(target.targetKey);
    ctx.emit('fs/observed', target, { kind: 'present', version: source.version as FsVersion }, operation.exec);
    return value;
  } catch (error) {
    if (!isPtcChild) tool.disclosure?.releaseInFlight(exec.token);
    throw toHostError(operation.error(error), { args, sourcePath, format: sourceFormat, tool: 'read', allowImageGuidance });
  } finally {
    operation.close();
  }
}

async function executeRead(tool: ReadTool, input: unknown, exec: ToolRunContext) {
  const allowImageGuidance = tool.canUseImageTool ? tool.canUseImageTool(exec) : true;
  const declared = exec.parent !== undefined ? readArguments.properties : tool.declaredProperties;
  let request: ReadRequest;
  try {
    request = parseReadRequest(input, tool.caps, { allowImageGuidance, declared });
  } catch (error) {
    throw toHostError(error, { args: isRecord(input) ? input : {}, tool: 'read', allowImageGuidance });
  }
  return readText(tool, request, exec, allowImageGuidance);
}

function readParameters(maxLimit: number, nativeMode: boolean) {
  const baseDescriptions = nativeMode ? NATIVE_READ_PARAMETER_DESCRIPTIONS : READ_PARAMETER_DESCRIPTIONS;
  const descriptions: Record<string, string> = { ...baseDescriptions, limit: readLimitDescription(maxLimit) };
  const entries = Object.entries(readArguments.properties)
    .filter(([name]) => !(nativeMode && name === 'cells'))
    .map(([name, schema]) => [name, { ...schema, description: descriptions[name] }]);
  return {
    ...readArguments,
    properties: Object.fromEntries(entries),
  };
}

function presentDocumentReadCall(input: unknown, original: ToolDefinition) {
  const args = isRecord(input) ? input as Partial<TextQuery> : {};
  const file = typeof args.file_path === 'string' ? args.file_path : '';
  if (!args.lines && !args.find && !args.range && !args.pages && !args.resume && !args.recalculate && !args.cells
    && (!args.view || args.view === 'text') && (!args.content || args.content === 'visible')) return original.presentCall?.(input);
  const details: string[] = [];
  if (args.content && args.content !== 'visible') details.push(args.content);
  if (typeof args.pages === 'string') details.push('pages ' + args.pages.trim());
  if (typeof args.range === 'string') details.push(args.range);
  if (Array.isArray(args.range)) details.push(args.range.join(', '));
  if (typeof args.lines === 'string') details.push('lines ' + args.lines);
  if (args.recalculate) details.push('recalculated');
  if (args.cells) details.push('cells');
  const find = args.find;
  const spec = typeof find === 'string' || isRecord(find) ? describeFind(find) : undefined;
  const query = spec?.pattern;
  if (spec?.normalize) details.push('normalized');
  if (spec?.field) details.push(spec.field);
  const title = args.view === 'outline' ? 'Outline ' + file
    : typeof query === 'string' ? 'Search ' + file + ' for "' + query.slice(0, 60) + '"' : 'Read ' + file;
  const suffix = details.length ? ' (' + details.join(', ') + ')' : '';
  const first = typeof args.lines === 'string' && /^(\d+)/u.exec(args.lines);
  const locations = file ? [{ path: file, ...(first && { line: Number(first[1]) }) }] : [];
  return { card: 'generic' as const, title: title + suffix, kind: 'read' as const, locations };
}

export function createReadDefinition(
  ctx: Context,
  original: ToolDefinition,
  runtime: AdapterRuntime,
  protectedTargets: Set<string>,
  canUseImageTool?: (exec: ToolRunContext) => boolean,
  disclosure?: SessionDisclosureTracker,
  nativeMode = false,
): ToolDefinition {
  const parameters = readParameters(runtime.caps.readLimit, nativeMode);
  const tool = { ctx, original, protectedTargets, canUseImageTool, disclosure, declaredProperties: parameters.properties };
  return {
    ...original,
    host: original.host ?? 'bound',
    guidance: { ...original.guidance, order: 'TOOL_READ', text: SYSTEM_PROMPT_GUIDANCE },
    description: readToolDescription(nativeMode),
    parameters,
    isConcurrencySafe: input => {
      if (validateJsonSchemaValue(parameters as unknown as import('@deepseek-ai/dsh-tools').JsonSchemaNode, input).length > 0) {
        return false;
      }
      if (!original.isConcurrencySafe) return true;
      const args = input as Partial<TextQuery>;
      return original.isConcurrencySafe({ file_path: args.file_path });
    },
    output: {
      schema: readTextSchema,
      render: (_args, value) => renderValue(value),
      presentationMeta: (args, value) => {
        const read = assertDocioInvariants(value as unknown as TextResult);
        if (read.kind !== 'docio-view') return presentationMeta(read);
        const groups = groupLines(read);
        const flat = { path: read.path, ...readCardWindow(groups) };
        const meta = !read.source && original.output.presentationMeta?.(args, flat);
        const disclosure = disclosureRecord(read);
        return {
          ...(isRecord(meta) ? meta : flat),
          docio: {
            kind: read.kind, mode: read.mode, groups, window: read.window,
            ...(disclosure ? { disclosure } : {}),
          },
        } as unknown as JsonValue;
      },
    },
    presentCall: input => presentDocumentReadCall(input, original),
    // The delivered body is content-only. The native read presenter still
    // extracts that body from its own envelope shape for the read card, so wrap
    // the body transiently here and never send the wrapper to the model.
    presentResult: (args, result) => {
      const direct = original.presentResult?.(args, result);
      if (direct) return direct;
      const block = result.content?.length === 1 ? result.content[0] : undefined;
      const text = block?.type === 'text' ? block.text : undefined;
      const path = isRecord(result.meta) && typeof result.meta.path === 'string' ? result.meta.path : undefined;
      if (text === undefined || path === undefined) return undefined;
      return original.presentResult?.(args, {
        ...result,
        content: [{ type: 'text', text: `<path>${path}</path>\n<type>file</type>\n<content>\n${text}\n</content>` }],
      });
    },
    execute: runtime.bind(({ service, caps }, input, exec) => executeRead({ ...tool, service, caps }, input, exec)),
    finalizeContent: (exec, result) => {
      tool.disclosure?.commitDelivered(exec.token, exec.callId, exec.parent, result);
      return undefined;
    },
  };
}
