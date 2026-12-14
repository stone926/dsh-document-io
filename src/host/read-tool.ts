import type { Context } from '@deepseek-ai/cordis';
import type { FsVersion } from '@deepseek-ai/dsh-fs';
import type { ContentBlock } from '@deepseek-ai/dsh-llm';
import type { ToolDefinition, ToolRunContext } from '@deepseek-ai/dsh-tools';
import { validateJsonSchemaValue } from '@deepseek-ai/dsh-tools';
import type { JsonValue } from '@deepseek-ai/dsh-util-values';
import type { AdapterCaps } from '../config.js';
import type { AdapterRuntime } from './adapter-runtime.js';
import { assertDocioInvariants, assertDocioRead, readSchema } from '../contracts.js';
import type { ImageReadResult } from '../resource-types.js';
import { docioImageContent } from '../presentation/image.js';
import { READ_PARAMETER_DESCRIPTIONS, readLimitDescription, READ_TOOL_DESCRIPTION, SYSTEM_PROMPT_GUIDANCE } from '../presentation/guidance.js';
import { readCardWindow } from '../presentation/read-card.js';
import { presentationMeta } from '../presentation/meta.js';
import { renderNavigation } from '../presentation/navigation.js';
import { renderText } from '../presentation/text.js';
import type { DocumentDisclosureFlags } from '../presentation/window.js';
import type { WorkspaceServices } from '../workspace-services.js';
import { HostDocumentError, toHostError } from './errors.js';
import { imageHintLimit, renderDocumentImage } from './image-tool.js';
import { parseReadRequest, type ReadRequest } from './request.js';
import { planReadWithChangeNotice } from './read-change.js';
import { readArgumentsV6 } from './schemas.js';
import type { SessionDisclosureTracker } from './session-disclosure.js';
import { assertResourceVersion, assertSourceVersion, callingWorkspace, deadline, resolveReadSource } from './source.js';
import { isRecord } from './values.js';
import type { TextQuery } from '../view/plan.js';
import { imageSpec } from '../view/image-spec.js';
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
  originalImage?: ToolDefinition;
  canReadOriginalImage?: (exec: ToolRunContext) => boolean;
  disclosure?: SessionDisclosureTracker;
}

type NativeTools = Pick<ReadTool, 'original' | 'originalImage'>;
function nativeOwner(tool: NativeTools, value: unknown): ToolDefinition {
  return isRecord(value) && value.image && tool.originalImage ? tool.originalImage : tool.original;
}

function isDocioValue(value: unknown): boolean {
  return isRecord(value) && typeof value.kind === 'string' && value.kind.startsWith('docio-');
}

function renderValue(tool: NativeTools, args: unknown, value: JsonValue): ContentBlock[] {
  if (!isDocioValue(value)) return nativeOwner(tool, value).output.render(args, value);
  try {
    const read = assertDocioRead(value);
    if (read.kind === 'docio-image') return docioImageContent(read);
    const text = read.kind === 'docio-view' ? renderView(read) : read.kind === 'docio-text' ? renderText(read) : renderNavigation(read);
    return [{ type: 'text', text }];
  } catch (error) {
    throw toHostError(error);
  }
}

async function readText(
  tool: ReadTool,
  request: Extract<ReadRequest, { kind: 'document-text' | 'ordinary-text' }>,
  exec: ToolRunContext,
): Promise<TextResult> {
  const { args, plan: view } = request;
  const { ctx, service, caps } = tool;
  const recoveryMode = service.config?.recoveryMode ?? caps.recoveryMode;
  const operation = deadline(exec, caps.totalTimeoutMs);
  const window = { signal: operation.signal, caps, limit: args.limit, resume: args.resume,
    defaultReading: args.lines === undefined && args.pages === undefined && args.limit === undefined };
  if (request.kind === 'ordinary-text') {
    try {
      return await withTextResource(ctx, operation.exec, args.file_path, view, caps, async resources => {
        const value = await deliverWindow({ kind: 'sequence', resources, plan: view }, window);
        assertDocioRead(value);
        return value;
      });
    } catch (error) {
      throw toHostError(operation.error(error), { args });
    } finally {
      operation.close();
    }
  }
  const { format } = request;
  const canRestart = view.operation.kind === 'text' && !args.resume && !request.isResource
    && view.lines[0]!.start === 1;
  const isPtcChild = exec.parent !== undefined;
  const disclosureAgent = isPtcChild ? undefined : exec.agent;
  const isExplicitVersion = request.parsedResource?.version !== undefined;
  const deferConsume = exec.token !== undefined && !isPtcChild;
  let sourcePath: string | undefined;
  let sourceFormat = format;
  const prepare = async () => {
    sourcePath = undefined;
    sourceFormat = format;
    operation.stage('authorize');
    const { source, target, resource } = await resolveReadSource(ctx, operation.exec, args.file_path, caps, service);
    sourcePath = source.path;
    sourceFormat = resource?.format ?? format;
    operation.stage('parse');
    const serviceArgs = {
      source,
      recoveryMode,
      format: sourceFormat ?? '',
      workspace: callingWorkspace(exec),
      modelRead: true as const,
      signal: operation.signal,
      resourceUri: request.isResource ? args.file_path : undefined,
    };
    let onConsumeChange: (() => void) | undefined;
    let usedDisclosure: DocumentDisclosureFlags | undefined;
    const value = await withDocumentView(service, serviceArgs, caps, view, window, binding =>
      planReadWithChangeNotice(service, serviceArgs.workspace, binding, operation.signal, notice => {
        usedDisclosure = disclosureFor(binding, notice, tool.disclosure, disclosureAgent, caps.renderDpi);
        usedDisclosure.imageLimit = imageHintLimit(ctx, caps);
        return deliverWindow(binding.view, { ...window, disclosure: usedDisclosure,
          summarizeRepetitions: window.defaultReading }, notice);
      }, async result => {
        assertDocioRead(result);
        if (!result.source) throw new TypeError('Missing document source');
        assertResourceVersion(args.file_path, result.source);
        await assertSourceVersion(source, operation.signal);
      }, {
        disclosure: tool.disclosure, agent: disclosureAgent, isExplicitVersion, deferConsume,
        onConsume: fn => { onConsumeChange = fn; },
      }));
    return { source, target, value, usedDisclosure, onConsumeChange };
  };
  try {
    const { source, target, value, usedDisclosure, onConsumeChange } = await prepare().catch(error => {
      if (canRestart && !operation.signal.aborted && isRecord(error) && error.code === 'DOCUMENT_SOURCE_CHANGED') {
        return prepare();
      }
      throw error;
    });
    if (tool.disclosure && disclosureAgent) {
      const pending = pendingReading(value, usedDisclosure, disclosureAgent, onConsumeChange);
      if (exec.token) tool.disclosure.registerPending(exec.token, pending);
      else tool.disclosure.commitDelivered(undefined, exec.callId, exec.parent, false,
        renderValue(tool, args, value as unknown as JsonValue), pending);
    }
    tool.protectedTargets.add(target.targetKey);
    ctx.emit('fs/observed', target, { kind: 'present', version: source.version as FsVersion }, operation.exec);
    return value;
  } catch (error) {
    throw toHostError(operation.error(error), { args, sourcePath, format: sourceFormat });
  } finally {
    operation.close();
  }
}

async function executeRead(tool: ReadTool, input: unknown, exec: ToolRunContext) {
  let request: ReadRequest;
  try {
    request = parseReadRequest(input, tool.caps);
  } catch (error) {
    throw toHostError(error, { args: isRecord(input) ? input : {} });
  }
  const { args } = request;
  if (request.kind === 'ordinary-image') {
    if (!tool.originalImage || tool.canReadOriginalImage && !tool.canReadOriginalImage(exec)) {
      throw new HostDocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'The native image reader is unavailable for this step');
    }
    return tool.originalImage.execute({ file_path: args.file_path }, exec);
  }
  if (request.kind === 'document-image') {
    return renderDocumentImage(tool.ctx, exec, tool.service, tool.protectedTargets, tool.caps, request, tool.disclosure);
  }
  return readText(tool, request, exec);
}

function readParameters(maxLimit: number) {
  const descriptions: Record<string, string> = { ...READ_PARAMETER_DESCRIPTIONS, limit: readLimitDescription(maxLimit) };
  return {
    ...readArgumentsV6,
    properties: Object.fromEntries(Object.entries(readArgumentsV6.properties)
      .map(([name, schema]) => [name, { ...schema, description: descriptions[name] }])),
  };
}

function presentDocumentReadCall(input: unknown, original: ToolDefinition) {
  const args = isRecord(input) ? input as Partial<TextQuery> : {};
  const file = typeof args.file_path === 'string' ? args.file_path : '';
  if (!args.lines && !args.find && !args.range && !args.pages && !args.resume && !args.recalculate
    && (!args.view || args.view === 'text' || args.view === 'auto')) return original.presentCall?.(input);
  const details: string[] = [];
  if (typeof args.pages === 'string') details.push('pages ' + args.pages.trim());
  if (typeof args.range === 'string') details.push(args.range);
  if (Array.isArray(args.range)) details.push(args.range.join(', '));
  if (typeof args.lines === 'string') details.push('lines ' + args.lines);
  if (args.recalculate) details.push('recalculated');
  const image = imageSpec(args.view);
  if (image?.dpi) details.push(image.dpi + ' DPI');
  const find = args.find;
  const spec = typeof find === 'string' || isRecord(find) ? describeFind(find) : undefined;
  const query = spec?.pattern;
  if (spec?.normalize) details.push('normalized');
  if (spec?.field) details.push(spec.field);
  const title = image ? 'Render ' + file : args.view === 'outline' ? 'Outline ' + file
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
  originalImage?: ToolDefinition,
  canReadOriginalImage?: (exec: ToolRunContext) => boolean,
  disclosure?: SessionDisclosureTracker,
): ToolDefinition {
  const tool = { ctx, original, protectedTargets, originalImage, canReadOriginalImage, disclosure };
  const nativeSchemas = originalImage ? [originalImage.output.schema] : [];
  const parameters = readParameters(runtime.caps.readLimit);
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
      if (!original.isConcurrencySafe) return true;
      const args = input as Partial<TextQuery>;
      return original.isConcurrencySafe({ file_path: args.file_path });
    },
    output: {
      ...original.output,
      schema: { oneOf: [...nativeSchemas, ...readSchema.oneOf] },
      render: (args, value) => renderValue(tool, args, value),
      presentationMeta: (args, value) => {
        if (isDocioValue(value)) {
          const read = assertDocioInvariants(value as unknown as TextResult | ImageReadResult);
          if (read.kind !== 'docio-view') return presentationMeta(read);
          const flat = { path: read.path, ...readCardWindow(read.groups) };
          const meta = !read.source && original.output.presentationMeta?.(args, flat);
          return {
            ...(isRecord(meta) ? meta : flat),
            docio: { kind: read.kind, mode: read.mode, groups: read.groups, window: read.window },
          } as unknown as JsonValue;
        }
        return nativeOwner(tool, value).output.presentationMeta?.(args, value) ?? null;
      },
    },
    presentCall: input => presentDocumentReadCall(input, original),
    presentResult: (args, result) => {
      if (isRecord(result.meta) && isRecord(result.meta.docio)) {
        const kind = result.meta.docio.kind;
        return kind === 'docio-text' || kind === 'docio-search' || kind === 'docio-outline' || kind === 'docio-view'
          ? original.presentResult?.(args, result) : undefined;
      }
      return originalImage?.presentResult?.(args, result) ?? original.presentResult?.(args, result);
    },
    execute: runtime.bind(({ service, caps }, input, exec) => executeRead({ ...tool, service, caps }, input, exec)),
    finalizeContent: (exec, result) => {
      tool.disclosure?.commitDelivered(exec.token, exec.callId, exec.parent, result.isError, result.content);
      return undefined;
    },
  };
}
