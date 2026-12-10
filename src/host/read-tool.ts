import type { Context } from '@deepseek-ai/cordis';
import type { FsVersion } from '@deepseek-ai/dsh-fs';
import type { ContentBlock } from '@deepseek-ai/dsh-llm';
import type { ToolDefinition, ToolRunContext } from '@deepseek-ai/dsh-tools';
import { validateJsonSchemaValue } from '@deepseek-ai/dsh-tools';
import type { JsonValue } from '@deepseek-ai/dsh-util-values';
import type { AdapterCaps } from '../config.js';
import { assertDocioInvariants, assertDocioRead } from '../contracts.js';
import type { DocioNavigationValue, DocioTextValue } from '../read-window-types.js';
import type { ImageReadResult, SourceChangeNotice } from '../resource-types.js';
import { docioImageContent } from '../presentation/image.js';
import { READ_PARAMETER_DESCRIPTIONS, readLimitDescription, readToolDescription } from '../presentation/guidance.js';
import { isDocumentReading } from '../presentation/header.js';
import { presentationMeta } from '../presentation/meta.js';
import { renderNavigation } from '../presentation/navigation.js';
import { planOutline } from '../presentation/outline.js';
import { planSearch } from '../presentation/search.js';
import { renderText } from '../presentation/text.js';
import { planWindow } from '../presentation/window.js';
import type { WorkspaceServices } from '../workspace-services.js';
import { HostDocumentError, toHostError } from './errors.js';
import { renderDocumentImage } from './image-tool.js';
import { parseReadRequest, type ReadRequest, type ToolArgs } from './request.js';
import { planReadWithChangeNotice } from './read-change.js';
import { readArgumentsV5, readV5Schema } from './schemas.js';
import type { SessionDisclosureTracker } from './session-disclosure.js';
import { assertResourceVersion, assertSourceVersion, callingWorkspace, deadline, documentFormat, looksLikeDocioPath, resolveReadSource } from './source.js';
import { isRecord } from './values.js';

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

function nativeOwner(tool: ReadTool, value: unknown): ToolDefinition {
  return isRecord(value) && value.image && tool.originalImage ? tool.originalImage : tool.original;
}

function isDocioValue(value: unknown): boolean {
  return isRecord(value) && typeof value.kind === 'string' && value.kind.startsWith('docio-');
}

function renderValue(tool: ReadTool, args: unknown, value: JsonValue): ContentBlock[] {
  if (!isDocioValue(value)) return nativeOwner(tool, value).output.render(args, value);
  try {
    const read = assertDocioRead(value);
    if (read.kind === 'docio-image') return docioImageContent(read);
    const text = read.kind === 'docio-text' ? renderText(read) : renderNavigation(read);
    return [{ type: 'text', text }];
  } catch (error) {
    throw toHostError(error);
  }
}

function authorizedReading<T extends { source: { displayPath: string }; lines: readonly unknown[] }>(
  candidate: T, path: string,
): T {
  if (!candidate?.source || !Array.isArray(candidate.lines)) throw new TypeError('Invalid reading candidate.');
  if (candidate.source.displayPath !== path) {
    throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL',
      'Document reader source path did not match the authorized provider path');
  }
  return candidate;
}

async function readText(
  tool: ReadTool,
  request: Extract<ReadRequest, { isResource: boolean }>,
  exec: ToolRunContext,
): Promise<DocioTextValue | DocioNavigationValue> {
  const { args, format, selection } = request;
  const { ctx, service, caps } = tool;
  const recoveryMode = service.config?.recoveryMode ?? caps.recoveryMode;
  const operation = deadline(exec, caps.totalTimeoutMs);
  const canRestart = request.kind === 'document-text' && !request.isResource
    && (args.offset ?? 1) === 1;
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
      offset: args.offset ?? 1,
      limit: args.limit,
      page: request.page,
      recalculate: request.recalculate,
      selection,
      resourceUri: request.isResource ? args.file_path : undefined,
    };
    const plan = {
      explicitLimit: args.limit, targetBytes: caps.documentReadBytes,
      maxBytes: caps.readMaxBytes, offset: serviceArgs.offset, signal: operation.signal,
    };
    const complete = <T extends DocioTextValue | DocioNavigationValue>(
      candidate: Parameters<typeof planReadWithChangeNotice>[2],
      planner: (notice: SourceChangeNotice) => T | Promise<T>,
    ) => planReadWithChangeNotice(service, serviceArgs.workspace, candidate, operation.signal, planner, async result => {
      assertDocioRead(result);
      assertResourceVersion(args.file_path, result.source);
      await assertSourceVersion(source, operation.signal);
    });
    let value: DocioTextValue | DocioNavigationValue;
    if (request.kind === 'document-search' || request.kind === 'document-outline') {
      const frozen = authorizedReading(await service.readNavigation(serviceArgs), source.path);
      const shouldDisclose = !isDocumentReading(frozen)
        || (tool.disclosure?.shouldDisclose(exec.agent, frozen.source.mount, frozen.source.version, frozen.route) ?? true);
      value = await complete(frozen, notice => {
        const discloseDocument = Boolean(notice.sourceChanged) || shouldDisclose;
        return request.kind === 'document-search'
          ? planSearch({ ...frozen, ...notice }, { ...plan, pattern: request.pattern, discloseDocument })
          : planOutline({ ...frozen, ...notice }, { ...plan, discloseDocument });
      });
    } else {
      const candidate = authorizedReading(await service.readResource(serviceArgs), source.path);
      const shouldDisclose = !isDocumentReading(candidate)
        || (tool.disclosure?.shouldDisclose(exec.agent, candidate.source.mount, candidate.source.version, candidate.route) ?? true);
      value = await complete(candidate, notice => {
        const discloseDocument = Boolean(notice.sourceChanged) || shouldDisclose;
        return planWindow({ ...candidate, ...notice }, { ...plan, discloseDocument });
      });
    }
    return { source, target, value };
  };
  try {
    const { source, target, value } = await prepare().catch(error => {
      if (canRestart && !operation.signal.aborted && isRecord(error) && error.code === 'DOCUMENT_SOURCE_CHANGED') {
        return prepare();
      }
      throw error;
    });
    if (isDocumentReading(value) && value.documentDisclosure !== 'compact') {
      tool.disclosure?.markDisclosed(exec.agent, value.source.mount, value.source.version, value.route);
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
  if (request.kind === 'ordinary-text') return tool.original.execute(args, exec);
  if (request.kind === 'ordinary-image') {
    if (!tool.originalImage || tool.canReadOriginalImage && !tool.canReadOriginalImage(exec)) {
      throw new HostDocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'The native image reader is unavailable for this step');
    }
    return tool.originalImage.execute({ file_path: args.file_path }, exec);
  }
  if (request.kind === 'document-image') {
    return renderDocumentImage(tool.ctx, exec, tool.service, tool.protectedTargets, tool.caps, args, request.selection, request.pagesSelection, request.dpi);
  }
  if (request.kind === 'document-text' || request.kind === 'document-search' || request.kind === 'document-outline') {
    return readText(tool, request, exec);
  }
}

function readParameters(maxLimit: number) {
  const descriptions: Record<string, string> = { ...READ_PARAMETER_DESCRIPTIONS, limit: readLimitDescription(maxLimit) };
  return {
    ...readArgumentsV5,
    properties: Object.fromEntries(Object.entries(readArgumentsV5.properties)
      .map(([name, schema]) => [name, { ...schema, description: descriptions[name] }])),
  };
}

function presentDocumentReadCall(input: unknown, original: ToolDefinition) {
  const args = isRecord(input) ? input as Partial<ToolArgs> : {};
  const file = typeof args.file_path === 'string' ? args.file_path : '';
  const hasDocArgs = args.view === 'image' || args.view === 'outline'
    || (typeof args.pattern === 'string' && args.pattern.trim().length > 0)
    || (typeof args.pages === 'string' && args.pages.trim().length > 0)
    || (typeof args.sheet === 'string' && args.sheet.trim().length > 0)
    || (typeof args.dpi === 'number' && Number.isSafeInteger(args.dpi))
    || args.recalculate === true;
  if (!hasDocArgs) {
    return original.presentCall?.(input);
  }
  const location = file ? { locations: [{ path: file }] } : {};
  if (args.view === 'image') {
    const parts: string[] = [];
    if (typeof args.pages === 'string' && args.pages.trim()) parts.push(`pages ${args.pages.trim()}`);
    if (typeof args.sheet === 'string' && args.sheet.trim()) {
      parts.push(typeof args.range === 'string' && args.range.trim()
        ? `sheet "${args.sheet}" ${args.range.trim()}`
        : `sheet "${args.sheet}"`);
    }
    if (typeof args.dpi === 'number' && Number.isSafeInteger(args.dpi)) parts.push(`${args.dpi} DPI`);
    const suffix = parts.length ? ` (${parts.join(', ')})` : '';
    return { card: 'generic' as const, title: `Render ${file}${suffix}`, kind: 'read' as const, ...location };
  }
  if (args.view === 'outline') {
    return { card: 'generic' as const, title: `Outline ${file}`, kind: 'read' as const, ...location };
  }
  if (typeof args.pattern === 'string' && args.pattern.trim()) {
    const query = args.pattern.trim().slice(0, 60);
    return { card: 'generic' as const, title: `Search ${file} for "${query}"`, kind: 'read' as const, ...location };
  }
  if (!documentFormat(file) && !looksLikeDocioPath(file)) {
    return original.presentCall?.(input);
  }
  const details: string[] = [];
  if (args.recalculate === true) details.push('recalculated');
  if (typeof args.pages === 'string' && args.pages.trim()) details.push(`pages ${args.pages.trim()}`);
  if (typeof args.sheet === 'string' && args.sheet.trim()) {
    details.push(typeof args.range === 'string' && args.range.trim()
      ? `sheet "${args.sheet}" ${args.range.trim()}`
      : `sheet "${args.sheet}"`);
  }
  const suffix = details.length ? ` (${details.join(', ')})` : '';
  return { card: 'generic' as const, title: `Read ${file}${suffix}`, kind: 'read' as const, ...location };
}

export function createReadDefinition(
  ctx: Context,
  original: ToolDefinition,
  service: WorkspaceServices,
  protectedTargets: Set<string>,
  caps: AdapterCaps,
  originalImage?: ToolDefinition,
  canReadOriginalImage?: (exec: ToolRunContext) => boolean,
  disclosure?: SessionDisclosureTracker,
): ToolDefinition {
  const tool = { ctx, original, service, protectedTargets, caps, originalImage, canReadOriginalImage, disclosure };
  const nativeSchemas = [original.output.schema, ...(originalImage ? [originalImage.output.schema] : [])];
  const parameters = readParameters(caps.readLimit);
  return {
    ...original,
    description: readToolDescription(original.description, true),
    parameters,
    isConcurrencySafe: input => {
      if (validateJsonSchemaValue(parameters as unknown as import('@deepseek-ai/dsh-tools').JsonSchemaNode, input).length > 0) {
        return false;
      }
      if (!original.isConcurrencySafe) return true;
      const args = input as Partial<ToolArgs>;
      return original.isConcurrencySafe({ file_path: args.file_path });
    },
    output: {
      ...original.output,
      schema: { oneOf: [...nativeSchemas, ...readV5Schema.oneOf] },
      render: (args, value) => renderValue(tool, args, value),
      presentationMeta: (args, value) => {
        if (isDocioValue(value)) {
          const read = assertDocioInvariants(value as unknown as DocioTextValue | DocioNavigationValue | ImageReadResult);
          return presentationMeta(read);
        }
        return nativeOwner(tool, value).output.presentationMeta?.(args, value) ?? null;
      },
    },
    presentCall: input => presentDocumentReadCall(input, original),
    presentResult: (args, result) => {
      if (isRecord(result.meta) && isRecord(result.meta.docio)) {
        const kind = result.meta.docio.kind;
        return kind === 'docio-text' || kind === 'docio-search' || kind === 'docio-outline'
          ? original.presentResult?.(args, result) : undefined;
      }
      return originalImage?.presentResult?.(args, result) ?? original.presentResult?.(args, result);
    },
    execute: (input, exec) => executeRead(tool, input, exec),
  };
}
