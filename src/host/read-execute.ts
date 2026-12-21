import { isOfficeFormat } from '../document-formats.js';
import type { Context } from '@deepseek-ai/cordis';
import type { FsVersion } from '@deepseek-ai/dsh-fs';
import type { ToolRunContext } from '@deepseek-ai/dsh-tools';
import type { AdapterCaps } from '../config.js';
import { assertDocioRead } from '../contracts.js';
import type { WorkspaceServices } from '../workspace-services.js';
import { toHostError } from './errors.js';
import { imageHintLimit } from './image-tool.js';
import type { ReadRequest } from './request.js';
import { planReadWithChangeNotice } from './read-change.js';
import type { SessionDisclosureTracker } from './session-disclosure.js';
import { assertResourceVersion, assertSourceVersion, callingWorkspace, deadline, resolveReadSource } from './source.js';
import { isRecord } from './values.js';
import type { TextQuery, WindowRequest } from '../view/plan.js';
import { withDocumentView } from '../view/reading.js';
import { deliverWindow, type TextResult } from '../presentation/reading.js';
import { disclosureFor, pendingReading } from './read-disclosure.js';
import { withTextResource } from './text-resource.js';
import type { DocumentDisclosureFlags } from '../presentation/window.js';

export interface ReadTool {
  ctx: Context;
  service: WorkspaceServices;
  protectedTargets: Set<string>;
  caps: AdapterCaps;
  canUseImageTool?: (exec: ToolRunContext) => boolean;
  disclosure?: SessionDisclosureTracker;
}

export interface ReadWindowOverride extends Partial<WindowRequest> {
  caps?: AdapterCaps;
}

/**
 * Execute one text read request through the single-source pipeline. Query
 * execution calls the same function per bound branch, so single-source and
 * composed reads share selection, search and presentation semantics.
 */
export async function readText(
  tool: ReadTool,
  request: ReadRequest,
  exec: ToolRunContext,
  allowImageGuidance: boolean,
  windowOverride?: ReadWindowOverride,
): Promise<TextResult> {
  const { args, plan: view } = request;
  const { ctx, service } = tool;
  const caps = windowOverride?.caps ?? tool.caps;
  const recoveryMode = service.config?.recoveryMode ?? caps.recoveryMode;
  const operation = deadline(exec, caps.totalTimeoutMs);
  const defaultReading = args.lines === undefined && args.pages === undefined && args.limit === undefined;
  const window: WindowRequest & { caps: AdapterCaps; signal: AbortSignal } = {
    caps,
    signal: operation.signal,
    limit: args.limit,
    resume: args.resume,
    defaultReading,
    preferSequence: false,
    ...windowOverride,
  };
  if (request.kind === 'ordinary-text') {
    try {
      return await withTextResource(ctx, operation.exec, args.file_path, view, caps, async resources => {
        const value = await deliverWindow({ kind: 'sequence', resources, plan: view }, window);
        if (!windowOverride) assertDocioRead(value);
        return value;
      });
    } catch (error) {
      throw toHostError(operation.error(error), { args, tool: 'read', allowImageGuidance });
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
        const bindingFormat = binding.source.format;
        usedDisclosure.allowOffice = !isOfficeFormat(bindingFormat)
          || service.forWorkspace?.(serviceArgs.workspace)?.officeHost?.available('renderImages') === true;
        usedDisclosure.allowImageGuidance = allowImageGuidance && usedDisclosure.allowOffice;
        return deliverWindow(binding.view, { ...window, disclosure: usedDisclosure,
          summarizeRepetitions: window.defaultReading }, notice);
      }, async result => {
        if (!windowOverride) assertDocioRead(result);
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
        [{ type: 'text', text: JSON.stringify(value) }], pending);
    }
    tool.protectedTargets.add(target.targetKey);
    ctx.emit('fs/observed', target, { kind: 'present', version: source.version as FsVersion }, operation.exec);
    return value;
  } catch (error) {
    throw toHostError(operation.error(error), { args, sourcePath, format: sourceFormat, tool: 'read', allowImageGuidance });
  } finally {
    operation.close();
  }
}
