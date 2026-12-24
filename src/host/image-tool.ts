import { basename } from 'node:path';
import type { Context } from '@deepseek-ai/cordis';
import type { JsonSchemaNode, ToolDefinition, ToolRunContext } from '@deepseek-ai/dsh-tools';
import { HostUnsupportedError, validateJsonSchemaValue } from '@deepseek-ai/dsh-tools';
import type { FsVersion } from '@deepseek-ai/dsh-fs';
import type { JsonValue } from '@deepseek-ai/dsh-util-values';
import type {} from '@deepseek-ai/dsh-agent';
import type { ImageAttachmentRef, SaveImageAttachment } from '@deepseek-ai/dsh-attachment';
import type {} from '@deepseek-ai/dsh-llm';
import { DEFAULT_HOST_MAX_READ_IMAGES, effectiveMaxOverviewPanels, MIN_RENDER_DPI, type AdapterCaps } from '../config.js';
import type { WorkspaceServices } from '../workspace-services.js';
import type { AdapterRuntime } from './adapter-runtime.js';
import type { ImageReadItem, ImageReadResult, ResourceRenderBatchResult } from '../resource-types.js';
import { assertDocioInvariants, assertDocioRead } from '../contracts.js';
import { presentationMeta } from '../presentation/meta.js';
import { cachedContentBlocks, disclosureRecord } from '../presentation/disclosure.js';
import { imageExtension } from '../image/image-delivery.js';
import { imageOverview } from './image-overview.js';
import { resultNotes } from '../presentation/notes.js';
import { docioImageContent } from '../presentation/image.js';
import { IMAGE_PARAMETER_DESCRIPTIONS, imageToolDescription } from '../presentation/guidance.js';
import { parseResourceUri, resourceUri } from '../resource-uri.js';
import { HostDocumentError, toHostError } from './errors.js';
import type { ImageRequest, ToolArgs } from './request.js';
import { parseImageRequest } from './request.js';
import { planReadWithChangeNotice } from './read-change.js';
import { imageSdkSchema, mergeImageSdkSchema } from './schemas.js';
import type { PendingDelivery, SessionDisclosureTracker } from './session-disclosure.js';
import {
  assertResourceVersion,
  assertSourceVersion,
  deadline,
  documentFormat,
  isDocioPath,
  requireWorkingDirectory,
  resolveReadSource,
  looksLikeDocioPath,
} from './source.js';
import { isRecord } from './values.js';


async function assertImageRoute(ctx: Context, exec: ToolRunContext, path: string): Promise<void> {
  const routed = exec.agent?.session.requestHeader()?.config;
  const provider = routed?.provider ?? exec.agent?.options.provider;
  const model = routed?.model ?? exec.agent?.options.model;
  const llm = ctx.get('llm');
  if (!provider || !model || !llm) {
    throw new HostDocumentError(
      'DOCUMENT_BACKEND_UNAVAILABLE',
      `cannot read "${path}" as an image: the current model route could not be resolved`,
      { stage: 'authorize', reason: 'model-route-unavailable' },
    );
  }
  const active = await llm.resolveModelInfo(provider, model, exec.signal);
  if (!active.inputModalities?.includes('image')) {
    throw new HostDocumentError(
      'MODEL_DOES_NOT_SUPPORT_IMAGES',
      `cannot read "${path}" as an image: model "${model}" does not accept images`,
      { stage: 'authorize', reason: 'model-does-not-support-images' },
    );
  }
}

function requireAttachments(ctx: Context) {
  const attachments = ctx.get('attachments');
  if (!attachments) {
    throw new HostDocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'No durable attachment service is mounted');
  }
  return attachments;
}

function imageCountLimit(perMessage?: number): number {
  return perMessage ?? DEFAULT_HOST_MAX_READ_IMAGES;
}

function overviewPanelDpi(requestedDpi: number | undefined, defaultDpi: number, panelCount: number | undefined): number | undefined {
  if (requestedDpi !== undefined || !panelCount || panelCount <= 4) return requestedDpi;
  return Math.max(MIN_RENDER_DPI, Math.min(defaultDpi, Math.round((defaultDpi * 2) / Math.sqrt(panelCount))));
}

function renderImageBlocks(value: ImageReadResult) {
  return cachedContentBlocks(value, docioImageContent);
}

export function imageHintLimit(ctx: Context, _caps: AdapterCaps) {
  return imageCountLimit(ctx.get('attachments')?.imageLimits?.maxImagesPerMessage);
}

async function saveAttachmentBatch(
  attachments: ReturnType<typeof requireAttachments>,
  inputs: readonly SaveImageAttachment[],
): Promise<readonly ImageAttachmentRef[]> {
  if (typeof attachments.saveImages === 'function') {
    return attachments.saveImages(inputs);
  }
  const refs: ImageAttachmentRef[] = [];
  for (const input of inputs) {
    refs.push(await attachments.saveImage(input));
  }
  return refs;
}

export async function renderDocumentImage(
  ctx: Context,
  exec: ToolRunContext,
  service: WorkspaceServices,
  protectedTargets: Set<string>,
  caps: AdapterCaps,
  request: Extract<ImageRequest, { kind: 'document-image' }>,
  disclosure?: SessionDisclosureTracker,
): Promise<ImageReadResult> {
  const { args, selection, pagesSelection, dpi, overview: requestedOverview, references: worksheetReferences } = request;
  const isExplicitVersion = request.parsedResource?.version !== undefined;
  const recoveryMode = service.config?.recoveryMode ?? caps.recoveryMode;
  const path = args.file_path;
  const isPtcChild = exec.parent !== undefined;
  const wantOverview = requestedOverview === true || (requestedOverview === undefined && isPtcChild);
  const format = documentFormat(path);
  const operation = deadline(exec, caps.totalTimeoutMs);
  let sourcePath: string | undefined;
  let sourceFormat = format;
  try {
    if (exec.host !== undefined) {
      throw new HostUnsupportedError('read_image', exec.host.id);
    }
    const attachments = requireAttachments(ctx);
    await assertImageRoute(ctx, operation.exec, path);
    const limits = attachments.imageLimits;
    const effectiveMaxImages = wantOverview
      ? effectiveMaxOverviewPanels(caps)
      : imageCountLimit(limits.maxImagesPerMessage);
    const effectiveMaxTotalBytes = wantOverview
      ? Math.max(limits.maxMessageImageBytes ?? 0, caps.maxArtifactBytes)
      : (limits.maxMessageImageBytes ?? caps.maxImageBytes * effectiveMaxImages);
    const effectiveMaxSingleBytes = Math.min(caps.maxImageBytes, limits.maxImageBytes, limits.maxMessageImageBytes ?? limits.maxImageBytes);
    if (Array.isArray(pagesSelection) && pagesSelection.length > effectiveMaxImages) {
      throw new HostDocumentError(
        'DOCUMENT_TOO_LARGE',
        `Selected ${pagesSelection.length} pages, exceeding the ${effectiveMaxImages}-image limit per read; select fewer pages.`,
      );
    }
    const workspace = await requireWorkingDirectory(ctx, operation.exec);
    const { source, target, resource } = await resolveReadSource(ctx, operation.exec, path, caps, service);
    sourcePath = source.path;
    sourceFormat = resource?.format ?? format;
    if (!isPtcChild && !wantOverview && disclosure && exec.agent && exec.token && Array.isArray(pagesSelection)) {
      const unitDir = sourceFormat === 'ppt' || sourceFormat === 'pptx' ? 'slides' : 'pages';
      const routes = pagesSelection.map(page => `${unitDir}/${page}/image.png`);
      disclosure.claimInFlightImages(
        exec.agent,
        exec.token,
        { mount: resource?.mount, displayPath: source.path, version: request.parsedResource?.version },
        routes,
        dpi ?? caps.renderDpi,
      );
    }
    operation.stage('render');
    const effectiveDpi = wantOverview && Array.isArray(pagesSelection)
      ? overviewPanelDpi(dpi, caps.renderDpi, pagesSelection.length)
      : dpi;
    const renderLimits = wantOverview
      ? { ...limits, maxImagesPerMessage: effectiveMaxImages, maxMessageImageBytes: effectiveMaxTotalBytes }
      : limits;
    const renderInput = {
      source,
      recoveryMode,
      format: sourceFormat ?? '',
      workspace,
      modelRead: true as const,
      signal: operation.signal,
      pages: pagesSelection,
      ...(Array.isArray(pagesSelection) && pagesSelection.length === 1 ? { page: pagesSelection[0] } : {}),
      dpi: effectiveDpi,
      maxImages: effectiveMaxImages,
      maxTotalImageBytes: effectiveMaxTotalBytes,
      selection,
      worksheetReferences,
      imageLimits: renderLimits,
      imageOutput: 'attachment' as const,
      resourceUri: resource?.uri ?? (isDocioPath(path) ? path : undefined),
    };
    let batch: ResourceRenderBatchResult;
    if (typeof service.renderResources === 'function') {
      batch = await service.renderResources(renderInput);
    } else {
      const single = await service.renderResource(renderInput);
      batch = {
        items: [single],
        root: single.source.versionRoot ?? resourceUri(single.source.mount, ''),
        source: single.source,
        ...(single.sourceHash ? { sourceHash: single.sourceHash } : {}),
        ...(single.dpi !== undefined ? { dpi: single.dpi } : {}),
        ...(single.label.total !== undefined ? { unitTotal: single.label.total } : {}),
        alerts: single.alerts ?? [],
      };
    }
    if (!batch.items.length) {
      throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Document renderer returned no images');
    }
    if (batch.items.length > effectiveMaxImages) {
      throw new HostDocumentError(
        'DOCUMENT_TOO_LARGE',
        `Rendered ${batch.items.length} images, exceeding the ${effectiveMaxImages}-image limit per read; select fewer pages or a smaller range.`,
      );
    }
    if (batch.source.displayPath !== source.path) {
      throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Image source did not match the authorized path');
    }
    for (const rendered of batch.items) {
      if (rendered.source.displayPath !== source.path) {
        throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Image source did not match the authorized path');
      }
      assertResourceVersion(path, rendered.source);
    }
    assertResourceVersion(path, batch.source);
    await assertSourceVersion(source, operation.signal);
    let totalBytes = 0;
    const willOverview = wantOverview && batch.items.length > 1;
    if (!isPtcChild && !willOverview && disclosure && exec.agent && exec.token) {
      const routes: string[] = [];
      for (const item of batch.items) {
        try {
          routes.push(parseResourceUri(item.resourceUri, { preferImage: true }).route);
        } catch { /* ignore */ }
      }
      disclosure.claimInFlightImages(
        exec.agent,
        exec.token,
        { mount: batch.source.mount, displayPath: batch.source.displayPath, version: batch.source.version },
        routes,
        batch.dpi,
      );
    }
    for (const rendered of batch.items) {
      const mediaType = rendered.mimeType ?? 'image/png';
      if (!limits.mediaTypes.includes(mediaType)) {
        throw new HostDocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'The attachment service does not accept the rendered image format.');
      }
      if (!willOverview && (rendered.image.length > effectiveMaxSingleBytes ||
          Math.max(rendered.width, rendered.height) > limits.maxImageDimension || rendered.width * rendered.height > limits.maxImagePixels)) {
        throw new HostDocumentError('DOCUMENT_TOO_LARGE', 'The selected image exceeds the attachment service’s input limits; select a smaller range or lower dpi.');
      }
      totalBytes += rendered.image.length;
      if (totalBytes > effectiveMaxTotalBytes) {
        throw new HostDocumentError('DOCUMENT_TOO_LARGE', 'Rendered images exceed the per-message byte budget; select fewer pages, a smaller range, or lower dpi.');
      }
    }
    const overview = willOverview
      ? await imageOverview(service.forWorkspace(workspace), batch, limits, effectiveMaxSingleBytes, operation.signal)
      : undefined;
    const imagesToSave = overview ? [overview.item] : batch.items;
    operation.stage('attach');
    operation.signal.throwIfAborted();
    const attachmentInputs: SaveImageAttachment[] = imagesToSave.map((rendered, index) => {
      const mediaType = rendered.mimeType ?? 'image/png';
      const selectionName = (rendered.selectionLabel ?? `page-${rendered.page ?? index + 1}`).replace(/[\\/]/g, '-');
      return {
        data: rendered.image,
        mediaType,
        name: `${basename(source.path)}.${selectionName}.${imageExtension(mediaType)}`,
      };
    });
    const refs = await saveAttachmentBatch(attachments, attachmentInputs);
    if (refs.length !== imagesToSave.length) {
      throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Attachment service returned an unexpected image count');
    }
    const images: ImageReadItem[] = imagesToSave.map((rendered, index) => {
      const ref = refs[index]!;
      return {
        resourceUri: rendered.resourceUri,
        label: rendered.label,
        image: {
          attachmentRef: String(ref.attachmentId),
          mimeType: ref.mediaType,
          width: ref.width,
          height: ref.height,
          bytes: ref.bytes,
          ...(ref.name ? { name: ref.name } : {}),
          ...(ref.originalDimensions ? { originalDimensions: ref.originalDimensions } : {}),
          observation: 'attachment-normalized',
        },
      };
    });
    const unitTotal = images[0]?.label.unitKind === 'sheet'
      ? new Set(images.map(item => item.label.sheet)).size : batch.unitTotal;
    const value: ImageReadResult = {
      kind: 'docio-image',
      root: batch.root,
      source: batch.source,
      ...(overview ? { panels: overview.panels } : batch.dpi !== undefined && { dpi: batch.dpi }),
      ...(unitTotal !== undefined ? { unitTotal } : {}),
      images,
      notes: resultNotes(batch.alerts, batch.source.format, {}, { image: true }),
    };
    const deferConsume = exec.token !== undefined && !isPtcChild;
    let onConsumeChange: (() => void) | undefined;
    const result = await planReadWithChangeNotice(
      service,
      workspace,
      batch,
      operation.signal,
      notice => ({ ...value, ...notice }),
      async candidate => {
        assertDocioRead(candidate);
        await assertSourceVersion(source, operation.signal);
      },
      {
        disclosure,
        agent: exec.agent,
        token: isPtcChild ? undefined : exec.token,
        isExplicitVersion,
        readOnly: isPtcChild,
        deferConsume,
        onConsume: fn => { onConsumeChange = fn; },
      },
    );
    if (disclosure && !isPtcChild && exec.agent) {
      const pending: PendingDelivery = {
        agent: exec.agent,
        record: disclosureRecord(result),
        ...(onConsumeChange ? { onDelivered: onConsumeChange } : {}),
      };
      if (exec.token) {
        disclosure.registerPending(exec.token, pending);
      } else {
        disclosure.commitDelivered(undefined, exec.callId, exec.parent, { content: renderImageBlocks(result) }, pending);
      }
    }
    protectedTargets.add(target.targetKey);
    ctx.emit('fs/observed', target, { kind: 'present', version: source.version as FsVersion }, operation.exec);
    return result;
  } catch (error) {
    if (!isPtcChild) disclosure?.releaseInFlight(exec.token);
    throw toHostError(operation.error(error), { args, sourcePath, format: sourceFormat, tool: 'read_image' });
  } finally {
    operation.close();
  }
}

function imageCallDetail(args: Partial<ToolArgs>): string {
  const parts: string[] = [];
  if (typeof args.pages === 'string' && args.pages.trim()) parts.push(`pages ${args.pages.trim()}`);
  if (typeof args.range === 'string' && args.range.trim()) parts.push(args.range.trim());
  else if (Array.isArray(args.range) && args.range.length) parts.push(args.range.join(', '));
  if (typeof args.dpi === 'number' && Number.isSafeInteger(args.dpi)) parts.push(`${args.dpi} DPI`);
  if (args.overview === true) parts.push('overview');
  return parts.length ? ` (${parts.join(', ')})` : '';
}

export function createImageDefinition(
  ctx: Context,
  original: ToolDefinition,
  runtime: AdapterRuntime,
  protectedTargets: Set<string>,
  disclosure?: SessionDisclosureTracker,
  nativeMode = false,
): ToolDefinition {
  const properties = original.parameters.properties as Record<string, JsonSchemaNode>;
  const parameters = {
    ...original.parameters,
    properties: {
      ...properties,
      file_path: { ...properties.file_path, description: IMAGE_PARAMETER_DESCRIPTIONS.file_path },
      pages: { type: 'string', description: IMAGE_PARAMETER_DESCRIPTIONS.pages },
      dpi: { type: 'integer', description: IMAGE_PARAMETER_DESCRIPTIONS.dpi },
      range: {
        oneOf: [
          { type: 'string' },
          { type: 'array', items: { type: 'string' } },
        ],
        description: IMAGE_PARAMETER_DESCRIPTIONS.range,
      },
      overview: { type: 'boolean', description: IMAGE_PARAMETER_DESCRIPTIONS.overview },
    },
  };
  return {
    ...original,
    host: original.host ?? 'bound',
    description: imageToolDescription(original.description, nativeMode),
    parameters,
    isConcurrencySafe: input => {
      if (validateJsonSchemaValue(parameters as unknown as JsonSchemaNode, input).length > 0) {
        return false;
      }
      if (!original.isConcurrencySafe) return true;
      const args = input as Partial<ToolArgs>;
      return original.isConcurrencySafe({ file_path: args.file_path });
    },
    output: {
      ...original.output,
      schema: mergeImageSdkSchema(original.output.schema, imageSdkSchema),
      render: (args, value) => {
        if (isRecord(value) && value.kind === 'docio-image') {
          const image = assertDocioRead(value);
          if (image.kind === 'docio-image') return renderImageBlocks(image);
        }
        return original.output.render(args, value);
      },
      presentationMeta: (args, value) => {
        if (isRecord(value) && value.kind === 'docio-image') {
          return presentationMeta(assertDocioInvariants(value as unknown as ImageReadResult)) as unknown as JsonValue;
        }
        return original.output.presentationMeta?.(args, value) ?? null;
      },
    },
    presentCall: input => {
      const args = isRecord(input) ? input as Partial<ToolArgs> : {};
      const file = typeof args.file_path === 'string' ? args.file_path : '';
      const detail = imageCallDetail(args);
      if (!detail && !documentFormat(file) && !looksLikeDocioPath(file)) {
        return original.presentCall?.(input);
      }
      return {
        card: 'generic',
        title: `Render ${file}${detail}`,
        kind: 'read',
        ...(file ? { locations: [{ path: file }] } : {}),
      };
    },
    presentResult: (args, result) => {
      if (isRecord(result.meta) && isRecord(result.meta.docio)) return undefined;
      return original.presentResult?.(args, result);
    },
    execute: runtime.bind(async ({ service, caps }, input, exec) => {
      let request: ImageRequest;
      try {
        request = parseImageRequest(input, caps, parameters.properties);
      } catch (error) {
        throw toHostError(error, { args: isRecord(input) ? input : {}, tool: 'read_image' });
      }
      if (request.kind === 'ordinary-image') {
        return original.execute(request.nativeArgs, exec);
      }
      return renderDocumentImage(ctx, exec, service, protectedTargets, caps, request, disclosure);
    }),
    finalizeContent: (exec, result) => {
      disclosure?.commitDelivered(exec.token, exec.callId, exec.parent, result);
      return undefined;
    },
  };
}
