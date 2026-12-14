import { basename } from 'node:path';
import type { Context } from '@deepseek-ai/cordis';
import type { JsonSchemaNode, ToolDefinition, ToolRunContext } from '@deepseek-ai/dsh-tools';
import { validateJsonSchemaValue } from '@deepseek-ai/dsh-tools';
import type { FsVersion } from '@deepseek-ai/dsh-fs';
import type { JsonValue } from '@deepseek-ai/dsh-util-values';
import type {} from '@deepseek-ai/dsh-agent';
import type { ImageAttachmentRef, SaveImageAttachment } from '@deepseek-ai/dsh-attachment';
import type {} from '@deepseek-ai/dsh-llm';
import type { AdapterCaps } from '../config.js';
import type { WorkspaceServices } from '../workspace-services.js';
import type { AdapterRuntime } from './adapter-runtime.js';
import type { ImageReadItem, ImageReadResult, ResourceRenderBatchResult } from '../resource-types.js';
import { assertDocioInvariants, assertDocioRead } from '../contracts.js';
import { presentationMeta } from '../presentation/meta.js';
import { imageExtension } from '../image-delivery.js';
import { resultNotes } from '../presentation/notes.js';
import { docioImageContent } from '../presentation/image.js';
import { IMAGE_PARAMETER_DESCRIPTIONS, imageToolDescription } from '../presentation/guidance.js';
import { parseResourceUri, resourceUri } from '../resource-uri.js';
import { HostDocumentError, toHostError } from './errors.js';
import type { ReadRequest, ToolArgs } from './request.js';
import { normalizeSelection } from '../selection.js';
import { formatReference } from '../view/worksheet-reference.js';
import { pageNumbers, parseIntervals } from '../view/intervals.js';
import { imageView } from '../view/image-spec.js';
import { parseReadRequest, requireArguments, validateDpi, validatePath } from './request.js';
import { planReadWithChangeNotice } from './read-change.js';
import { readV5Schema } from './schemas.js';
import type { PendingDelivery, SessionDisclosureTracker } from './session-disclosure.js';
import {
  assertResourceVersion,
  assertSourceVersion,
  callingWorkspace,
  deadline,
  documentFormat,
  isDocioPath,
  resolveReadSource,
  looksLikeDocioPath,
} from './source.js';
import { isRecord } from './values.js';


export async function assertImageRoute(ctx: Context, exec: ToolRunContext, path: string): Promise<void> {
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

export function imageCountLimit(caps: AdapterCaps, perMessage?: number): number {
  return Math.min(caps.maxReadImages, perMessage ?? caps.maxReadImages);
}

export function imageHintLimit(ctx: Context, caps: AdapterCaps) {
  return imageCountLimit(caps, ctx.get('attachments')?.imageLimits?.maxImagesPerMessage);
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
  request: Extract<ReadRequest, { kind: 'document-image' }>,
  disclosure?: SessionDisclosureTracker,
): Promise<ImageReadResult> {
  const { args, selection, pagesSelection, dpi, references: worksheetReferences } = request;
  const isExplicitVersion = request.parsedResource?.version !== undefined;
  const recoveryMode = service.config?.recoveryMode ?? caps.recoveryMode;
  const path = args.file_path;
  const format = documentFormat(path);
  const operation = deadline(exec, caps.totalTimeoutMs);
  let sourcePath: string | undefined;
  let sourceFormat = format;
  try {
    const attachments = requireAttachments(ctx);
    await assertImageRoute(ctx, operation.exec, path);
    const limits = attachments.imageLimits;
    const effectiveMaxImages = imageCountLimit(caps, limits.maxImagesPerMessage);
    const effectiveMaxTotalBytes = Math.min(caps.maxReadImageBytes, limits.maxMessageImageBytes ?? caps.maxReadImageBytes);
    const effectiveMaxSingleBytes = Math.min(caps.maxImageBytes, limits.maxImageBytes, limits.maxMessageImageBytes ?? limits.maxImageBytes);
    if (Array.isArray(pagesSelection) && pagesSelection.length > effectiveMaxImages) {
      throw new HostDocumentError(
        'DOCUMENT_TOO_LARGE',
        `Selected ${pagesSelection.length} pages, exceeding the ${effectiveMaxImages}-image limit per read; select fewer pages.`,
      );
    }
    const { source, target, resource } = await resolveReadSource(ctx, operation.exec, path, caps, service);
    sourcePath = source.path;
    sourceFormat = resource?.format ?? format;
    operation.stage('render');
    const workspace = callingWorkspace(exec);
    const renderInput = {
      source,
      recoveryMode,
      format: sourceFormat ?? '',
      workspace,
      modelRead: true as const,
      signal: operation.signal,
      pages: pagesSelection,
      ...(Array.isArray(pagesSelection) && pagesSelection.length === 1 ? { page: pagesSelection[0] } : {}),
      dpi,
      maxImages: effectiveMaxImages,
      maxTotalImageBytes: effectiveMaxTotalBytes,
      selection,
      worksheetReferences,
      imageLimits: limits,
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
    operation.stage('attach');
    let totalBytes = 0;
    const attachmentInputs: SaveImageAttachment[] = [];
    for (let index = 0; index < batch.items.length; index++) {
      const rendered = batch.items[index]!;
      const mediaType = rendered.mimeType ?? 'image/png';
      if (!limits.mediaTypes.includes(mediaType)) {
        throw new HostDocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'The attachment service does not accept the rendered image format.');
      }
      if (rendered.image.length > effectiveMaxSingleBytes ||
          Math.max(rendered.width, rendered.height) > limits.maxImageDimension || rendered.width * rendered.height > limits.maxImagePixels) {
        throw new HostDocumentError('DOCUMENT_TOO_LARGE', 'The selected image exceeds the attachment service’s input limits; select a smaller range or lower dpi.');
      }
      totalBytes += rendered.image.length;
      if (totalBytes > effectiveMaxTotalBytes) {
        throw new HostDocumentError('DOCUMENT_TOO_LARGE', 'Rendered images exceed the per-message byte budget; select fewer pages, a smaller range, or lower dpi.');
      }
      const selectionName = (rendered.selectionLabel ?? `page-${rendered.page ?? index + 1}`).replace(/[\\/]/g, '-');
      attachmentInputs.push({
        data: rendered.image,
        mediaType,
        name: `${basename(source.path)}.${selectionName}.${imageExtension(mediaType)}`,
      });
    }
    const refs = await saveAttachmentBatch(attachments, attachmentInputs);
    if (refs.length !== batch.items.length) {
      throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Attachment service returned an unexpected image count');
    }
    const images: ImageReadItem[] = batch.items.map((rendered, index) => {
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
      schemaVersion: 5,
      root: batch.root,
      source: batch.source,
      ...(batch.dpi !== undefined ? { dpi: batch.dpi } : {}),
      ...(unitTotal !== undefined ? { unitTotal } : {}),
      images,
      notes: resultNotes(batch.alerts, batch.source.format),
    };
    const isPtcChild = exec.parent !== undefined;
    const disclosureAgent = isPtcChild ? undefined : exec.agent;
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
        agent: disclosureAgent,
        isExplicitVersion,
        deferConsume,
        onConsume: fn => { onConsumeChange = fn; },
      },
    );
    if (disclosure && disclosureAgent) {
      const deliveredImages = result.images.flatMap(item => {
        try {
          const parsed = parseResourceUri(item.resourceUri);
          return [{
            mount: parsed.mount,
            version: parsed.version ?? result.source.version ?? 1,
            route: parsed.route,
            ...(result.dpi !== undefined ? { dpi: result.dpi } : {}),
          }];
        } catch {
          return [];
        }
      });
      const pending: PendingDelivery = {
        agent: disclosureAgent,
        mount: result.source.mount,
        version: result.source.version,
        route: '',
        isDocumentReading: false,
        isImage: true,
        deliveredImages,
        hasSourceChanged: Boolean(result.sourceChanged),
        hasVersionHistoryHelp: Boolean(result.versionHistoryHelp),
        ...(onConsumeChange ? { onDelivered: onConsumeChange } : {}),
      };
      if (exec.token) {
        disclosure.registerPending(exec.token, pending);
      } else {
        disclosure.commitDelivered(undefined, exec.callId, exec.parent, false, docioImageContent(result), pending);
      }
    }
    protectedTargets.add(target.targetKey);
    ctx.emit('fs/observed', target, { kind: 'present', version: source.version as FsVersion }, operation.exec);
    return result;
  } catch (error) {
    throw toHostError(operation.error(error), { args, sourcePath, format: sourceFormat });
  } finally {
    operation.close();
  }
}

function imageCallDetail(args: Partial<ToolArgs>): string {
  const parts: string[] = [];
  if (typeof args.pages === 'string' && args.pages.trim()) parts.push(`pages ${args.pages.trim()}`);
  if (typeof args.sheet === 'string' && args.sheet.trim()) {
    parts.push(typeof args.range === 'string' && args.range.trim()
      ? `sheet "${args.sheet}" ${args.range.trim()}`
      : `sheet "${args.sheet}"`);
  }
  if (typeof args.dpi === 'number' && Number.isSafeInteger(args.dpi)) parts.push(`${args.dpi} DPI`);
  return parts.length ? ` (${parts.join(', ')})` : '';
}

export function createImageDefinition(
  ctx: Context,
  original: ToolDefinition,
  runtime: AdapterRuntime,
  protectedTargets: Set<string>,
  disclosure?: SessionDisclosureTracker,
): ToolDefinition {
  const { enableWorksheetRangeImages } = runtime.caps;
  const parameters = {
    ...original.parameters,
    properties: {
      ...(original.parameters.properties as Record<string, JsonSchemaNode>),
      pages: { type: 'string', description: IMAGE_PARAMETER_DESCRIPTIONS.pages },
      dpi: { type: 'integer', description: IMAGE_PARAMETER_DESCRIPTIONS.dpi },
      ...(enableWorksheetRangeImages ? {
        sheet: { type: 'string', description: IMAGE_PARAMETER_DESCRIPTIONS.sheet },
        range: { type: 'string', description: IMAGE_PARAMETER_DESCRIPTIONS.range },
      } : {}),
    },
  };
  return {
    ...original,
    host: undefined,
    description: imageToolDescription(original.description, enableWorksheetRangeImages),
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
      schema: { oneOf: [original.output.schema, readV5Schema.oneOf[1]!] },
      render: (args, value) => {
        if (isRecord(value) && value.kind === 'docio-image') {
          const image = assertDocioRead(value);
          if (image.kind === 'docio-image') return docioImageContent(image);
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
      const args = requireArguments(input, parameters.properties);
      validatePath(args.file_path);
      if (!documentFormat(args.file_path) && !looksLikeDocioPath(args.file_path)) {
        if (args.dpi !== undefined || args.sheet !== undefined || args.range !== undefined) {
          throw new HostDocumentError('INVALID_ARGS', 'ordinary images accept only a page selection for page 1');
        }
        if (args.pages !== undefined) {
          try { pageNumbers(parseIntervals(args.pages, 'pages'), 1, 'inspect', 1); }
          catch (error) { throw toHostError(error); }
        }
        const { pages: _pages, ...nativeArgs } = args;
        return original.execute(nativeArgs, exec);
      }
      try {
        const selection = normalizeSelection('xlsx', args, caps);
        const request = parseReadRequest({
          file_path: args.file_path, pages: args.pages, view: imageView(args.dpi === undefined ? undefined : validateDpi(args.dpi)),
          ...(selection?.sheet && { range: formatReference(selection) }),
        }, caps);
        if (request.kind !== 'document-image') throw new HostDocumentError('INVALID_ARGS', 'expected a document image');
        return await renderDocumentImage(ctx, exec, service, protectedTargets, caps, request, disclosure);
      } catch (error) {
        throw toHostError(error, { args });
      }
    }),
    finalizeContent: (exec, result) => {
      disclosure?.commitDelivered(exec.token, exec.callId, exec.parent, result.isError, result.content);
      return undefined;
    },
  };
}
