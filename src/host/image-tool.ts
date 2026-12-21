import type { Context } from '@deepseek-ai/cordis';
import type { JsonSchemaNode, ToolDefinition } from '@deepseek-ai/dsh-tools';
import type { JsonValue } from '@deepseek-ai/dsh-util-values';
import type {} from '@deepseek-ai/dsh-agent';
import type {} from '@deepseek-ai/dsh-llm';
import { DEFAULT_HOST_MAX_READ_IMAGES, type AdapterCaps } from '../config.js';
import type { ImageReadResult } from '../resource-types.js';
import { assertDocioInvariants, assertDocioRead } from '../contracts.js';
import { presentationMeta } from '../presentation/meta.js';
import { docioImageContent, imagePathSummary } from '../presentation/image.js';
import { IMAGE_PARAMETER_DESCRIPTIONS, imageToolDescription } from '../presentation/guidance.js';
import type { AdapterRuntime } from './adapter-runtime.js';
import { executeQueryImage } from './query-image.js';
import { imageReadSchema } from './schemas.js';
import type { SessionDisclosureTracker } from './session-disclosure.js';
import { isRecord } from './values.js';

/** Image count used by text-reading image hints; the attachment service owns the real limit. */
export function imageHintLimit(ctx: Context, _caps: AdapterCaps) {
  return ctx.get('attachments')?.imageLimits?.maxImagesPerMessage ?? DEFAULT_HOST_MAX_READ_IMAGES;
}

const IMAGE_PARAMETERS = {
  type: 'object',
  additionalProperties: false,
  required: ['query'],
  properties: {
    query: {
      type: 'string',
      description: IMAGE_PARAMETER_DESCRIPTIONS.query,
    },
    dpi: {
      type: 'integer',
      description: IMAGE_PARAMETER_DESCRIPTIONS.dpi,
    },
  },
};

function queryTitle(input: unknown): { title: string; location?: string } {
  const args = isRecord(input) ? input : {};
  const query = typeof args.query === 'string' ? args.query.trim() : '';
  const dpi = typeof args.dpi === 'number' && Number.isSafeInteger(args.dpi) ? args.dpi : undefined;
  if (!query) return { title: 'Render images' };
  const shown = query.length > 120 ? query.slice(0, 117) + '...' : query;
  const first = query.split(/\s*\|\s*|[;()]/u, 1)[0]?.trim().replace(/^['"]|['"]$/gu, '') ?? '';
  return {
    title: `Render ${shown}${dpi !== undefined ? ` (${dpi} DPI)` : ''}`,
    ...(first ? { location: first } : {}),
  };
}

function imageMeta(value: ImageReadResult): JsonValue {
  const base = presentationMeta(value) as { path?: unknown; docio?: Record<string, unknown> } | null;
  if (!value.sources || value.sources.length < 2) return base as JsonValue;
  const docio = isRecord(base) && isRecord(base.docio) ? { ...base.docio } : {};
  return {
    ...(isRecord(base) ? base : {}),
    path: imagePathSummary(value.sources),
    docio: { ...docio, sources: value.sources },
  } as unknown as JsonValue;
}

export function createImageDefinition(
  ctx: Context,
  original: ToolDefinition,
  runtime: AdapterRuntime,
  protectedTargets: Set<string>,
  disclosure?: SessionDisclosureTracker,
): ToolDefinition {
  return {
    ...original,
    host: undefined,
    description: imageToolDescription(original.description),
    parameters: IMAGE_PARAMETERS,
    // A query expands to an ordered list of sources and versions; until that
    // list is frozen the host schedules image calls conservatively.
    isConcurrencySafe: () => false,
    output: {
      ...original.output,
      schema: { oneOf: [original.output.schema, imageReadSchema] },
      render: (_args, value) => {
        if (isRecord(value) && value.kind === 'docio-image') {
          const image = assertDocioRead(value);
          if (image.kind === 'docio-image') return docioImageContent(image);
        }
        return original.output.render(_args, value);
      },
      presentationMeta: (_args, value) => {
        if (isRecord(value) && value.kind === 'docio-image') {
          return imageMeta(assertDocioInvariants(value as unknown as ImageReadResult)) as unknown as JsonValue;
        }
        return original.output.presentationMeta?.(_args, value) ?? null;
      },
    },
    presentCall: input => {
      if (!isRecord(input) || typeof input.query !== 'string' || input.query.trim().length === 0) {
        return original.presentCall?.(input) ?? { card: 'generic', title: 'Render images', kind: 'read' };
      }
      const { title, location } = queryTitle(input);
      return {
        card: 'generic',
        title,
        kind: 'read',
        ...(location ? { locations: [{ path: location }] } : {}),
      };
    },
    presentResult: (args, result) => {
      if (isRecord(result.meta) && isRecord(result.meta.docio)) return undefined;
      return original.presentResult?.(args, result);
    },
    execute: runtime.bind(({ service, caps }, input, exec) => {
      return executeQueryImage({ ctx, service, caps, protectedTargets, disclosure, original }, input, exec);
    }),
    finalizeContent: (exec, result) => {
      disclosure?.commitDelivered(exec.token, exec.callId, exec.parent, result.isError, result.content);
      return undefined;
    },
  };
}
