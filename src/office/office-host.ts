import { createHash, randomUUID } from 'node:crypto';
import type { OfficeProvider } from './office-provider.js';
import { aborted, DocumentError } from '../errors.js';
import { snapshotHostSource } from './office-file-read.js';
import type { Source } from '../service-types.js';

export type { OfficeHostSource } from './office-provider.js';
type Capability = 'convert' | 'convertTo' | 'recalculate' | 'renderImages';
export interface OfficeHostBinding {
  provider: OfficeProvider;
  capability: Capability;
  generation: string;
  fingerprint: string;
}

export const OFFICE_RENDER_MAX_IMAGES = 10_000;
export const OFFICE_RENDER_MAX_PIXELS = 16_777_216;
export const OFFICE_RENDER_MAX_DIMENSION = 16_777_216;

const stages = { convert: 'export-pdf', convertTo: 'convert', recalculate: 'recalculate', renderImages: 'rasterize' };

function ordered(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(ordered);
  if (value && typeof value === 'object') return Object.fromEntries(Object.keys(value).sort().map(key => [key, ordered((value as Record<string, unknown>)[key])]));
  return value;
}
export function officeFingerprint(value: unknown): string {
  return createHash('sha256').update(JSON.stringify(ordered(value))).digest('hex');
}

export class OfficeHost {
  private readonly fallbackOwner = `document-io-${randomUUID()}`;
  constructor(private readonly resolveProvider: () => unknown) {}

  readonly snapshotSource = snapshotHostSource;

  // Optional guidance checks registration only. Actual requests still bind
  // and validate the provider generation at the execution boundary.
  available(capability: Capability): boolean {
    try {
      const provider = this.resolveProvider() as OfficeProvider | undefined;
      return typeof provider?.[capability] === 'function'
        && (typeof provider.generation === 'string' && !!provider.generation || typeof provider.getGeneration === 'function');
    } catch { return false; }
  }

  outputOwner(source: Source): string { return source.outputOwner || source.scope || this.fallbackOwner; }

  async bind(capability: Capability, signal?: AbortSignal): Promise<OfficeHostBinding> {
    aborted(signal);
    const provider = this.resolveProvider() as OfficeProvider | undefined;
    const details = { backend: 'dsh-office-kit', stage: stages[capability], reason: 'unavailable' };
    if (typeof provider?.[capability] !== 'function') throw new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE',
      `The DSH Office Kit service with ${capability} support is unavailable. Tell the user or retry later if temporary; do not substitute system soffice, npx, or another converter.`, { ...details, missingCapability: capability });
    const generation = provider.generation ?? await provider.getGeneration?.(signal ?? new AbortController().signal);
    aborted(signal);
    if (typeof generation !== 'string' || !generation) throw new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE',
      'The DSH Office Kit service must expose its converter generation.', details);
    return { provider, capability, generation, fingerprint: officeFingerprint(['dsh-office-kit', generation]) };
  }

  async assertCurrent(binding: { capability: Capability; generation: string | null }, signal?: AbortSignal): Promise<void> {
    if ((await this.bind(binding.capability, signal)).generation !== binding.generation) throw new DocumentError(
      'DOCUMENT_BACKEND_CHANGED', 'The DSH Office Kit service changed during the operation. Retry using the current service.',
      { backend: 'dsh-office-kit', stage: stages[binding.capability], reason: 'backend-changed', retryable: true });
  }
}
