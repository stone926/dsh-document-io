import { DocumentError } from '../errors.js';
import type { DocumentConfig } from '../service-types.js';

export function docReadingLimits(config: Partial<DocumentConfig>): Record<string, number> {
  const limits: Record<string, number> = {};
  for (const key of Object.keys(config).sort()) {
    if (!key.startsWith('maxWord')) continue;
    const value = config[key as keyof DocumentConfig];
    if (value === undefined) continue;
    if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0) {
      throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Binary Word reading limits must be nonnegative integers.', { stage: 'inspect' });
    }
    limits[key] = value;
  }
  return limits;
}
