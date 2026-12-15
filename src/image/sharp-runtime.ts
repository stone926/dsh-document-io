import { AsyncLocalStorage } from 'node:async_hooks';
import { createRequire } from 'node:module';
import { DocumentError, aborted, memoryFailure, type DocumentErrorOptions } from '../errors.js';

export const SHARP_UNAVAILABLE = 'sharp-unavailable';
const require = createRequire(import.meta.url);
type SharpFactory = typeof import('sharp').default;
type SharpLoad = { sharp: SharpFactory } | { error: unknown };
const operation = new AsyncLocalStorage<{ load?: SharpLoad }>();
let runtime: SharpFactory | undefined;
let cache = true;

export function disableSharpCache() {
  cache = false;
}

export function withSharpOperation<T>(run: () => T): T {
  return operation.run({}, run);
}

export function sharpUnavailable(options: DocumentErrorOptions) {
  return new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'The Sharp image backend could not start. Verify the plugin installation and its platform dependencies.',
    { backend: 'sharp', ...options, reason: SHARP_UNAVAILABLE, retryable: true });
}

function loadSharp(): SharpLoad {
  try {
    const sharp: SharpFactory = require('sharp');
    if (typeof sharp !== 'function' || !sharp.versions) return { error: undefined };
    if (!cache) sharp.cache(false);
    runtime = sharp;
    return { sharp };
  } catch (error) {
    return { error };
  }
}

export function requireSharp(options: DocumentErrorOptions, signal?: AbortSignal): SharpFactory {
  aborted(signal);
  if (runtime) return runtime;
  const current = operation.getStore();
  const result = current ? (current.load ??= loadSharp()) : loadSharp();
  if ('sharp' in result) return result.sharp;
  throw memoryFailure(result.error) ?? sharpUnavailable(options);
}
