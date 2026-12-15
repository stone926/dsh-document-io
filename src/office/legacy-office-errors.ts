import { DocumentError } from '../errors.js';

export function rejectLegacy(reason: string, message: string, code: string): never {
  throw new DocumentError(code, message, { stage: 'inspect', reason, backend: 'legacy-container' });
}

export function corruptLegacy(message: string): never {
  return rejectLegacy('corrupt', message, 'DOCUMENT_CORRUPT');
}

export function encryptedLegacy(message: string): never {
  return rejectLegacy('encrypted', message, 'DOCUMENT_ENCRYPTED');
}
