import { DocumentError } from '../errors.js';
import { hash } from '../resource-registry.js';

export function singleWordPayload(sources: unknown): Record<string, unknown> | undefined {
  if (!Array.isArray(sources) || sources.length !== 1) return;
  const source = sources[0];
  if (!source || typeof source !== 'object') return;
  if (source.encoding === 'base64' && typeof source.data === 'string'
    || source.encoding === 'package-part' && typeof source.part === 'string') return source;
}

export function verifiedWordPayload(source: object, packageParts?: { sha256?: string; bytes: Map<string, Buffer> }): Buffer {
  const { data, ...metadata } = source as Record<string, unknown>;
  let payload: Buffer;
  if (metadata.encoding === 'base64' && typeof data === 'string') {
    payload = Buffer.from(data, 'base64');
    if (payload.toString('base64') !== data) throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Embedded source base64 is invalid.');
  } else if (metadata.encoding === 'package-part' && typeof metadata.part === 'string') {
    const part = metadata.packageSha256 === packageParts?.sha256 ? packageParts?.bytes.get(metadata.part) : undefined;
    if (!part) throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'The embedded part cannot be read from the stored source package.');
    payload = part;
  } else {
    throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', String(metadata.reason ?? 'Exact embedded bytes are available only in the identified source package.'));
  }
  if (payload.length !== metadata.bytes || hash(payload) !== metadata.sha256) {
    throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Embedded source bytes do not match their declared size or SHA-256.');
  }
  return payload;
}
