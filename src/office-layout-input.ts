import type { OfficeInspection, OfficeReadResult, ValidateOfficeInput } from './office-types.js';

export async function inspectOfficeLayoutInput(result: OfficeReadResult, format: string, signal: AbortSignal, limit: number,
  sourceSlides: boolean, validate?: ValidateOfficeInput): Promise<{ read: OfficeReadResult; inspection?: OfficeInspection }> {
  const checked = await validate?.(result.bytes, format, signal, sourceSlides);
  if (!checked) return { read: result };
  const { preparedBytes, ...inspection } = checked;
  if (preparedBytes === undefined) return { read: result, inspection };
  if (!(preparedBytes instanceof Uint8Array) || !inspection.containerPreparation
    && !(sourceSlides && inspection.preparedSha256) && !(format === 'doc' && inspection.docFieldVisibilityPreparation)) {
    throw Object.assign(new Error('Missing conversion preparation evidence'), { code: 'invalid-output' });
  }
  if (preparedBytes.length > limit) throw Object.assign(new Error('Prepared input exceeds the input budget'), { code: 'input-too-large' });
  return { read: { ...result, bytes: preparedBytes }, inspection };
}
