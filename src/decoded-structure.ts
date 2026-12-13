const kept = new WeakMap<Buffer, unknown>();

export function keepDecodedStructure(bytes: Buffer, structure: unknown): void {
  kept.set(bytes, structure);
}

export function takeDecodedStructure(bytes: Buffer, decode = (data: Buffer): unknown => JSON.parse(data.toString('utf8'))): unknown {
  const structure = kept.get(bytes);
  if (structure === undefined) return decode(bytes);
  kept.delete(bytes);
  return structure;
}
