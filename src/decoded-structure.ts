const kept = new WeakMap<Buffer, unknown>();

export function keepDecodedStructure(bytes: Buffer, structure: unknown): void {
  kept.set(bytes, structure);
}

export function takeDecodedStructure(bytes: Buffer): unknown {
  const structure = kept.get(bytes);
  if (structure === undefined) return JSON.parse(bytes.toString('utf8'));
  kept.delete(bytes);
  return structure;
}
