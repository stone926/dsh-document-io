export function isRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object';
}

export function boundedText(value: unknown, maximum = 256): string {
  if (typeof value === 'string') {
    return value.slice(0, maximum);
  }
  return typeof value === 'number' || typeof value === 'boolean' ? String(value) : 'unavailable';
}
