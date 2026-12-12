import { validToolDpi } from '../config.js';

export function imageSpec(view: unknown): { dpi?: number } | undefined {
  if (view === 'image') return {};
  const match = typeof view === 'string' && /^image@([1-9]\d*)$/u.exec(view);
  if (!match) return undefined;
  const dpi = Number(match[1]);
  return validToolDpi(dpi) ? { dpi } : undefined;
}

export function imageView(dpi?: number): string {
  return dpi === undefined ? 'image' : 'image@' + dpi;
}
