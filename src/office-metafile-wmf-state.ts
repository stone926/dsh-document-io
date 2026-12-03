export function restoredWmfStateIndex(saved: number, depth: number): number {
  const index = saved < 0 ? depth + saved : saved - 1;
  return index >= 0 && index < depth ? index : -1;
}
