export function restoredWmfStateIndex(saved: number, depth: number): number {
  const index = saved < 0 ? depth + saved : saved - 1;
  return index >= 0 && index < depth ? index : -1;
}

export function wmfPoint(data: Buffer, record: number): readonly [x: number, y: number] {
  return [data.readInt16LE(record + 8), data.readInt16LE(record + 6)];
}
