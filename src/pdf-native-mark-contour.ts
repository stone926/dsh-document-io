// Recognise only a single, directly encoded, filled circular Type 2 outline.
// A dot has four tangent cubic arcs and no counter, stroke or second path.
// Subroutines, hint masks and all other unsupported operators fail closed.
type Point = [number, number];

function circular(points: Point[]): boolean {
  if (points.length !== 13) return false;
  const start = points[0]!, opposite = points[6]!;
  const cx = (start[0] + opposite[0]) / 2, cy = (start[1] + opposite[1]) / 2;
  const x = start[0] - cx, y = start[1] - cy;
  const radius = Math.hypot(x, y);
  if (radius < 1 || (x !== 0 && y !== 0)) return false;
  const next = points[3]!;
  const clockwise = x * (next[1] - cy) - y * (next[0] - cx) < 0;
  const direction = clockwise ? -1 : 1;
  const close = (point: Point, a: number, b: number) =>
    Math.hypot(point[0] - a - cx, point[1] - b - cy) <= radius * 0.035;
  const tangent = 4 * (Math.SQRT2 - 1) / 3;
  let a = x, b = y;
  for (let i = 1; i < points.length; i += 3) {
    const u = -direction * b, v = direction * a;
    if (!close(points[i]!, a + tangent * u, b + tangent * v)
      || !close(points[i + 1]!, u + tangent * a, v + tangent * b)
      || !close(points[i + 2]!, u, v)) return false;
    a = u;
    b = v;
  }
  return true;
}

export function circularMarkOutline(bytes: Buffer): boolean {
  if (bytes.length > 256) return false;
  const stack: number[] = [];
  const points: Point[] = [];
  let x = 0, y = 0, initial = true;
  const point = (dx: number, dy: number) => {
    x += dx;
    y += dy;
    points.push([x, y]);
  };
  for (let i = 0; i < bytes.length; i++) {
    const op = bytes[i]!;
    if (op >= 32 || op === 28) {
      if (stack.length >= 48 || op === 255) return false;
      if (op === 28) {
        if (i + 2 >= bytes.length) return false;
        stack.push(bytes.readInt16BE(i + 1));
        i += 2;
      } else if (op <= 246) stack.push(op - 139);
      else {
        if (++i === bytes.length) return false;
        stack.push((op < 251 ? 1 : -1) * ((op < 251 ? op - 247 : op - 251) * 256 + bytes[i]! + 108));
      }
      continue;
    }
    if (op === 14) return i === bytes.length - 1 && !stack.length && circular(points);
    if (!points.length && (op === 1 || op === 3 || op === 18 || op === 23 || op === 21)) {
      if (initial && stack.length % 2) stack.shift(); // optional advance
      if (!stack.length || stack.length % 2) return false;
      if (op === 21) {
        if (stack.length !== 2) return false;
        point(stack[0]!, stack[1]!);
      }
    } else if (points.length && op === 8 && stack.length && stack.length % 6 === 0) {
      for (let j = 0; j < stack.length; j += 2) point(stack[j]!, stack[j + 1]!);
    } else if (points.length && (op === 30 || op === 31) && stack.length && stack.length % 4 === 0) {
      let vertical = op === 30;
      for (let j = 0; j < stack.length; j += 4) {
        point(vertical ? 0 : stack[j]!, vertical ? stack[j]! : 0);
        point(stack[j + 1]!, stack[j + 2]!);
        point(vertical ? stack[j + 3]! : 0, vertical ? 0 : stack[j + 3]!);
        vertical = !vertical;
      }
    } else return false;
    if (points.length > 13) return false;
    initial = false;
    stack.length = 0;
  }
  return false;
}
