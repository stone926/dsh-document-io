// Small single-contour TrueType outlines. Coordinates are deltas in two
// separate streams. Hinting instructions are skipped as opaque bytes.
type Point = { x: number; y: number; on: boolean };

export function readPoints(bytes: Buffer, count: number) {
  let offset = 14 + bytes.readUInt16BE(12);
  const flags: number[] = [];
  while (flags.length < count) {
    if (offset >= bytes.length) return;
    const flag = bytes[offset++]!;
    if (flag & 0xc0 || flag & 8 && offset >= bytes.length) return;
    const repeat = flag & 8 ? bytes[offset++]! + 1 : 1;
    if (flags.length + repeat > count) return;
    for (let i = 0; i < repeat; i++) flags.push(flag);
  }
  const points: Point[] = flags.map(flag => ({ x: 0, y: 0, on: !!(flag & 1) }));
  for (const key of ['x', 'y'] as const) {
    const short = key === 'x' ? 2 : 4, same = short << 3;
    let at = 0;
    for (const [i, flag] of flags.entries()) {
      if (flag & short) {
        if (offset >= bytes.length) return;
        at += (flag & same ? 1 : -1) * bytes[offset++]!;
      } else if (!(flag & same)) {
        if (offset + 2 > bytes.length) return;
        at += bytes.readInt16BE(offset);
        offset += 2;
      }
      points[i]![key] = at;
    }
  }
  if (bytes.length - offset > 3 || bytes.subarray(offset).some(n => n !== 0)) return;
  return points;
}

function square(points: Point[]) {
  return points.length === 4 && new Set(points.map(p => p.x + '/' + p.y)).size === 4 && points.every((p, i) => {
    const q = points[(i + 1) % 4]!;
    return p.on && Math.abs(p.x) === 1 && Math.abs(p.y) === 1 && (q.x === p.x || q.y === p.y);
  });
}

function circle(points: Point[]) {
  if (points.length < 8 || !points.some(p => p.on) || !points.some(p => !p.on)) return false;
  // Turn implicit TrueType midpoints into explicit quadratic endpoints.
  const path: Point[] = [];
  for (const [i, p] of points.entries()) {
    const q = points[(i + 1) % points.length]!;
    path.push(p);
    if (!p.on && !q.on) path.push({ x: (p.x + q.x) / 2, y: (p.y + q.y) / 2, on: true });
  }
  const start = path.findIndex(p => p.on);
  let turn = 0, direction = 0;
  for (let i = 0; i < path.length; i += 2) {
    const a = path[(i + start) % path.length]!, b = path[(i + start + 1) % path.length]!;
    const c = path[(i + start + 2) % path.length]!;
    if (!a.on || b.on || !c.on) return false;
    const angle = Math.atan2(a.x * c.y - a.y * c.x, a.x * c.x + a.y * c.y);
    if (Math.abs(angle) > 1.65 || !angle || direction && direction !== Math.sign(angle)) return false;
    direction = Math.sign(angle);
    turn += angle;
    for (const t of [0, 0.25, 0.5, 0.75]) {
      const u = 1 - t;
      const x = u * u * a.x + 2 * t * u * b.x + t * t * c.x;
      const y = u * u * a.y + 2 * t * u * b.y + t * t * c.y;
      if (Math.abs(Math.hypot(x, y) - 1) > 0.055) return false;
    }
  }
  return Math.abs(Math.abs(turn) - 2 * Math.PI) < 0.001;
}

// A high single closing quote with a flat head and a curved, tapered
// leftward tail. Straight primes and multi-contour quotes fail this test.
function comma(points: Point[]) {
  const corner = points.findIndex(p => p.on && p.x === -1 && p.y === 1);
  if (corner < 0 || points.length < 9 || points.length > 24) return false;
  const n = points.length, direction = points[(corner + 1) % n]!.x === 1 ? 1 : -1;
  const at = (i: number) => points[(corner + i * direction + n) % n]!;
  const right = at(1), shoulder = at(2), left = at(-1);
  if (!right.on || right.x !== 1 || right.y !== 1 || !shoulder.on || shoulder.x !== 1
    || !left.on || left.x !== -1 || left.y < -.15 || left.y > .45 || Math.abs(shoulder.y - left.y) > .25) return false;
  let i = 3;
  while (i < n - 3 && !at(i).on) {
    if (at(i).x > at(i - 1).x || at(i).y > at(i - 1).y) return false;
    i++;
  }
  if (i < 5 || i >= n - 3 || at(i).y !== -1 || at(i).x !== -1 || !at(i + 1).on
    || at(i + 1).x !== -1 || at(i + 1).y <= -.95 || at(i + 1).y > -.35) return false;
  let curve = false;
  for (i += 2; i < n - 1; i++) {
    const p = at(i);
    if (p.x > .55 || p.y < at(i - 1).y || p.y > left.y + .05) return false;
    if (!p.on) curve = true;
  }
  return curve && at(-2).on && at(-2).y === left.y && at(-2).x > -.55;
}

export function markContour(glyph: Buffer) {
  if (glyph.length < 15 || glyph.readInt16BE(0) !== 1) return;
  const count = glyph.readUInt16BE(10) + 1;
  if (count < 4 || count > 64) return;
  const x = glyph.readInt16BE(2), y = glyph.readInt16BE(4);
  const width = glyph.readInt16BE(6) - x, height = glyph.readInt16BE(8) - y;
  if (width <= 0 || height <= 0) return;
  const round = Math.abs(width - height) <= .08 * width;
  if (!round && (width < .25 * height || width > .6 * height)) return;
  const points = readPoints(glyph, count);
  if (!points) return;
  for (const p of points) {
    p.x = 2 * (p.x - x) / width - 1;
    p.y = 2 * (p.y - y) / height - 1;
    if (Math.abs(p.x) > 1 || Math.abs(p.y) > 1) return;
  }
  const shape = round ? (square(points) ? 'filled-square' : circle(points) ? 'filled-circle' : undefined)
    : comma(points) ? 'raised-comma' : undefined;
  if (shape) return { shape, x, y, width, height } as const;
}
