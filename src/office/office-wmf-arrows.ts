// A short standalone sign may be drawn using straight segments and
// triangular polygons. Require complete coverage, including the other end
// of each shaft. Lines from a larger drawing are never matched separately.
type Point = [x: number, y: number];
type Segment = [Point, Point];
const equal = ([x, y]: Point, p: Point) => x === p[0] && y === p[1];

function head(line: Segment, polygon: Point[]) {
  const [a, b] = line;
  const tips = polygon.filter(p => equal(a, p) || equal(b, p));
  if (tips.length !== 1) return;
  const tip = tips[0]!, right = tip[0] === Math.max(a[0], b[0]);
  const width = Math.abs(a[0] - b[0]);
  let up = false, down = false;
  for (const point of polygon) {
    if (point === tip) continue;
    const depth = (tip[0] - point[0]) * (right ? 1 : -1);
    const height = point[1] - tip[1];
    if (depth <= 0 || depth > width / 3 || Math.abs(height) > depth) return;
    if (height < 0) up = true;
    if (height > 0) down = true;
  }
  const [p, q, r] = polygon;
  if (p && q && r && (q[0] - p[0]) * (r[1] - p[1]) !== (q[1] - p[1]) * (r[0] - p[0])) return { right, up, down };
}

function triangle(segments: Segment[], x: number, y: number, width: number) {
  const bottom = segments.find(([a, b]) => a[1] === b[1]);
  if (!bottom || segments.length !== 3) return;
  const [a, b] = bottom, base = Math.abs(a[0] - b[0]);
  const [left, right] = segments.filter(s => s !== bottom);
  if (!left || !right) return;
  const tip = left.find(p => p[1] > y && p[1] < a[1]);
  if (!tip || !right.some(p => equal(tip, p)) || !base || base >= width / 2) return;
  const height = a[1] - tip[1];
  return [a, b].every(p => [...left, ...right].some(q => equal(p, q)))
    && height >= .6 * base && height <= 1.2 * base
    && Math.abs(tip[0] - x) <= width * .1 && Math.abs(tip[0] - (a[0] + b[0]) / 2) < .1 * base;
}

export function wmfArrowRows(data: Buffer, offsets: number[], label: { text: string; x: number; right: number; y: number }) {
  const lines: Segment[] = [], heads: Point[][] = [];
  let move: Point | undefined;
  const w = data.readInt16LE(10), h = data.readInt16LE(12);
  const outside = ([x, y]: Point) => x < 0 || x > w || y < 0 || y > h;
  for (const pos of offsets) {
    const type = data.readUInt16LE(pos + 4), words = data.readUInt32LE(pos);
    if (type === 0x324 && words === 10 && data.readUInt16LE(pos + 6) === 3) {
      heads.push([8, 12, 16].map(i => [data.readInt16LE(pos + i), data.readInt16LE(pos + i + 2)]));
    } else if (words === 5 && (type === 0x214 || type === 0x213)) {
      const point: Point = [data.readInt16LE(pos + 8), data.readInt16LE(pos + 6)];
      if (type === 0x214 && !move) move = point;
      else if (type === 0x213 && move) { lines.push([move, point]); move = undefined; }
      else return;
    } else return;
  }
  if (move || !heads.length || heads.length > 2 || heads.some(p => p.some(outside))
    || lines.some(p => p.some(outside))) return;
  const horizontal = lines.filter(([a, b]) => a[1] === b[1]).sort(([a], [b]) => a[1] - b[1]);
  const first = horizontal[0];
  if (!first || !/^[\p{L} ]{2,24}$/u.test(label.text)) return;
  const [a, b] = first, width = Math.abs(a[0] - b[0]);
  if (a[1] <= label.y || label.x < Math.min(a[0], b[0]) || label.right > Math.max(a[0], b[0])) return;
  const shafts = horizontal.slice(0, heads.length), rest = lines.filter(line => !shafts.includes(line));
  const used = new Set<Point[]>(), arrows = [];
  for (const line of shafts) {
    if (![a, b].every(p => line.some(q => p[0] === q[0]))) return;
    const matches = heads.map(polygon => ({ polygon, arrow: head(line, polygon) })).filter(item => item.arrow);
    const match = matches[0];
    if (!match?.arrow || matches.length !== 1 || used.has(match.polygon)) return;
    used.add(match.polygon);
    arrows.push(match.arrow);
  }
  if (used.size !== heads.length) return;
  const [top, bottom] = arrows, lastY = shafts.at(-1)![0][1];
  if (!top) return;
  let symbol = top.right ? '→' : '←';
  if (bottom) {
    if (top.right === bottom.right || lastY <= a[1] || lastY - a[1] >= width / 3) return;
    if (top.up && top.down && bottom.up && bottom.down) symbol = top.right ? '⇄' : '⇆';
    else if (top.up && !top.down && !bottom.up && bottom.down) symbol = top.right ? '⇌' : '⇋';
    else return;
  }
  if (rest.length && !triangle(rest, (a[0] + b[0]) / 2, lastY, width)) return;
  return [label.text, symbol, ...(rest.length ? ['△'] : [])];
}
