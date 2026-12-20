import { mapOfficeArtBounds, type ArtProperties } from '../office/binary-art.js';
import type { OfficeBox } from '../office/office-reading-order.js';

export type DrawingCommand = ['M' | 'L', number, number] | ['C', number, number, number, number, number, number] | ['Z'];
type Point = [number, number];

function arrayWidth(data: Buffer) {
  if (data.length < 6) return;
  const count = data.readUInt16LE(), allocated = data.readUInt16LE(2), tag = data.readUInt16LE(4);
  const width = tag === 0xfff0 ? 4 : tag;
  if (count && count <= 4096 && count <= allocated && data.length === 6 + width * count) return width;
}

function vertices(data: Buffer, values: Map<number, number>, outer: OfficeBox) {
  const width = arrayWidth(data);
  if (width !== 4 && width !== 8 || width === 4 && data.readUInt16LE(4) !== 0xfff0) return;
  const coord = (id: number, fallback = 0) => (values.get(id) ?? fallback) | 0;
  const group: OfficeBox = [coord(0x140), coord(0x141), coord(0x142, 21600), coord(0x143, 21600)];
  const points: Point[] = [];
  for (let offset = 6; offset < data.length; offset += width) {
    const x = width === 4 ? data.readInt16LE(offset) : data.readInt32LE(offset);
    const y = width === 4 ? data.readInt16LE(offset + 2) : data.readInt32LE(offset + 4);
    // Values 0x80000000..7F refer to guides instead of absolute coordinates.
    if (x < -0x7fffff80 || y < -0x7fffff80) return;
    const mapped = mapOfficeArtBounds([x, y, x, y], { group, outer });
    if (!mapped || x < group[0] || x > group[2] || y < group[1] || y > group[3]) return;
    points.push([mapped[0], mapped[1]]);
  }
  return points;
}

// MS-ODRAW shapePath and pSegmentInfo. The only accepted escapes are
// zero-count vertex editing hints. A drawing opcode must consume exactly
// its operands, and End must be the final entry.
export function drawingPath(props: ArtProperties, outer: OfficeBox): DrawingCommand[] | undefined {
  const { values, vertices: raw, segments } = props;
  if (!raw || props.invalidGeometry) return;
  const points = vertices(raw, values, outer);
  if (!points || points.length < 2) return;
  const out: DrawingCommand[] = [];
  let index = 0;
  function advance(curve: boolean, count: number) {
    if (!count || !index || index + count * (curve ? 3 : 1) > points!.length) return false;
    while (count--) {
      const point = points![index++]!;
      if (curve) out.push(['C', ...point, ...points![index++]!, ...points![index++]!]);
      else out.push(['L', ...point]);
    }
    return true;
  }
  if (!segments) {
    const path = values.get(0x144) ?? 1;
    if (path > 3) return;
    out.push(['M', ...points[index++]!]);
    const count = (points.length - 1) / (path >= 2 ? 3 : 1);
    if (!Number.isInteger(count) || !advance(path >= 2, count)) return;
    if (path & 1) out.push(['Z']);
    return out;
  }
  if (arrayWidth(segments) !== 2) return;
  let closed = false;
  for (let offset = 6; offset < segments.length; offset += 2) {
    const instruction = segments.readUInt16LE(offset);
    const operation = instruction >>> 13, count = instruction & 0x1fff;
    if (instruction === 0x8000) {
      if (offset + 2 === segments.length && index === points.length && out.length > 1) return out;
      return;
    }
    if (closed) return;
    if (operation <= 1) {
      if (!advance(operation === 1, count)) return;
    } else if (instruction === 0x4000 && !index) {
      out.push(['M', ...points[index++]!]);
    } else if (instruction === 0x6001 && out.length > 1) {
      closed = true;
      out.push(['Z']);
    } else if (!index || instruction < 0xac00 || instruction > 0xb400 || (instruction & 255)) return;
  }
}

// Serialize only the supported opcodes and verified numbers in the stored plan.
export function pathText(commands: DrawingCommand[], precision: number): string {
  return commands.map(([kind, ...points]) => {
    if (!['M', 'L', 'C', 'Z'].includes(kind)) throw new TypeError('Invalid drawing path.');
    return kind + points.map(v => Number(v.toFixed(precision))).join(',');
  }).join(' ');
}
