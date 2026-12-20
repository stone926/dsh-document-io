import { emfRecords, emfText, groupMarker, type EmfRecord } from './office-emf-records.js';
import { emfTransform, IDENTITY_TRANSFORM, type SvgTransform } from './office-metafile-transform.js';
import type { PreviewGlyph } from './office-preview-labels.js';

type Rect = [number, number, number, number];
interface State {
  matrix: SvgTransform;
  align: number;
  clip: Rect;
  complex?: boolean;
}

const ordinary = new Set([13, 14, 15, 18, 19, 20, 21, 24, 25, 28, 37, 38, 39, 40, 42, 43, 48, 54, 58, 59, 60,
  61, 62, 63, 64, 70, 76, 82, 85, 86, 87, 88, 89, 90, 91, 92, 95, 98, 115]);
const upright = (m: SvgTransform) => !m.b && !m.c && m.a > 0 && m.d > 0 && Object.values(m).every(Number.isFinite);

// ExtTextOutW uses the reference point or the current position, and
// advances in logical units. Its record bounds are not text coordinates.
function readRun(data: Buffer, state: State, record: EmfRecord, move: EmfRecord | undefined,
  group: number, glyphs: PreviewGlyph[]) {
  const { raw, font, pos } = record;
  const value = emfText(record);
  if (!font || !value || value.length !== raw.readUInt32LE(44) || glyphs.length + value.length > 512
    || /[\ud800-\udfff\u007f-\u009f\u2028-\u202e\u2066-\u2069]/.test(value)
    || raw.readUInt32LE(52) || ![24, 25].includes(state.align) || state.complex
    || !upright(state.matrix) || data.readInt32LE(font.offset + 20) || data.readInt32LE(font.offset + 24)) return false;
  const h = Math.abs(data.readInt32LE(font.offset + 12)), dx = raw.readUInt32LE(72);
  const start = raw.readUInt32LE(48), dxEnd = dx + 4 * value.length;
  if (h <= 0 || h > 1e5 || dx < 76 || dx % 4 || dxEnd > raw.length
    || dx < start + 2 * value.length && start < dxEnd) return false;
  const useCurrent = state.align === 25;
  if (useCurrent && (!move || move.raw.length < 16)) return false;
  let x = useCurrent ? move!.raw.readInt32LE(8) : raw.readInt32LE(36);
  const y = useCurrent ? move!.raw.readInt32LE(12) : raw.readInt32LE(40);
  const { a, d, e, f } = state.matrix, height = h * d;
  const base = y * d + f;
  if (!Number.isFinite(height) || !Number.isFinite(base)) return false;
  const [l, t, r, b] = state.clip;
  for (let i = 0; i < value.length; i++) {
    const step = raw.readInt32LE(dx + i * 4), left = x * a + e;
    if (!Number.isFinite(left) || step < 0 || step > h * 40 || i < value.length - 1 && !step) return false;
    if (value[i]!.trim() && (left < l - 2 || left > r + 2 || base > b + 3 || base - height * .45 < t - 1)) return false;
    glyphs.push({ text: value[i]!, x: left, y: base, height, group, offset: pos });
    x += step;
  }
  return true;
}

// The caller has already identified a single uncropped drawing preview.
// Admit the horizontal GDI text plane only. A relative or rotated drawing
// is still delivered as its saved image.
export function labelPositions(data: Buffer) {
  const records = emfRecords(data);
  if (!records) return;
  const clip: Rect = [data.readInt32LE(8), data.readInt32LE(12), data.readInt32LE(16), data.readInt32LE(20)];
  if (clip[2] <= clip[0] || clip[3] <= clip[1]) return;
  const glyphs: PreviewGlyph[] = [], stack: State[] = [];
  let state: State = { matrix: IDENTITY_TRANSFORM, align: 0, clip };
  let group = 0, ordinal = 0, move: EmfRecord | undefined;
  for (const record of records) {
    const { type, raw } = record;
    if (groupMarker(record, 2)) {
      if (group) return;
      group = ++ordinal;
    } else if (groupMarker(record, 3)) {
      if (!group) return;
      group = 0;
    } else if (type === 33) {
      if (stack.length >= 64) return;
      stack.push({ ...state });
    } else if (type === 34) {
      if (!stack.length || raw.length < 12 || raw.readInt32LE(8) !== -1) return;
      state = stack.pop()!;
      move = undefined;
    } else if (type === 35 || type === 36) {
      const matrix = emfTransform(state.matrix, raw);
      if (!matrix) return;
      state.matrix = matrix;
      move = undefined;
    } else if (type === 10 || type === 12) {
      if (raw.length < 16 || raw.readInt32LE(8) || raw.readInt32LE(12)) return;
    } else if (type === 30) {
      const { a, d, e, f } = state.matrix;
      if (!upright(state.matrix) || raw.length < 24) return;
      const [l, t, r, b] = state.clip;
      state.clip = [Math.max(l, a * raw.readInt32LE(8) + e), Math.max(t, d * raw.readInt32LE(12) + f),
        Math.min(r, a * raw.readInt32LE(16) + e), Math.min(b, d * raw.readInt32LE(20) + f)];
    } else if (type === 75 || type === 67) state.complex = true;
    else if (type === 22 && raw.length >= 12) state.align = raw.readUInt32LE(8);
    else if (type === 27) move = record;
    else if (type === 84) {
      if (!readRun(data, state, record, move, group, glyphs)) return;
      move = undefined;
    } else if (!ordinary.has(type)) return;
    else if (type === 54 || type >= 88 && type <= 92) move = undefined;
  }
  if (!stack.length && !group && glyphs.length) return glyphs;
}
