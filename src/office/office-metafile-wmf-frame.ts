import { visitWmf } from './office-metafile.js';
import { restoredWmfStateIndex, wmfPoint } from './office-metafile-wmf-state.js';

type Point = readonly [x: number, y: number];

const MAP_MODE = 0x0103;
const WINDOW_ORIGIN = 0x020b;
const WINDOW_EXTENT = 0x020c;
const SAVE_DC = 0x001e;
const RESTORE_DC = 0x0127;
const ESCAPE = 0x0626;
const MF_COMMENT = 0x000f;

const MAPPING_OPCODES = new Set([0x03, 0x0d, 0x0e, 0x0f, 0x10, 0x11, 0x12, 0x49]);
const WINDOW_INDEPENDENT_RECORDS = new Set([
  0x0102, 0x0104, 0x0106, 0x0107, 0x0108, 0x012e, 0x0201, 0x0209, // Drawing modes and colors
  0x00f7, 0x0234, 0x0035, // Palette
  0x02fa, 0x02fb, 0x02fc, 0x0142, 0x012d, 0x01f0, // GDI objects
]);

export function standardWmfFrame(data: Buffer, fail: (message: string) => never) {
  let origin: Point | undefined, extent: Point | undefined, mapMode: number | undefined;
  let canReplaceOrigin = false, canReplaceExtent = false;
  let pendingOrigin: Point | undefined, pendingExtent: Point | undefined;
  let largestExtent: Point | undefined;
  let windowPhases = 0, savedStates = 0;

  const { end, padding } = visitWmf(data, 0, fail, (position, type, size) => {
    const opcode = type & 0xff;
    if (type === MAP_MODE && size === 4 && !extent && mapMode === undefined) {
      mapMode = data.readUInt16LE(position + 6);
      if (mapMode === 7 || mapMode === 8) return;
    }
    if (MAPPING_OPCODES.has(opcode)) fail('Standard WMF mapping changes have no verified frame.');
    if (opcode === 0x0b || opcode === 0x0c) {
      const isOrigin = type === WINDOW_ORIGIN;
      if ((!isOrigin && type !== WINDOW_EXTENT) || size !== 5) fail('Standard WMF window record is invalid.');
      if (savedStates) fail('Standard WMF window changes cross a saved device context.');
      const value = wmfPoint(data, position);
      if (!isOrigin && (value[0] <= 0 || value[1] <= 0)) fail('Standard WMF has no verified positive logical frame.');
      if (largestExtent) {
        if (mapMode === 7 || (isOrigin ? pendingOrigin : pendingExtent)) {
          fail('Standard WMF window changes have no verified frame.');
        }
        if (isOrigin) pendingOrigin = value;
        else pendingExtent = value;
      } else if (isOrigin) {
        if (origin && !canReplaceOrigin) fail('Standard WMF window origin changes have no verified frame.');
        origin = value;
        canReplaceOrigin = false;
      } else {
        if (extent && !canReplaceExtent) fail('Standard WMF window extent changes have no verified frame.');
        extent = value;
        canReplaceExtent = false;
      }
      return;
    }
    if (type === ESCAPE) {
      if (extent && !largestExtent && mapMode !== 7 && data.readUInt16LE(position + 6) === MF_COMMENT) {
        canReplaceOrigin = true;
        canReplaceExtent = true;
      }
      return;
    }
    // META_SETMAPPERFLAGS sets font selection policy, not window geometry.
    if (type === 0x0231 && size === 5) return;
    if (WINDOW_INDEPENDENT_RECORDS.has(type)) return;

    if (!type) {
      if (pendingOrigin || pendingExtent) fail('Standard WMF window changes have no subsequent playback to verify their frame.');
      return;
    }
    if (!extent) fail('Standard WMF playback precedes its verified frame.');
    if (pendingOrigin || pendingExtent) {
      if (!pendingOrigin || !pendingExtent || !largestExtent ||
        pendingExtent[0] * largestExtent[1] !== largestExtent[0] * pendingExtent[1]) {
        fail('Standard WMF playback windows have no verified common aspect ratio.');
      }
      if (pendingExtent[0] > largestExtent[0]) largestExtent = pendingExtent;
      windowPhases++;
      pendingOrigin = pendingExtent = undefined;
    } else if (!largestExtent) {
      largestExtent = extent;
      windowPhases = 1;
    }

    if (opcode === (SAVE_DC & 0xff)) {
      if (type !== SAVE_DC || size !== 3) fail('Standard WMF save record is invalid.');
      savedStates++;
    } else if (opcode === (RESTORE_DC & 0xff)) {
      if (type !== RESTORE_DC || size !== 4) fail('Standard WMF restore record is invalid.');
      savedStates = restoredWmfStateIndex(data.readInt16LE(position + 6), savedStates);
      if (savedStates < 0) fail('Standard WMF restore references a state outside its verified frame.');
    }
  });

  const frameExtent = largestExtent ?? extent;
  if (!frameExtent) return fail('Standard WMF has no verified positive logical frame.');
  const [x, y] = windowPhases > 1 ? [0, 0] : origin ?? [0, 0];
  const bounds = [x, y, x + frameExtent[0], y + frameExtent[1]];
  if (Math.min(...bounds) < -32768 || Math.max(...bounds) > 32767) {
    fail('Standard WMF frame cannot be represented by a placeable wrapper.');
  }
  return { end, padding, extent: frameExtent, bounds, windowPhases: Math.max(1, windowPhases) };
}
