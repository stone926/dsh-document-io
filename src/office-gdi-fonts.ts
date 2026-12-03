import { createHash } from 'node:crypto';
import { createRequire } from 'node:module';
import { isAbsolute, join } from 'node:path';
import { asciiAliasForCjkFont, codePageForCharset, fontFamiliesMatch, GDI_CHARSET_ANSI, GDI_CHARSET_DEFAULT, GDI_CHARSET_SYMBOL } from './font-charset.js';
import { FontCatalog, sharedFontCatalog } from './font-catalog.js';
import { inspectMetafileFonts, type MetafileFontUsage } from './office-metafile-inspect.js';
import { decodeSymbol, symbolFontTable } from './symbol-maps.js';

const require = createRequire(import.meta.url);
const prebuild = process.platform === 'win32' && (process.arch === 'x64' || process.arch === 'arm64')
  ? `@koromix/koffi-win32-${process.arch}` : undefined;

const FR_PRIVATE = 0x10;
const GGI_MARK_NONEXISTING_GLYPHS = 0x01;
const ETO_GLYPH_INDEX = 0x0010;
const MAX_REGISTERED_PRIVATE_FONTS = 128;

export interface MetafileFontEntryReport {
  requested: string;
  charset: number;
  resolved?: string;
  status: 'exact' | 'private-registered' | 'symbol-unicode-fallback' | 'substituted' | 'missing';
  sourceSha256?: string;
  basis?: string;
  missingGlyphCount?: number;
  glyphIndexUsed?: boolean;
}

export interface MetafileFontReport {
  backend: 'windows-gdiplus' | 'metafile-svg';
  fontEnvironmentDigest: string;
  fonts: MetafileFontEntryReport[];
  warnings: string[];
}

export interface PreparedWindowsMetafile {
  data: Buffer;
  report: MetafileFontReport;
  rewritten: boolean;
}

interface Gdi32Api {
  acp: number;
  probe(faceName: string, charset: number, weight: number, italic: boolean, pitchAndFamily: number, sampleCodePoints?: readonly number[]): {
    actual: string;
    missingGlyphCount: number;
  };
  addPrivateFont(path: string): boolean;
  removePrivateFont(path: string): boolean;
  wmfToEmf(wmf: Buffer): Buffer | undefined;
}

function toUtf16Z(text: string): Uint16Array {
  const arr = new Uint16Array(text.length + 1);
  for (let i = 0; i < text.length; i++) arr[i] = text.charCodeAt(i);
  return arr;
}

function startGdi32(): Gdi32Api | undefined {
  const root = process.env.SystemRoot ?? '';
  if (!prebuild || !isAbsolute(root)) return undefined;
  try {
    const ffi = require(prebuild) as {
      load(file: string): { func<Args extends unknown[], Result>(proto: string): (...args: Args) => Result };
      struct(name: string, members: Record<string, unknown>): unknown;
      array(type: string, len: number): unknown;
    };
    const system = join(root, 'System32');
    const gdi32 = ffi.load(join(system, 'gdi32.dll'));
    const kernel32 = ffi.load(join(system, 'kernel32.dll'));
    ffi.struct('DocioGdiLogFontW', {
      lfHeight: 'int32', lfWidth: 'int32', lfEscapement: 'int32', lfOrientation: 'int32', lfWeight: 'int32',
      lfItalic: 'uint8', lfUnderline: 'uint8', lfStrikeOut: 'uint8', lfCharSet: 'uint8',
      lfOutPrecision: 'uint8', lfClipPrecision: 'uint8', lfQuality: 'uint8', lfPitchAndFamily: 'uint8',
      lfFaceName: ffi.array('uint16', 32),
    });
    ffi.struct('DocioMetafilePict', {
      mm: 'int32',
      xExt: 'int32',
      yExt: 'int32',
      hMF: 'void *',
    });
    const getAcp = kernel32.func<[], number>('uint32 __stdcall GetACP()');
    const createDc = gdi32.func<[null], bigint | null>('void * __stdcall CreateCompatibleDC(void *hdc)');
    const deleteDc = gdi32.func<[bigint], number>('int __stdcall DeleteDC(void *hdc)');
    const createFont = gdi32.func<[Record<string, unknown>], bigint | null>('void * __stdcall CreateFontIndirectW(const DocioGdiLogFontW *lplf)');
    const selectObj = gdi32.func<[bigint, bigint], bigint | null>('void * __stdcall SelectObject(void *hdc, void *h)');
    const deleteObj = gdi32.func<[bigint], number>('int __stdcall DeleteObject(void *ho)');
    const getTextFace = gdi32.func<[bigint, number, Uint16Array], number>('int __stdcall GetTextFaceW(void *hdc, int c, _Out_ uint16 *lpName)');
    const getGlyphIndices = gdi32.func<[bigint, Uint16Array, number, Uint16Array, number], number>(
      'uint32 __stdcall GetGlyphIndicesW(void *hdc, const uint16 *lpstr, int c, _Out_ uint16 *pgi, uint32 fl)');
    const addFont = gdi32.func<[Uint16Array, number, null], number>('int __stdcall AddFontResourceExW(const uint16 *name, uint32 fl, void *res)');
    const removeFont = gdi32.func<[Uint16Array, number, null], number>('int __stdcall RemoveFontResourceExW(const uint16 *name, uint32 fl, void *res)');
    const setWinMetaFileBits = gdi32.func<[number, Buffer, bigint | null, Record<string, unknown> | null], bigint | null>(
      'void * __stdcall SetWinMetaFileBits(uint32 nSize, const uint8 *lpMeta16Data, void *hdcRef, const DocioMetafilePict *lpMFP)');
    const getEnhMetaFileBits = gdi32.func<[bigint, number, Buffer | null], number>(
      'uint32 __stdcall GetEnhMetaFileBits(void *hEMF, uint32 nSize, _Out_ uint8 *lpData)');
    const deleteEnhMetaFile = gdi32.func<[bigint], number>('int __stdcall DeleteEnhMetaFile(void *hemf)');

    const acp = getAcp();
    const probe = (faceName: string, charset: number, weight: number, italic: boolean, pitchAndFamily: number, sampleCodePoints?: readonly number[]) => {
      const hdc = createDc(null);
      if (!hdc) return { actual: '', missingGlyphCount: 0 };
      try {
        const faceArr = new Uint16Array(32);
        for (let i = 0; i < Math.min(faceName.length, 31); i++) faceArr[i] = faceName.charCodeAt(i);
        const hfont = createFont({
          lfHeight: -16, lfWidth: 0, lfEscapement: 0, lfOrientation: 0, lfWeight: weight || 400,
          lfItalic: italic ? 1 : 0, lfUnderline: 0, lfStrikeOut: 0, lfCharSet: charset & 0xff,
          lfOutPrecision: 0, lfClipPrecision: 0, lfQuality: 0, lfPitchAndFamily: pitchAndFamily & 0xff,
          lfFaceName: Array.from(faceArr),
        });
        if (!hfont) return { actual: '', missingGlyphCount: 0 };
        const prev = selectObj(hdc, hfont);
        try {
          const out = new Uint16Array(64);
          const count = getTextFace(hdc, 64, out);
          let actual = '';
          for (let i = 0; i < count && out[i] !== 0; i++) actual += String.fromCharCode(out[i]!);
          let missingGlyphCount = 0;
          if (sampleCodePoints && sampleCodePoints.length) {
            const bmp = sampleCodePoints.filter(cp => cp > 0x20 && cp <= 0xffff);
            if (bmp.length) {
              const chars = new Uint16Array(bmp);
              const indices = new Uint16Array(bmp.length);
              const ok = getGlyphIndices(hdc, chars, bmp.length, indices, GGI_MARK_NONEXISTING_GLYPHS);
              if (ok !== 0xffffffff) {
                for (let i = 0; i < bmp.length; i++) if (indices[i] === 0xffff) missingGlyphCount++;
              }
            }
          }
          return { actual, missingGlyphCount };
        } finally {
          if (prev) selectObj(hdc, prev);
          deleteObj(hfont);
        }
      } finally {
        deleteDc(hdc);
      }
    };

    const wmfToEmf = (wmf: Buffer): Buffer | undefined => {
      const placeable = wmf.length >= 22 && wmf.readUInt32LE(0) === 0x9ac6cdd7;
      const body = placeable ? wmf.subarray(22) : wmf;
      let mfp: Record<string, unknown> | null = null;
      if (placeable) {
        const inch = wmf.readUInt16LE(14);
        const spanX = wmf.readInt16LE(10) - wmf.readInt16LE(6);
        const spanY = wmf.readInt16LE(12) - wmf.readInt16LE(8);
        if (inch > 0 && spanX > 0 && spanY > 0) {
          mfp = {
            mm: 8,
            xExt: Math.max(1, Math.round(spanX * 2540 / inch)),
            yExt: Math.max(1, Math.round(spanY * 2540 / inch)),
            hMF: null,
          };
        }
      }
      const hdc = createDc(null);
      try {
        const hemf = setWinMetaFileBits(body.length, body, hdc, mfp);
        if (!hemf) return undefined;
        try {
          const needed = getEnhMetaFileBits(hemf, 0, null);
          if (!needed || needed > 64 * 1024 * 1024) return undefined;
          const out = Buffer.allocUnsafe(needed);
          const written = getEnhMetaFileBits(hemf, needed, out);
          return written === needed ? out : undefined;
        } finally {
          deleteEnhMetaFile(hemf);
        }
      } finally {
        if (hdc) deleteDc(hdc);
      }
    };

    return {
      acp,
      probe,
      addPrivateFont: (path: string) => addFont(toUtf16Z(path), FR_PRIVATE, null) > 0,
      removePrivateFont: (path: string) => removeFont(toUtf16Z(path), FR_PRIVATE, null) !== 0,
      wmfToEmf,
    };
  } catch {
    return undefined;
  }
}

let cachedGdi32: Gdi32Api | null | undefined;
function gdi32Api(): Gdi32Api | undefined {
  if (cachedGdi32 === undefined) cachedGdi32 = startGdi32() ?? null;
  return cachedGdi32 ?? undefined;
}

const registeredPrivateFonts = new Map<string, { path: string; sha256: string }>();
let environmentDigest = 'windows-gdi-default-v1';

function recomputeEnvironmentDigest(): void {
  if (!registeredPrivateFonts.size) {
    environmentDigest = 'windows-gdi-default-v1';
    return;
  }
  const items = [...registeredPrivateFonts.values()].map(item => item.sha256).sort();
  environmentDigest = 'windows-gdi-v1-' + createHash('sha256').update(items.join(',')).digest('hex').slice(0, 16);
}

export function currentWindowsFontEnvironmentDigest(): string {
  return environmentDigest;
}

export function unregisterWindowsPrivateFonts(): void {
  const api = gdi32Api();
  if (api) {
    for (const { path } of registeredPrivateFonts.values()) {
      try { api.removePrivateFont(path); } catch {}
    }
  }
  registeredPrivateFonts.clear();
  recomputeEnvironmentDigest();
}

process.once('exit', unregisterWindowsPrivateFonts);

function patchWmfFontRecords(wmf: Buffer, patches: readonly { offset: number; faceAscii?: string; charset?: number }[]): Buffer {
  if (!patches.length) return wmf;
  const copy = Buffer.from(wmf);
  for (const patch of patches) {
    const { offset } = patch;
    if (offset + 24 > copy.length) continue;
    const byteLen = copy.readUInt32LE(offset) * 2;
    if (offset + byteLen > copy.length) continue;
    if (patch.charset !== undefined) copy[offset + 19] = patch.charset & 0xff;
    if (patch.faceAscii !== undefined) {
      const maxLen = Math.min(32, byteLen - 24);
      if (maxLen > 1) {
        copy.fill(0, offset + 24, offset + 24 + maxLen);
        copy.write(patch.faceAscii.slice(0, maxLen - 1), offset + 24, 'ascii');
      }
    }
  }
  return copy;
}

function patchEmfFontCharsets(emf: Buffer, offsets: readonly number[]): Buffer {
  if (!offsets.length) return emf;
  const copy = Buffer.from(emf);
  for (const offset of offsets) {
    if (offset + 40 <= copy.length) copy[offset + 35] = GDI_CHARSET_SYMBOL;
  }
  return copy;
}

interface EmfSymbolFallbackPlan {
  canonicalSymbol: string;
  replacementFace: string;
}

export function rewriteEmfMissingSymbolFonts(emf: Buffer, replacements: ReadonlyMap<string, EmfSymbolFallbackPlan>): Buffer {
  if (emf.length < 108 || emf.readUInt32LE(0) !== 1 || emf.toString('latin1', 40, 44) !== ' EMF') return emf;
  const headerSize = emf.readUInt32LE(4);
  const end = Math.min(emf.length, emf.readUInt32LE(48));
  const chunks: Buffer[] = [Buffer.from(emf.subarray(0, headerSize))];
  const fontPlans = new Map<number, EmfSymbolFallbackPlan | null>();
  const stack: (EmfSymbolFallbackPlan | null | undefined)[] = [];
  let activePlan: EmfSymbolFallbackPlan | null | undefined;
  let modified = false;

  let pos = headerSize;
  while (pos + 8 <= end) {
    const type = emf.readUInt32LE(pos);
    const size = emf.readUInt32LE(pos + 4);
    if (size < 8 || pos + size > end) return emf;
    let record = emf.subarray(pos, pos + size);

    if (type === 82 && size >= 104) {
      const ihFont = record.readUInt32LE(8);
      const faceName = record.subarray(40, 104).toString('utf16le').replace(/\0.*$/, '').trim();
      const plan = replacements.get(faceName.toLowerCase()) ?? null;
      fontPlans.set(ihFont, plan);
      if (plan) {
        const patched = Buffer.from(record);
        patched[35] = GDI_CHARSET_DEFAULT;
        patched.fill(0, 40, 104);
        const encoded = Buffer.from(plan.replacementFace.slice(0, 31), 'utf16le');
        encoded.copy(patched, 40);
        record = patched;
        modified = true;
      }
    } else if (type === 37 && size >= 12) {
      const ihObject = record.readUInt32LE(8);
      if (ihObject >= 0x80000000) {
        if (ihObject >= 0x8000000a && ihObject <= 0x80000011) activePlan = undefined;
      } else if (fontPlans.has(ihObject)) {
        activePlan = fontPlans.get(ihObject);
      }
    } else if (type === 40 && size >= 12) {
      fontPlans.delete(record.readUInt32LE(8));
    } else if (type === 33) {
      stack.push(activePlan);
    } else if (type === 34 && size >= 12) {
      const saved = record.readInt32LE(8);
      if (saved < 0) {
        for (let i = 0; i < -saved && stack.length; i++) activePlan = stack.pop();
      } else if (saved > 0 && saved <= stack.length) {
        activePlan = stack[saved - 1];
        stack.length = saved - 1;
      }
    } else if ((type === 84 || type === 83) && activePlan && size >= 76) {
      const chars = record.readUInt32LE(44);
      const offString = record.readUInt32LE(48);
      const options = record.readUInt32LE(52);
      const offDx = record.readUInt32LE(72);
      const table = symbolFontTable(activePlan.canonicalSymbol);
      if (table && chars > 0 && !(options & ETO_GLYPH_INDEX)) {
        const stride = type === 84 ? 2 : 1;
        if (offString >= 76 && offString + chars * stride <= size) {
          const decodedUnits: number[] = [];
          let anyMapped = false;
          for (let i = 0; i < chars; i++) {
            const raw = type === 84 ? record.readUInt16LE(offString + i * 2) : record[offString + i]!;
            const byte = raw >= 0xf000 && raw <= 0xf0ff ? raw - 0xf000 : raw <= 0xff ? raw : -1;
            const mapped = byte >= 0 ? table.bytes.get(byte) : undefined;
            if (mapped !== undefined && mapped.length === 1) {
              decodedUnits.push(mapped.charCodeAt(0));
              anyMapped = true;
            } else if (raw >= 0xf020 && raw <= 0xf0ff) {
              decodedUnits.push(raw);
            } else {
              decodedUnits.push(raw);
            }
          }
          if (anyMapped) {
            if (type === 84) {
              const patched = Buffer.from(record);
              for (let i = 0; i < chars; i++) patched.writeUInt16LE(decodedUnits[i]!, offString + i * 2);
              record = patched;
              modified = true;
            } else {
              const dxCount = offDx >= 76 && offDx + chars * 4 <= size ? chars : 0;
              const strBytes = chars * 2;
              const strPadded = (strBytes + 3) & ~3;
              const newOffString = 76;
              const newOffDx = dxCount ? newOffString + strPadded : 0;
              const newSize = newOffString + strPadded + dxCount * 4;
              const rebuilt = Buffer.alloc(newSize);
              record.copy(rebuilt, 0, 0, 76);
              rebuilt.writeUInt32LE(84, 0);
              rebuilt.writeUInt32LE(newSize, 4);
              rebuilt.writeUInt32LE(newOffString, 48);
              rebuilt.writeUInt32LE(newOffDx, 72);
              for (let i = 0; i < chars; i++) rebuilt.writeUInt16LE(decodedUnits[i]!, newOffString + i * 2);
              if (dxCount) record.copy(rebuilt, newOffDx, offDx, offDx + dxCount * 4);
              record = rebuilt;
              modified = true;
            }
          }
        }
      }
    }

    chunks.push(record);
    if (type === 14) break;
    pos += size;
  }

  if (!modified) return emf;
  const output = Buffer.concat(chunks);
  output.writeUInt32LE(output.length, 48);
  return output;
}

export interface WindowsMetafileFontOptions {
  catalog?: FontCatalog;
  disablePrivateRegistration?: boolean;
}

export async function prepareWindowsMetafile(data: Buffer, options: WindowsMetafileFontOptions = {}): Promise<PreparedWindowsMetafile> {
  const api = gdi32Api();
  const summary = inspectMetafileFonts(data);
  if (!api || !summary.hasText || !summary.usedFonts.length) {
    return {
      data,
      rewritten: false,
      report: { backend: 'windows-gdiplus', fontEnvironmentDigest: currentWindowsFontEnvironmentDigest(), fonts: [], warnings: [] },
    };
  }

  const catalog = options.catalog ?? sharedFontCatalog();
  const reports: MetafileFontEntryReport[] = [];
  const warnings: string[] = [];
  const wmfPatches: { offset: number; faceAscii?: string; charset?: number }[] = [];
  const emfCharsetPatches: number[] = [];
  const missingSymbolFallbacks = new Map<string, EmfSymbolFallbackPlan>();

  const registerLocalFont = async (usage: MetafileFontUsage): Promise<{
    registered: boolean; sha256?: string; symbolOnly?: boolean;
  }> => {
    if (options.disablePrivateRegistration) return { registered: false };
    const face = await catalog.findExact(usage.faceName, { weight: usage.weight, italic: usage.italic });
    if (!face) return { registered: false };
    const key = face.path.toLowerCase();
    const existing = registeredPrivateFonts.get(key);
    if (existing) {
      return { registered: true, sha256: existing.sha256, symbolOnly: face.isSymbol && !face.hasUnicode };
    }
    if (registeredPrivateFonts.size >= MAX_REGISTERED_PRIVATE_FONTS) return { registered: false };
    if (!api.addPrivateFont(face.path)) return { registered: false };
    const loaded = await catalog.loadFace(face, false);
    const sha256 = loaded?.sha256 ?? createHash('sha256').update(face.path).digest('hex');
    registeredPrivateFonts.set(key, { path: face.path, sha256 });
    recomputeEnvironmentDigest();
    return { registered: true, sha256, symbolOnly: face.isSymbol && !face.hasUnicode };
  };

  for (const usage of summary.usedFonts) {
    if (!usage.faceName) continue;
    const isSymbol = Boolean(usage.canonicalSymbol);
    const samplePoints = isSymbol ? undefined : usage.sampleCodePoints;
    let probeCharset = usage.charset;
    let probe = api.probe(usage.faceName, probeCharset, usage.weight, usage.italic, usage.pitchAndFamily, samplePoints);
    let exact = fontFamiliesMatch(usage.faceName, probe.actual);
    let status: MetafileFontEntryReport['status'] = exact ? 'exact' : 'missing';
    let sourceSha256: string | undefined;
    let basis: string | undefined;

    if (!exact && usage.kind === 'wmf' && usage.rawFaceBytes?.some(b => b >= 0x80)) {
      const targetCp = codePageForCharset(usage.charset);
      const ascii = asciiAliasForCjkFont(usage.faceName);
      if (ascii && targetCp !== undefined && targetCp !== api.acp) {
        const aliasProbe = api.probe(ascii, usage.charset, usage.weight, usage.italic, usage.pitchAndFamily, samplePoints);
        if (fontFamiliesMatch(usage.faceName, aliasProbe.actual) || fontFamiliesMatch(ascii, aliasProbe.actual)) {
          for (const offset of usage.fontRecordOffsets) wmfPatches.push({ offset, faceAscii: ascii });
          probe = aliasProbe;
          exact = true;
          status = 'exact';
          basis = 'cross-locale-ascii-alias';
        }
      }
    }

    if (!exact) {
      const reg = await registerLocalFont(usage);
      if (reg.registered) {
        sourceSha256 = reg.sha256;
        probe = api.probe(usage.faceName, probeCharset, usage.weight, usage.italic, usage.pitchAndFamily, samplePoints);
        exact = fontFamiliesMatch(usage.faceName, probe.actual);
        if (!exact && reg.symbolOnly && probeCharset === GDI_CHARSET_ANSI) {
          const symProbe = api.probe(usage.faceName, GDI_CHARSET_SYMBOL, usage.weight, usage.italic, usage.pitchAndFamily);
          if (fontFamiliesMatch(usage.faceName, symProbe.actual)) {
            probe = symProbe;
            probeCharset = GDI_CHARSET_SYMBOL;
            exact = true;
            if (usage.kind === 'wmf') {
              for (const offset of usage.fontRecordOffsets) wmfPatches.push({ offset, charset: GDI_CHARSET_SYMBOL });
            } else if (usage.kind === 'emf') {
              emfCharsetPatches.push(...usage.fontRecordOffsets);
            }
          }
        }
        if (exact) {
          status = 'private-registered';
          basis = 'windows-gdi-private-font-resource';
        }
      }
    }

    if (!exact && usage.canonicalSymbol && !usage.usedWithGlyphIndex && usage.kind !== 'emf+') {
      const table = symbolFontTable(usage.canonicalSymbol);
      const targetPoints: number[] = [];
      let unmapped = 0;
      for (const byte of usage.symbolBytes) {
        const [mapped] = decodeSymbol(usage.canonicalSymbol, byte.toString(16).toUpperCase().padStart(2, '0'));
        if (mapped) {
          const cp = mapped.codePointAt(0)!;
          if (!targetPoints.includes(cp)) targetPoints.push(cp);
        } else unmapped++;
      }
      if (table && targetPoints.length) {
        const unicodeFace = await catalog.findCovering(targetPoints, { symbolMath: true });
        const replacementFace = unicodeFace?.families[0];
        if (replacementFace) {
          let verify = api.probe(replacementFace, GDI_CHARSET_DEFAULT, usage.weight, usage.italic, 0, targetPoints);
          if (!fontFamiliesMatch(replacementFace, verify.actual) && !options.disablePrivateRegistration && unicodeFace) {
            if (api.addPrivateFont(unicodeFace.path)) {
              const loaded = await catalog.loadFace(unicodeFace, false);
              if (loaded) {
                registeredPrivateFonts.set(unicodeFace.path.toLowerCase(), { path: unicodeFace.path, sha256: loaded.sha256 });
                recomputeEnvironmentDigest();
              }
              verify = api.probe(replacementFace, GDI_CHARSET_DEFAULT, usage.weight, usage.italic, 0, targetPoints);
            }
          }
          if (verify.missingGlyphCount < targetPoints.length) {
            missingSymbolFallbacks.set(usage.faceName.toLowerCase(), {
              canonicalSymbol: usage.canonicalSymbol,
              replacementFace,
            });
            status = 'symbol-unicode-fallback';
            basis = `verified-symbol-map-unicode-fallback:${table.evidence.mapVersion}`;
            probe = verify;
            warnings.push(`Metafile font "${usage.faceName}" is not installed; rendered verified symbol mappings with "${verify.actual}".`);
            if (unmapped > 0) {
              warnings.push(`Metafile font "${usage.faceName}" contains ${unmapped} unmapped symbol code(s) without a verified Unicode equivalent.`);
            }
          }
        }
      }
    }

    if (status === 'missing') {
      status = probe.actual ? 'substituted' : 'missing';
      if (usage.usedWithGlyphIndex) {
        warnings.push(`Metafile font "${usage.faceName}" is unavailable and text uses glyph indices; substituted font "${probe.actual || 'unknown'}" may display wrong glyphs.`);
      } else if (usage.canonicalSymbol) {
        warnings.push(`Metafile symbol font "${usage.faceName}" is unavailable; substituted font "${probe.actual || 'unknown'}" may display wrong symbols.`);
      } else if (probe.missingGlyphCount > 0) {
        warnings.push(`Metafile font "${usage.faceName}" is unavailable; substituted font "${probe.actual || 'unknown'}" is missing ${probe.missingGlyphCount} glyph(s).`);
      }
    }

    reports.push({
      requested: usage.faceName,
      charset: usage.charset,
      resolved: probe.actual || undefined,
      status,
      ...(sourceSha256 && { sourceSha256 }),
      ...(basis && { basis }),
      ...(probe.missingGlyphCount > 0 && { missingGlyphCount: probe.missingGlyphCount }),
      ...(usage.usedWithGlyphIndex && { glyphIndexUsed: true }),
    });
  }

  let output = data;
  let rewritten = false;
  if (summary.format === 'wmf' && wmfPatches.length) {
    output = patchWmfFontRecords(output, wmfPatches);
    rewritten = true;
  } else if (summary.format === 'emf' && emfCharsetPatches.length) {
    output = patchEmfFontCharsets(output, emfCharsetPatches);
    rewritten = true;
  }

  if (missingSymbolFallbacks.size) {
    const emfSource = summary.format === 'emf' ? output : api.wmfToEmf(output);
    if (emfSource) {
      const patchedEmf = rewriteEmfMissingSymbolFonts(emfSource, missingSymbolFallbacks);
      if (patchedEmf !== emfSource) {
        output = patchedEmf;
        rewritten = true;
      }
    }
  }

  return {
    data: output,
    rewritten,
    report: {
      backend: 'windows-gdiplus',
      fontEnvironmentDigest: currentWindowsFontEnvironmentDigest(),
      fonts: reports,
      warnings,
    },
  };
}
