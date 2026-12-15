import { createHash } from 'node:crypto';
import { createRequire } from 'node:module';
import { isAbsolute, join } from 'node:path';
import { asciiAliasForCjkFont, codePageForCharset, fontFamiliesMatch, GDI_CHARSET_ANSI, GDI_CHARSET_DEFAULT, GDI_CHARSET_SYMBOL } from '../font/font-charset.js';
import { FontCatalog, sharedFontCatalog } from '../font/font-catalog.js';
import { inspectMetafileFonts, type MetafileFontUsage } from './office-metafile-inspect.js';
import { rewriteEmfMissingSymbolFonts, type EmfSymbolFallbackPlan } from './office-metafile-symbol-rewrite.js';
import { symbolFontTable } from '../font/symbol-maps.js';

const require = createRequire(import.meta.url);
const prebuild = process.platform === 'win32' && (process.arch === 'x64' || process.arch === 'arm64')
  ? `@koromix/koffi-win32-${process.arch}` : undefined;

const FR_PRIVATE = 0x10;
const GGI_MARK_NONEXISTING_GLYPHS = 0x01;
const MAX_REGISTERED_PRIVATE_FONTS = 128;

export interface MetafileFontEntryReport {
  requested: string;
  charset: number;
  resolved?: string;
  status: 'exact' | 'private-registered' | 'symbol-unicode-fallback' | 'substituted' | 'missing';
  sourceSha256?: string;
  basis?: string;
  missingGlyphCount?: number;
  unverifiedGlyphCount?: number;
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
    unverifiedGlyphCount: number;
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
      const sample = sampleCodePoints?.filter(cp => cp > 0x20) ?? [];
      const unavailable = { actual: '', missingGlyphCount: 0, unverifiedGlyphCount: sample.length };
      const hdc = createDc(null);
      if (!hdc) return unavailable;
      try {
        const faceArr = new Uint16Array(32);
        for (let i = 0; i < Math.min(faceName.length, 31); i++) faceArr[i] = faceName.charCodeAt(i);
        const hfont = createFont({
          lfHeight: -16, lfWidth: 0, lfEscapement: 0, lfOrientation: 0, lfWeight: weight || 400,
          lfItalic: italic ? 1 : 0, lfUnderline: 0, lfStrikeOut: 0, lfCharSet: charset & 0xff,
          lfOutPrecision: 0, lfClipPrecision: 0, lfQuality: 0, lfPitchAndFamily: pitchAndFamily & 0xff,
          lfFaceName: Array.from(faceArr),
        });
        if (!hfont) return unavailable;
        const prev = selectObj(hdc, hfont);
        try {
          if (!prev) return unavailable;
          const out = new Uint16Array(64);
          const count = getTextFace(hdc, 64, out);
          let actual = '';
          for (let i = 0; i < count && out[i] !== 0; i++) actual += String.fromCharCode(out[i]!);
          let missingGlyphCount = 0;
          let unverifiedGlyphCount = sample.length;
          const bmp = sample.filter(cp => cp <= 0xffff);
          if (bmp.length) {
            const chars = new Uint16Array(bmp);
            const indices = new Uint16Array(bmp.length);
            const checked = getGlyphIndices(hdc, chars, bmp.length, indices, GGI_MARK_NONEXISTING_GLYPHS);
            if (checked === bmp.length) {
              unverifiedGlyphCount -= checked;
              for (const index of indices) if (index === 0xffff) missingGlyphCount++;
            }
          }
          return { actual, missingGlyphCount, unverifiedGlyphCount };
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

function unregisterWindowsPrivateFonts(): void {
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

export interface WindowsMetafileFontOptions {
  catalog?: FontCatalog;
  disablePrivateRegistration?: boolean;
}

export async function prepareWindowsMetafile(data: Buffer, options: WindowsMetafileFontOptions = {},
  api = gdi32Api()): Promise<PreparedWindowsMetafile> {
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
  const pendingReports = new Map<string, { report: MetafileFontEntryReport; actual: string; basis: string }>();
  const usages = new Map<string, number>();
  for (const usage of summary.usedFonts) {
    const family = usage.faceName.toLowerCase();
    usages.set(family, (usages.get(family) ?? 0) + 1);
  }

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
    const family = usage.faceName.toLowerCase();
    let fallback: { plan: EmfSymbolFallbackPlan; actual: string; basis: string } | undefined;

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

    if (!exact && usage.canonicalSymbol && !usage.usedWithGlyphIndex && !summary.hasEmfPlusText && usages.get(family) === 1) {
      const table = symbolFontTable(usage.canonicalSymbol);
      const mapped = usage.symbolBytes.map(byte => table?.bytes.get(byte));
      const unmapped = mapped.filter(text => text === undefined).length + usage.sampleCodePoints.length;
      const multipleUnits = mapped.some(text => text !== undefined && text.length !== 1);
      if (unmapped) {
        warnings.push(`Metafile font "${usage.faceName}" contains ${unmapped} code(s) without a verified Unicode equivalent for Windows rendering.`);
      }
      if (multipleUnits) {
        warnings.push(`Metafile font "${usage.faceName}" requires multi-unit Unicode replacements that Windows metafile substitution cannot preserve with the source character spacing.`);
      }
      if (table && mapped.length && !unmapped && !multipleUnits) {
        const verifiedPoints = new Set(mapped.map(text => text!.charCodeAt(0)));
        const targetPoints = [...verifiedPoints];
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
          if (fontFamiliesMatch(replacementFace, verify.actual) && !verify.missingGlyphCount && !verify.unverifiedGlyphCount) {
            fallback = {
              plan: { canonicalSymbol: usage.canonicalSymbol, replacementFace, verifiedPoints },
              actual: verify.actual,
              basis: `verified-symbol-map-unicode-fallback:${table.evidence.mapVersion}`,
            };
          }
        }
      }
    }

    if (status === 'missing') {
      status = probe.actual ? 'substituted' : 'missing';
      if (usage.usedWithGlyphIndex) {
        warnings.push(`Metafile font "${usage.faceName}" is unavailable and text uses glyph indices; substituted font "${probe.actual || 'unknown'}" may display wrong glyphs.`);
      } else if (usage.canonicalSymbol && !fallback) {
        warnings.push(`Metafile symbol font "${usage.faceName}" is unavailable; substituted font "${probe.actual || 'unknown'}" may display wrong symbols.`);
      } else if (probe.missingGlyphCount > 0) {
        warnings.push(`Metafile font "${usage.faceName}" is unavailable; substituted font "${probe.actual || 'unknown'}" is missing ${probe.missingGlyphCount} glyph(s).`);
      }
    }
    if (probe.unverifiedGlyphCount) {
      warnings.push(`Windows glyph probing could not verify ${probe.unverifiedGlyphCount} code point(s) for metafile font "${usage.faceName}".`);
    }

    const report: MetafileFontEntryReport = {
      requested: usage.faceName,
      charset: usage.charset,
      resolved: probe.actual || undefined,
      status,
      ...(sourceSha256 && { sourceSha256 }),
      ...(basis && { basis }),
      ...(probe.missingGlyphCount > 0 && { missingGlyphCount: probe.missingGlyphCount }),
      ...(probe.unverifiedGlyphCount > 0 && { unverifiedGlyphCount: probe.unverifiedGlyphCount }),
      ...(usage.usedWithGlyphIndex && { glyphIndexUsed: true }),
    };
    reports.push(report);
    if (fallback) {
      missingSymbolFallbacks.set(family, fallback.plan);
      pendingReports.set(family, { report, actual: fallback.actual, basis: fallback.basis });
    }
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
    const result = emfSource && rewriteEmfMissingSymbolFonts(emfSource, missingSymbolFallbacks);
    if (result && result.applied.size) {
      output = result.data;
      rewritten = true;
    }
    for (const [family, { report, actual, basis }] of pendingReports) {
      if (result && result.applied.has(family)) {
        Object.assign(report, { status: 'symbol-unicode-fallback', resolved: actual, basis });
        warnings.push(`Metafile font "${report.requested}" is unavailable; Windows rendering uses verified symbol mappings with "${actual}".`);
      } else {
        warnings.push(`Metafile symbol font "${report.requested}" is unavailable; Windows could not rewrite its symbol text while preserving the source character spacing.`);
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
