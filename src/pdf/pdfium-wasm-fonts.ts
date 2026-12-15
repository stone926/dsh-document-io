import type { Callback, PdfRuntimeModule, Ptr } from '@embedpdf/engine-runtime';
import { fontFamiliesMatch } from '../font/font-charset.js';
import {
  cjkCharsetForFontName,
  discoverPdfiumFallbackFaces,
  fontFaceIdentity,
  pdfiumCjkLocales,
  unavailableCjkWarnings,
  type PdfiumSystemFace,
} from './pdfium-system-font-files.js';

const TTCF = 0x74746366;
function requestedCharset(charset: number, name: string) {
  return pdfiumCjkLocales.has(charset) ? charset : cjkCharsetForFontName(name);
}

const ptr = (value: unknown) => BigInt(Number(value) >>> 0) as Ptr;

function findNamedFace(faces: readonly PdfiumSystemFace[], requested: string): number {
  if (!requested) return -1;
  const exact = faces.findIndex(face => face.family === requested);
  if (exact >= 0) return exact;
  return faces.findIndex(face => face.aliases.some(alias => fontFamiliesMatch(requested, alias)));
}

export async function installPdfiumWasmFonts(
  module: PdfRuntimeModule,
  discovered?: { faces: PdfiumSystemFace[]; symbolFallback?: PdfiumSystemFace; missing: string[] },
) {
  const { faces: cjkFaces, symbolFallback, missing } = discovered ?? await discoverPdfiumFallbackFaces();
  const allFaces = symbolFallback && !cjkFaces.some(f => f.sha256 === symbolFallback.sha256 && f.faceIndex === symbolFallback.faceIndex)
    ? [...cjkFaces, symbolFallback]
    : [...cjkFaces];
  const { mem, cb, fn } = module;
  const pointers: Ptr[] = [];
  const callbacks: Callback[] = [];
  let trace: Set<number> | undefined;
  function allocate(data: Uint8Array) {
    const pointer = mem.alloc(data.byteLength);
    if (!pointer) throw new Error('Cannot allocate the PDFium system font interface.');
    pointers.push(pointer);
    mem.writeBytes(pointer, data);
    return pointer;
  }
  try {
    const names = allFaces.map(face => Buffer.from(`${face.family}\0`));
    const namePointers = names.map(allocate);
    const info = allocate(Buffer.alloc(36));
    mem.poke(info, 'i32', 1);
    function register(slot: number, signature: string, callback: (...args: unknown[]) => unknown) {
      const handle = cb.register(signature, callback);
      callbacks.push(handle);
      mem.poke(info, 'ptr', handle, slot * 4);
    }
    function output(data: Uint8Array | undefined, destination: unknown, length: unknown) {
      if (!data) return 0;
      if (destination && (Number(length) >>> 0) >= data.byteLength) mem.writeBytes(ptr(destination), data);
      return data.byteLength;
    }
    register(2, 'vii', (_self, mapper) => {
      allFaces.forEach((face, index) => fn.FPDF_AddInstalledFont(ptr(mapper), namePointers[index]!, face.charset));
    });
    register(3, 'iiiiiiii', (_self, _weight, _italic, charset, _pitch, name, exact) => {
      const requested = name ? mem.readU8String(ptr(name)) : '';
      const named = findNamedFace(allFaces, requested);
      if (named >= 0) {
        if (exact) mem.poke(ptr(exact), 'i32', 1);
        return named + 1;
      }
      const code = requestedCharset(Number(charset), requested);
      if (exact) mem.poke(ptr(exact), 'i32', 0);
      if (code === undefined) return 0;
      const index = allFaces.findIndex(face => face.charset === code);
      if (index < 0) trace?.add(code);
      return index + 1;
    });
    register(4, 'iii', (_self, name) => {
      const requested = name ? mem.readU8String(ptr(name)) : '';
      return findNamedFace(allFaces, requested) + 1;
    });
    register(5, 'iiiiii', (_self, handle, table, destination, size) => {
      const face = allFaces[Number(handle) - 1];
      if (!face) return 0;
      const tag = Number(table) >>> 0;
      if (tag === TTCF) return output(face.collectionOffset === null ? undefined : face.data, destination, size);
      if (tag) return output(face.tables.get(tag), destination, size);
      return output(face.data.subarray(face.collectionOffset ?? 0), destination, size);
    });
    register(6, 'iiiii', (_self, handle, destination, size) => output(names[Number(handle) - 1], destination, size));
    register(7, 'iii', (_self, handle) => allFaces[Number(handle) - 1]?.charset ?? -1);
    fn.FPDF_SetSystemFontInfo(info);
  } catch (error) {
    for (const callback of callbacks) cb.dispose(callback);
    for (const pointer of pointers) mem.free(pointer);
    throw error;
  }
  return {
    policy: 'wasm-system-cjk-v2',
    faces: cjkFaces.map(fontFaceIdentity),
    ...(symbolFallback && { symbolFallback: fontFaceIdentity(symbolFallback) }),
    missing,
    track<T>(use: () => T): { value: T; warnings: string[] } {
      const previous = trace;
      const unresolved = new Set<number>();
      trace = unresolved;
      try {
        const value = use();
        const locales = [...unresolved].map(charset => pdfiumCjkLocales.get(charset)!);
        return { value, warnings: unavailableCjkWarnings(locales) };
      } finally { trace = previous; }
    },
  };
}
