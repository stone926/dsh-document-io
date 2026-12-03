import { createHash } from 'node:crypto';
import { readFile, readdir } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { basename, dirname, join } from 'node:path';
import type { PdfRuntimeModule, Ptr, RuntimeTarget } from '@embedpdf/engine-runtime';
import { DocumentError, MEMORY_EXHAUSTED, type DocumentErrorOptions } from './errors.js';
import { installPdfiumWasmFonts } from './pdfium-wasm-fonts.js';
import { initializeLinuxPdfium } from './pdfium-linux-fonts.js';
import { sharedFontCatalog } from './font-catalog.js';
import { discoverPdfiumFallbackFaces, fontFaceIdentity, type PdfiumSystemFace } from './pdfium-system-font-files.js';

const MAX_FALLBACK_MEMORY_BYTES = 64 * 1024 * 1024;

const PACKAGE = '@embedpdf/engine-runtime';
const VERSION = '3.4.0';

export interface PdfiumIdentity {
  package: string;
  version: string;
  buildId: string;
  kind: PdfRuntimeModule['kind'];
  platform: string;
  wrapperSha256: string;
  binarySha256: Record<string, string>;
}

export interface PdfiumFontPolicy {
  policy: string;
  faces?: ReturnType<typeof fontFaceIdentity>[];
  symbolFallback?: ReturnType<typeof fontFaceIdentity>;
  registeredFallbacks?: number;
  missing?: string[];
}

export const pdfTextStage = { stage: 'pdf-text', backend: 'pdf-text' } as const;
export const pdfRasterStage = { stage: 'render', backend: 'pdf-renderer' } as const;

export function addPointer(pointer: Ptr, bytes: number): Ptr {
  return (pointer + BigInt(bytes)) as Ptr;
}

interface PdfiumFontSizeFunctions<Size> {
  FPDFFont_GetBaseFontName(font: Ptr, buffer: Ptr, size: Size): Size;
  FPDFFont_GetFamilyName(font: Ptr, buffer: Ptr, size: Size): Size;
  FPDFFont_GetFontData(font: Ptr, buffer: Ptr, size: Size, resultSize: Ptr): boolean;
}

function fontSizeCalls<Size extends number | bigint>(api: PdfiumFontSizeFunctions<Size>, toAbiSize: (size: number) => Size) {
  return {
    baseName: (font: Ptr, buffer: Ptr, size: number) => Number(api.FPDFFont_GetBaseFontName(font, buffer, toAbiSize(size))),
    familyName: (font: Ptr, buffer: Ptr, size: number) => Number(api.FPDFFont_GetFamilyName(font, buffer, toAbiSize(size))),
    data: (font: Ptr, buffer: Ptr, size: number, resultSize: Ptr) => api.FPDFFont_GetFontData(font, buffer, toAbiSize(size), resultSize),
  };
}

export class PdfiumRuntime {
  readonly api: Omit<PdfRuntimeModule['fn'], keyof PdfiumFontSizeFunctions<number>>;
  readonly mem: PdfRuntimeModule['mem'];
  readonly fontSizes: ReturnType<typeof fontSizeCalls>;

  constructor(private readonly module: PdfRuntimeModule, readonly nullPointer: Ptr, readonly identity: PdfiumIdentity,
    readonly fontPolicy: PdfiumFontPolicy,
    readonly wasmFonts?: Awaited<ReturnType<typeof installPdfiumWasmFonts>>) {
    this.api = module.fn;
    this.mem = module.mem;
    this.fontSizes = module.kind === 'native' && module.platform.startsWith('win32-')
      ? fontSizeCalls(module.fn as unknown as PdfiumFontSizeFunctions<bigint>, BigInt)
      : fontSizeCalls(module.fn, size => size);
  }

  view(pointer: Ptr, size: number) {
    const { buffer, byteOffset } = this.mem.readBytes(pointer, size);
    return new DataView(buffer, byteOffset, size);
  }

  alloc(size: number, stage: DocumentErrorOptions = pdfTextStage) {
    const pointer = this.mem.alloc(size);
    if (!pointer) throw new DocumentError('DOCUMENT_TOO_LARGE', 'PDFium has insufficient memory for this operation.', {
      ...stage, reason: MEMORY_EXHAUSTED, retryable: true,
    });
    return pointer;
  }

  free(pointer: Ptr) { this.mem.free(pointer); }

  readSize(pointer: Ptr): number {
    return this.module.kind === 'native' ? Number(this.mem.peek(pointer, 'i64')) : Number(this.mem.peek(pointer, 'i32')) >>> 0;
  }
}

let runtime: Promise<PdfiumRuntime> | undefined;

export function pdfiumRuntime(stage: DocumentErrorOptions = pdfTextStage): Promise<PdfiumRuntime> {
  runtime ??= initialize().catch(error => {
    runtime = undefined;
    throw error;
  });
  return runtime.catch(error => {
    throw new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'PDFium could not start. Reinstall the document plugin and its dependencies.', {
      ...stage, stage: 'health', retryable: true, reason: error instanceof Error ? error.message : String(error),
    });
  });
}

async function fileHash(path: string | URL) {
  return createHash('sha256').update(await readFile(path)).digest('hex');
}

async function runtimeFiles(loader: URL, packageName: string, kind: PdfRuntimeModule['kind']) {
  const require = createRequire(loader);
  const entry = require.resolve(kind === 'native' ? packageName : `${packageName}/embedpdf.wasm`);
  const directory = dirname(entry);
  const payloads = kind === 'native'
    ? (await readdir(directory, { withFileTypes: true })).filter(file => file.isFile() && /\.(?:node|dll|so|dylib)$/.test(file.name)).map(file => file.name).sort()
    : [basename(entry)];
  const { version } = JSON.parse(await readFile(join(directory, '..', 'package.json'), 'utf8')) as { version: unknown };
  if (version !== VERSION || !payloads.includes(basename(entry))) throw new Error('Unexpected PDFium payload release.');
  return Object.fromEntries(await Promise.all(payloads.map(async name => [name, await fileHash(join(directory, name))])));
}

function registerPdfiumFallbackFonts(
  module: PdfRuntimeModule,
  faces: readonly PdfiumSystemFace[],
  symbolFallback?: PdfiumSystemFace,
): number {
  const { fn, mem } = module;
  if (typeof fn.EPDFFont_RegisterMemFont !== 'function' || typeof fn.EPDFFont_AddFallbackFont !== 'function') return 0;
  const candidates = symbolFallback ? [...faces, symbolFallback] : [...faces];
  const seen = new Set<string>();
  let totalBytes = 0;
  let registered = 0;
  for (const face of candidates) {
    const key = `${face.sha256}#${face.faceIndex}`;
    if (seen.has(key)) continue;
    seen.add(key);
    const payload = face.standaloneTtf;
    if (!payload || payload.byteLength < 12) continue;
    if (totalBytes + payload.byteLength > MAX_FALLBACK_MEMORY_BYTES) continue;
    const pointer = mem.alloc(payload.byteLength);
    if (!pointer) continue;
    try {
      mem.writeBytes(pointer, payload);
      const id = fn.EPDFFont_RegisterMemFont(face.family, face.weight || 400, face.italic ? 1 : 0, pointer, payload.byteLength);
      if (id > 0 && fn.EPDFFont_AddFallbackFont(id, 0)) {
        totalBytes += payload.byteLength;
        registered++;
      }
    } catch {} finally {
      mem.free(pointer);
    }
  }
  return registered;
}

async function initialize() {
  const { createPdfRuntime, NULL_PTR, packageNameForTarget } = await import('@embedpdf/engine-runtime');
  const { ENGINE_RUNTIME_VERSION } = await import('@embedpdf/engine-runtime/build-id');
  if (ENGINE_RUNTIME_VERSION !== VERSION) throw new Error(`Unexpected PDFium runtime release ${ENGINE_RUNTIME_VERSION}.`);
  const module = await createPdfRuntime();
  let initialized = false;
  try {
    const loader = new URL(import.meta.resolve('@embedpdf/engine-runtime'));
    const packageName = packageNameForTarget(module.platform as RuntimeTarget);
    const [wrapperSha256, binarySha256, discovered] = await Promise.all([
      fileHash(loader),
      runtimeFiles(loader, packageName, module.kind),
      discoverPdfiumFallbackFaces(),
    ]);
    let fontPolicy: PdfiumFontPolicy = {
      policy: 'platform-default+epdf-fallback-v1',
      faces: discovered.faces.map(fontFaceIdentity),
      ...(discovered.symbolFallback && { symbolFallback: fontFaceIdentity(discovered.symbolFallback) }),
      missing: discovered.missing,
    };
    if (module.kind === 'native' && process.platform === 'linux') {
      const linuxPolicy = await initializeLinuxPdfium(module, discovered);
      fontPolicy = {
        ...linuxPolicy,
        policy: 'linux-fontconfig+epdf-fallback-v1',
        ...(discovered.symbolFallback && { symbolFallback: fontFaceIdentity(discovered.symbolFallback) }),
      };
    } else {
      module.fn.FPDF_InitLibrary();
    }
    initialized = true;
    const registeredFallbacks = registerPdfiumFallbackFonts(module, discovered.faces, discovered.symbolFallback);
    fontPolicy = { ...fontPolicy, registeredFallbacks };
    const wasmFonts = module.kind === 'wasm' ? await installPdfiumWasmFonts(module, discovered) : undefined;
    if (wasmFonts) {
      fontPolicy = {
        policy: `${wasmFonts.policy}+epdf-fallback-v1`,
        faces: wasmFonts.faces,
        ...(wasmFonts.symbolFallback && { symbolFallback: wasmFonts.symbolFallback }),
        registeredFallbacks,
        missing: wasmFonts.missing,
      };
    } else {
      sharedFontCatalog().clearBytesCache();
    }
    const identity = { package: PACKAGE, version: VERSION, buildId: `${VERSION}:${module.platform}`,
      kind: module.kind, platform: module.platform, wrapperSha256, binarySha256 };
    return new PdfiumRuntime(module, NULL_PTR, identity, fontPolicy, wasmFonts);
  } catch (error) {
    try { if (initialized) module.fn.FPDF_DestroyLibrary(); }
    finally { await module.destroy(); }
    throw error;
  }
}

export async function pdfiumEngineIdentity() {
  return (await pdfiumRuntime()).identity;
}
