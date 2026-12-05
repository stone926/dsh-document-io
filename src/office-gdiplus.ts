import { createRequire } from 'node:module';
import { isAbsolute, join } from 'node:path';
import { DocumentError } from './errors.js';
import { prepareWindowsMetafile, type MetafileFontReport, type WindowsMetafileFontOptions } from './office-gdi-fonts.js';

const require = createRequire(import.meta.url);
const prebuild = process.platform === 'win32' && (process.arch === 'x64' || process.arch === 'arm64')
  ? `@koromix/koffi-win32-${process.arch}` : undefined;

export const windowsMetafileBackend = (() => {
  const root = process.env.SystemRoot ?? '';
  if (!prebuild || !isAbsolute(root)) return;
  try {
    const { version } = require(`${prebuild}/package.json`) as { version: string };
    require.resolve(prebuild);
    return `windows-gdiplus/${prebuild}/${version}/fonts-v2`;
  } catch { return undefined; }
})();

type Pointer = bigint;
type ResultPointer = [Pointer | null];
interface Library {
  func<Args extends unknown[], Result>(prototype: string): (...args: Args) => Result;
}
interface Ffi {
  load(file: string): Library;
  struct(name: string, members: Record<string, string>): unknown;
  proto(prototype: string): unknown;
  decode(pointer: Pointer, kind: string): Pointer;
  decode(pointer: Pointer, offset: number, kind: string): Pointer;
  type(kind: string): { size: number };
  call(pointer: Pointer, prototype: unknown, receiver: Pointer): number;
}

const PNG_ENCODER_CLSID = Buffer.from('06f47c55041ad3119a730000f81ef32e', 'hex');
const PIXEL_FORMAT_32BPP_ARGB = 0x26200a;

function failed(reason = 'metafile-renderer-failed'): never {
  throw new DocumentError('DOCUMENT_RENDER_FAILED', 'Windows could not rasterize the saved metafile.', { stage: 'render', reason });
}

function checked(status: number): void { if (status) failed(); }

function pointer(result: ResultPointer): Pointer {
  return result[0] ?? failed();
}

function startGdiPlus() {
  if (!windowsMetafileBackend || !prebuild) return failed('metafile-renderer-unavailable');
  const ffi = require(prebuild) as Ffi;
  const system = join(process.env.SystemRoot!, 'System32');
  const gdi = ffi.load(join(system, 'gdiplus.dll')), shell = ffi.load(join(system, 'shlwapi.dll'));
  ffi.struct('DocioGdiplusStartup', { version: 'uint32', debug: 'void *', suppressBackground: 'int32', suppressExternalCodecs: 'int32' });
  const start = gdi.func<[[bigint], { version: number; debug: null; suppressBackground: number; suppressExternalCodecs: number }, null], number>(
    'int __stdcall GdiplusStartup(_Out_ uintptr_t *token, const DocioGdiplusStartup *input, void *output)');
  const stop = gdi.func<[bigint], void>('void __stdcall GdiplusShutdown(uintptr_t token)');
  const createMeta = gdi.func<[Pointer, ResultPointer], number>('int __stdcall GdipCreateMetafileFromStream(void *stream, _Out_ void **metafile)');
  const createBmp = gdi.func<[number, number, number, number, null, ResultPointer], number>(
    'int __stdcall GdipCreateBitmapFromScan0(int width, int height, int stride, int format, void *scan0, _Out_ void **bitmap)');
  const createCtx = gdi.func<[Pointer, ResultPointer], number>('int __stdcall GdipGetImageGraphicsContext(void *image, _Out_ void **graphics)');
  const clear = gdi.func<[Pointer, number], number>('int __stdcall GdipGraphicsClear(void *graphics, uint32 color)');
  const draw = gdi.func<[Pointer, Pointer, number, number, number, number], number>(
    'int __stdcall GdipDrawImageRectI(void *graphics, void *image, int left, int top, int width, int height)');
  const deleteCtx = gdi.func<[Pointer], number>('int __stdcall GdipDeleteGraphics(void *graphics)');
  const deleteImage = gdi.func<[Pointer], number>('int __stdcall GdipDisposeImage(void *image)');
  const save = gdi.func<[Pointer, Pointer, Buffer, null], number>(
    'int __stdcall GdipSaveImageToStream(void *image, void *stream, void *codec, void *parameters)');
  const createStream = shell.func<[Buffer | null, number], Pointer | null>('void * __stdcall SHCreateMemStream(const void *bytes, uint32 length)');
  const streamSize = shell.func<[Pointer, [bigint]], number>('int32 __stdcall IStream_Size(void *stream, _Out_ uint64 *size)');
  const reset = shell.func<[Pointer], number>('int32 __stdcall IStream_Reset(void *stream)');
  const read = shell.func<[Pointer, Buffer, number], number>('int32 __stdcall IStream_Read(void *stream, void *destination, uint32 count)');
  const release = ffi.proto('uint32 __stdcall Release(void *stream)');
  const releaseSlot = 2 * ffi.type('void *').size;
  const token: [bigint] = [0n];
  checked(start(token, { version: 1, debug: null, suppressBackground: 0, suppressExternalCodecs: 1 }, null));
  process.once('exit', () => stop(token[0]));

  function releaseStream(stream: Pointer | null) {
    if (stream) ffi.call(ffi.decode(ffi.decode(stream, 'void *'), releaseSlot, 'void *'), release, stream);
  }

  return (data: Buffer, width: number, height: number, maxBytes: number): Buffer => {
    const source = createStream(data, data.length) ?? failed();
    const meta: ResultPointer = [null], bitmap: ResultPointer = [null], graphics: ResultPointer = [null];
    let output: Pointer | null = null;
    try {
      checked(createMeta(source, meta));
      checked(createBmp(width, height, 0, PIXEL_FORMAT_32BPP_ARGB, null, bitmap));
      checked(createCtx(pointer(bitmap), graphics));
      checked(clear(pointer(graphics), 0));
      checked(draw(pointer(graphics), pointer(meta), 0, 0, width, height));
      checked(deleteCtx(pointer(graphics)));
      graphics[0] = null;
      output = createStream(null, 0) ?? failed();
      checked(save(pointer(bitmap), output, PNG_ENCODER_CLSID, null));
      const size: [bigint] = [0n];
      checked(streamSize(output, size));
      if (size[0] > maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Static image byte budget exceeded.', { stage: 'render' });
      if (size[0] < 1) return failed();
      checked(reset(output));
      const png = Buffer.allocUnsafe(Number(size[0]));
      checked(read(output, png, png.length));
      return png;
    } finally {
      if (graphics[0]) deleteCtx(graphics[0]);
      if (bitmap[0]) deleteImage(bitmap[0]);
      if (meta[0]) deleteImage(meta[0]);
      releaseStream(output);
      releaseStream(source);
    }
  };
}

let render: ReturnType<typeof startGdiPlus> | undefined;

export function rasterizeWindowsMetafile(data: Buffer, width: number, height: number, maxBytes: number): Buffer {
  try { return (render ??= startGdiPlus())(data, width, height, maxBytes); }
  catch (error) {
    if (error instanceof DocumentError) throw error;
    return failed('metafile-renderer-initialization-failed');
  }
}

export async function rasterizeWindowsMetafileWithFonts(data: Buffer, width: number, height: number, maxBytes: number,
  options?: WindowsMetafileFontOptions): Promise<{ png: Buffer; fontReport: MetafileFontReport }> {
  const prepared = await prepareWindowsMetafile(data, options);
  const png = rasterizeWindowsMetafile(prepared.data, width, height, maxBytes);
  return { png, fontReport: prepared.report };
}
