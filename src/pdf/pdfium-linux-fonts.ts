import { existsSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';
import type { PdfRuntimeModule, Ptr } from '@embedpdf/engine-runtime';
import { discoverPdfiumCjkFaces, fontFaceIdentity, type PdfiumSystemFace } from './pdfium-system-font-files.js';

const defaultDirectories = ['/usr/share/fonts', '/usr/share/X11/fonts/Type1', '/usr/share/X11/fonts/TTF', '/usr/local/share/fonts'];

function userFontDirectories(): string[] {
  const home = homedir();
  if (!home) return [];
  return [join(home, '.local', 'share', 'fonts'), join(home, '.fonts')].filter(dir => existsSync(dir));
}

export async function initializeLinuxPdfium(
  module: PdfRuntimeModule,
  discovered?: { faces: PdfiumSystemFace[]; missing: string[] },
) {
  const { faces, missing } = discovered ?? await discoverPdfiumCjkFaces();
  const extras = [...new Set([...faces.map(face => face.directory), ...userFontDirectories()])]
    .filter(path => !defaultDirectories.some(directory => path === directory || path.startsWith(`${directory}/`)));
  const policy = { policy: 'platform-default', faces: faces.map(fontFaceIdentity), missing };
  if (!extras.length) {
    module.fn.FPDF_InitLibrary();
    return policy;
  }
  const { mem } = module;
  const owned: Ptr[] = [];
  function keep(pointer: Ptr) {
    if (!pointer) throw new Error('Cannot allocate the PDFium system font directories.');
    owned.push(pointer);
    return pointer;
  }
  try {
    const directories = [...extras, ...defaultDirectories];
    const paths = keep(mem.alloc(8 * (directories.length + 1)));
    directories.forEach((path, index) => mem.poke(paths, 'ptr', keep(mem.writeU8String(path)), 8 * index));
    mem.poke(paths, 'ptr', 0n, directories.length * 8);
    const config = mem.alloc(16);
    if (!config) throw new Error('Cannot allocate PDFium library configuration.');
    try {
      mem.poke(config, 'i32', 1);
      mem.poke(config, 'ptr', paths, 8);
      module.fn.FPDF_InitLibraryWithConfig(config);
    } finally { mem.free(config); }
    return policy;
  } catch (error) {
    for (const pointer of owned) mem.free(pointer);
    throw error;
  }
}
