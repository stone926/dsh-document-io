import { cjkCharsetForFontName } from '../font/font-charset.js';
import { CJK_LOCALE_BY_CHARSET, sharedFontCatalog, type LoadedFontFace } from '../font/font-catalog.js';

export { cjkCharsetForFontName };
export const pdfiumCjkLocales = CJK_LOCALE_BY_CHARSET;

export function unavailableCjkWarnings(locales: Iterable<string>) {
  const list = [...new Set(locales)].sort().join(', ');
  return list ? [`PDFium could not find an installed fallback font for ${list}. Install a system CJK font and restart the document worker.`] : [];
}

export interface PdfiumSystemFace {
  charset: number;
  language: string;
  family: string;
  aliases: readonly string[];
  weight: number;
  italic: boolean;
  sha256: string;
  faceIndex: number;
  directory: string;
  data: Buffer;
  standaloneTtf?: Buffer;
  tables: Map<number, Buffer>;
  collectionOffset: number | null;
}

function toSystemFace(charset: number, language: string, loaded: LoadedFontFace): PdfiumSystemFace {
  const { face, data, standaloneTtf, tables, sha256 } = loaded;
  const family = face.families[0] ?? face.fullNames[0] ?? face.postScriptNames[0] ?? language;
  const aliases = [...new Set([...face.families, ...face.fullNames, ...face.postScriptNames])];
  return {
    charset,
    language,
    family,
    aliases,
    weight: face.weight,
    italic: face.italic,
    sha256,
    faceIndex: face.faceIndex,
    directory: face.directory,
    data,
    ...(standaloneTtf && { standaloneTtf }),
    tables,
    collectionOffset: face.collectionOffset,
  };
}

export async function discoverPdfiumCjkFaces() {
  const catalog = sharedFontCatalog();
  const { faces: discovered, missing } = await catalog.discoverCjkFaces();
  const faces = discovered.map(item => toSystemFace(item.charset, item.language, item.loaded));
  return { faces, missing };
}

export async function discoverPdfiumFallbackFaces() {
  const catalog = sharedFontCatalog();
  const [{ faces: discovered, missing }, symbolLoaded] = await Promise.all([
    catalog.discoverCjkFaces(),
    catalog.discoverUnicodeSymbolFallback(),
  ]);
  const faces = discovered.map(item => toSystemFace(item.charset, item.language, item.loaded));
  const symbolFallback = symbolLoaded ? toSystemFace(0, 'symbol-math', symbolLoaded) : undefined;
  return { faces, symbolFallback, missing };
}

export function fontFaceIdentity({ charset, language, family, faceIndex, sha256 }: PdfiumSystemFace) {
  return { charset, language, family, faceIndex, sha256 };
}
