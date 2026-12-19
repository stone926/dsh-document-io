import { DocumentError } from '../errors.js';
import { mediaContentTypes, mediaHeaderMatches, type MediaPart } from '../image/media-containers.js';
import type { XlsxRelationship } from '../xlsx/xlsx-opc.js';
import type { WordPackage } from '../word/word-package.js';

const types = /^(?:http:\/\/(?:schemas\.openxmlformats\.org\/officeDocument\/2006|schemas\.microsoft\.com\/office\/2007)\/relationships|http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/relationships)\/(audio|video|media)$/u;

// Relationship targets are resolved by the package readers. An ordinal is
// local to one slide or to the Word package, in relationship order.
export async function officeMedia(relations: Iterable<XlsxRelationship>, resolve: (part: string) => { name: string; bytes: number } | undefined,
  open: (name: string) => AsyncIterable<Buffer>, maxBytes: number, checked = new Map<string, MediaPart>()) {
  const found = new Map<string, MediaPart>();
  for (const relation of relations) {
    if (relation.external || !relation.part) continue;
    const role = types.exec(relation.type)?.[1];
    if (!role) continue;
    const file = resolve(relation.part);
    if (!file || found.has(file.name)) continue;
    const suffix = /\.[a-z0-9]+$/iu.exec(file.name)?.[0].toLowerCase();
    if (!suffix) continue;
    const mime = mediaContentTypes[suffix];
    if (!mime || !Object.hasOwn(mediaContentTypes, suffix)) continue;
    const kind = suffix === '.webm' && role === 'audio' || mime.startsWith('audio/') ? 'audio' : 'video';
    if (role !== 'media' && role !== kind) continue;
    const item: MediaPart = { part: file.name, bytes: file.bytes, extension: suffix.slice(1), kind };
    const prior = checked.get(item.part);
    if (prior) {
      if (prior.unavailable) item.unavailable = prior.unavailable;
    } else if (item.bytes > maxBytes) item.unavailable = 'byte limit exceeded';
    else {
      try {
        if (!item.bytes || !await mediaHeaderMatches(open(item.part), item)) item.unavailable = 'invalid container';
      } catch (error) {
        if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
        item.unavailable = 'invalid container';
      }
      checked.set(item.part, item);
    }
    found.set(file.name, item);
  }
  return [...found.values()];
}

export function wordPackageMedia(pkg: Pick<WordPackage, 'relationships' | 'partMap' | 'partStream'>, maxBytes: number) {
  function* all() {
    for (const table of pkg.relationships.values()) yield* table.values();
  }
  return officeMedia(all(), part => pkg.partMap.get(part), part => pkg.partStream(part), maxBytes);
}
