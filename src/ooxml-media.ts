import { mediaContentTypes } from './media-containers.js';
import type { XlsxRelationship } from './xlsx-opc.js';
import type { WordPackage } from './word-package.js';

export interface OfficeMedia {
  part: string;
  bytes: number;
  extension: string;
  kind: 'audio' | 'video';
}

const types = /^(?:http:\/\/(?:schemas\.openxmlformats\.org\/officeDocument\/2006|schemas\.microsoft\.com\/office\/2007)\/relationships|http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/relationships)\/(audio|video|media)$/u;

// Relationship targets are resolved by the package readers. An ordinal is
// local to one slide or to the Word package, in relationship order.
export function officeMedia(relations: Iterable<XlsxRelationship>, resolve: (part: string) => { name: string; bytes: number } | undefined) {
  const found = new Map<string, OfficeMedia>();
  for (const relation of relations) {
    if (relation.external || !relation.part) continue;
    const role = types.exec(relation.type)?.[1];
    if (!role) continue;
    const file = resolve(relation.part);
    if (!file?.bytes || found.has(file.name)) continue;
    const suffix = /\.[a-z0-9]+$/iu.exec(file.name)?.[0].toLowerCase();
    if (!suffix) continue;
    const mime = mediaContentTypes[suffix];
    if (!mime || !Object.hasOwn(mediaContentTypes, suffix)) continue;
    const kind = suffix === '.webm' && role === 'audio' || mime.startsWith('audio/') ? 'audio' : 'video';
    if (role !== 'media' && role !== kind) continue;
    found.set(file.name, { part: file.name, bytes: file.bytes, extension: suffix.slice(1), kind });
  }
  return [...found.values()];
}

export function wordPackageMedia(pkg: Pick<WordPackage, 'relationships' | 'partMap'>) {
  function* all() {
    for (const table of pkg.relationships.values()) yield* table.values();
  }
  return officeMedia(all(), part => pkg.partMap.get(part));
}

const extensions = Object.keys(mediaContentTypes).map(ext => ext.slice(1)).join('|');
export const mediaOriginalRoute = new RegExp('^(?:slides/([1-9]\\d*)/)?media/([1-9]\\d*)/original\\.(' + extensions + ')$');
export const mediaIndexRoute = /^(?:slides\/[1-9]\d*\/)?media\/index\.txt$/u;

export function mediaPath(item: OfficeMedia, ordinal: number, page?: number) {
  return (page ? 'slides/' + page + '/' : '') + 'media/' + ordinal + '/original.' + item.extension;
}
