import { relationshipPart, resolvePart } from '../opc-paths.js';
import { xlsxCorrupt } from './xlsx-budget.js';
import type { WorkbookBudget } from './xlsx-budget.js';
import { attr, parseXlsxXml } from './xlsx-xml.js';
import type { XlsxXmlHandlers, XlsxXmlTag } from './xlsx-xml.js';
import type { XlsxZip } from './xlsx-zip.js';

export type OfficeZipFormat = 'xlsx' | 'docx' | 'pptx';

export const CONTENT_TYPES = '[Content_Types].xml';
const PACKAGE_TYPES = 'http://schemas.openxmlformats.org/package/2006/content-types';
const PACKAGE_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOCUMENT_RELS = ['http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'http://purl.oclc.org/ooxml/officeDocument/relationships'];
const MAIN_TYPES = new Map<string, OfficeZipFormat>([
  ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml', 'xlsx'],
  ['application/vnd.ms-excel.sheet.macroenabled.main+xml', 'xlsx'],
  ['application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml', 'docx'],
  ['application/vnd.ms-word.document.macroenabled.main+xml', 'docx'],
  ['application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml', 'pptx'],
  ['application/vnd.ms-powerpoint.presentation.macroenabled.main+xml', 'pptx'],
]);

export interface XlsxRelationship { id: string; type: string; target: string; external: boolean; part?: string }

export function relationshipId(tag: XlsxXmlTag): string | undefined {
  return Object.values(tag.attributes).find(item => item.local === 'id' && DOCUMENT_RELS.includes(item.uri))?.value;
}

export function relationshipKind(relation: XlsxRelationship): string | undefined {
  const delimiter = relation.type.lastIndexOf('/');
  return DOCUMENT_RELS.includes(relation.type.slice(0, delimiter)) ? relation.type.slice(delimiter + 1) : undefined;
}

export function relatedPart(archive: XlsxZip, relations: ReadonlyMap<string, XlsxRelationship>, type: string): string | undefined {
  const qualified = type.includes(':');
  let part: string | undefined;
  for (const relation of relations.values()) {
    if ((qualified ? relation.type : relationshipKind(relation)) !== type) continue;
    if (part || !relation.part || !archive.has(relation.part)) {
      xlsxCorrupt('Workbook has a missing, external or duplicate metadata relationship.');
    }
    part = relation.part;
  }
  return part;
}

export function readOfficeXml(archive: XlsxZip, name: string, budget: WorkbookBudget, handlers: XlsxXmlHandlers, signal?: AbortSignal) {
  return parseXlsxXml(archive.read(name, budget.remaining('xmlBytes')), budget, handlers, signal);
}

export async function readRelationships(archive: XlsxZip, owner: string, budget: WorkbookBudget, signal?: AbortSignal): Promise<Map<string, XlsxRelationship>> {
  const part = relationshipPart(owner), relations = new Map<string, XlsxRelationship>();
  if (!archive.has(part)) return relations;
  let depth = 0;
  await readOfficeXml(archive, part, budget, {
    open(tag) {
      if (owner) budget.add('objects');
      depth++;
      if (depth === 1 && (tag.uri !== PACKAGE_RELS || tag.local !== 'Relationships')) xlsxCorrupt('Office relationships part has an invalid root element.');
      if (depth !== 2 || tag.uri !== PACKAGE_RELS || tag.local !== 'Relationship') return;
      const id = attr(tag, 'Id'), type = attr(tag, 'Type'), target = attr(tag, 'Target');
      const mode = attr(tag, 'TargetMode');
      if (!id || !type || !target || relations.has(id) || mode !== undefined && mode !== 'External' && mode !== 'Internal') {
        return xlsxCorrupt('Office package contains an incomplete or duplicate relationship.');
      }
      const external = mode === 'External';
      const targetPart = external ? undefined : resolvePart(owner, target);
      relations.set(id, { id, type, target, external, ...(targetPart && { part: targetPart }) });
    },
    close() { depth--; },
  }, signal);
  return relations;
}

interface OfficePackage {
  format: OfficeZipFormat;
  part: string;
  contentType(part: string): string | undefined;
  declaresXml(part: string): boolean;
}

export async function identifyOfficePackage(archive: XlsxZip, budget: WorkbookBudget, signal?: AbortSignal): Promise<OfficePackage | undefined> {
  if (!archive.has(CONTENT_TYPES) || !archive.has(relationshipPart(''))) return undefined;
  const roots = await readRelationships(archive, '', budget, signal);
  const mains = Array.from(roots.values()).filter(relation => relationshipKind(relation) === 'officeDocument');
  if (!mains.length) return undefined;
  const part = mains[0]!.part;
  if (mains.length !== 1 || !part || !archive.has(part)) xlsxCorrupt('Office package does not identify one valid internal main part.');
  const declarations = new Map<string, string>(), defaults = new Map<string, string>();
  let depth = 0;
  await readOfficeXml(archive, CONTENT_TYPES, budget, {
    open(tag) {
      depth++;
      if (depth === 1 && (tag.uri !== PACKAGE_TYPES || tag.local !== 'Types')) xlsxCorrupt('Office content-types part has an invalid root element.');
      if (depth !== 2 || tag.uri !== PACKAGE_TYPES) return;
      const type = attr(tag, 'ContentType')?.toLowerCase();
      if (tag.local === 'Override') {
        const raw = attr(tag, 'PartName');
        const target = raw?.startsWith('/') && !raw.includes('#') ? resolvePart('', raw) : undefined;
        if (!target || !type) xlsxCorrupt('Office package has an invalid content-type override.');
        const name = archive.physicalName(target) ?? target.toLowerCase();
        if (declarations.has(name)) xlsxCorrupt('Office package has a duplicate content-type override.');
        declarations.set(name, type);
      } else if (tag.local === 'Default') {
        const extension = attr(tag, 'Extension')?.toLowerCase();
        if (!extension || !type || defaults.has(extension)) xlsxCorrupt('Office package has an invalid or duplicate default content type.');
        defaults.set(extension, type);
      }
    },
    close() { depth--; },
  }, signal);
  const contentType = (name: string) => {
    const override = declarations.get(archive.physicalName(name) ?? name.toLowerCase());
    const dot = name.lastIndexOf('.');
    return override ?? (dot > name.lastIndexOf('/') ? defaults.get(name.slice(dot + 1).toLowerCase()) : undefined);
  };
  const mainType = contentType(part);
  const format = mainType === undefined ? undefined : MAIN_TYPES.get(mainType);
  if (!format) return undefined;
  return { format, part, contentType, declaresXml(name) {
    const mediaType = contentType(name)?.split(';', 1)[0]?.trim();
    return mediaType === 'application/xml' || mediaType === 'text/xml' || mediaType?.endsWith('+xml') === true;
  } };
}
