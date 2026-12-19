import { createHash } from 'node:crypto';
import { DEFAULT_CONFIG } from '../config.js';
import { DocumentError } from '../errors.js';
import { relationshipOwner, resolvePart } from '../opc-paths.js';
import type { DocumentConfig } from '../service-types.js';
import { attr, readXml, readXmlTree, XmlBudget } from './word-xml.js';
import type { XmlNode, XmlVisitor } from './word-xml.js';
import { XlsxZip } from '../xlsx/xlsx-zip.js';
import type { ZipFailures } from '../xlsx/xlsx-zip.js';

export const WORD_NAMESPACES: ReadonlySet<string> = new Set([
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  'http://purl.oclc.org/ooxml/wordprocessingml/main',
]);
export const LARGE_WORD_PART_BYTES = 1024 * 1024;
const PACKAGE_RELATIONSHIPS: ReadonlySet<string> = new Set([
  'http://schemas.openxmlformats.org/package/2006/relationships',
  'http://purl.oclc.org/ooxml/package/relationships',
]);
const OFFICE_RELATIONSHIPS = [
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/',
  'http://purl.oclc.org/ooxml/officeDocument/relationships/',
];
export const OFFICE_RELATIONSHIP_NAMESPACES: ReadonlySet<string> = new Set(OFFICE_RELATIONSHIPS.map(prefix => prefix.slice(0, -1)));
const MAIN_TYPES: ReadonlySet<string> = new Set([
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  'application/vnd.ms-word.document.macroenabled.main+xml',
]);
const CONTENT_TYPES = '[Content_Types].xml';

function wordError(code: string, message: string): never {
  throw new DocumentError(code, message, { stage: 'inspect' });
}

export const wordFailures: ZipFailures & { mismatch(message: string): never } = {
  corrupt: message => wordError('DOCUMENT_CORRUPT', message),
  tooLarge: message => wordError('DOCUMENT_TOO_LARGE', message),
  encrypted: message => wordError('DOCUMENT_ENCRYPTED', message),
  mismatch: message => wordError('DOCUMENT_TYPE_MISMATCH', message),
};

export type WordPackageLimits = Pick<DocumentConfig, 'maxInputBytes' | 'maxArtifactBytes' | 'maxNestingDepth'>
  & Pick<Partial<DocumentConfig>, 'maxArchiveEntries' | 'maxUncompressedBytes'> & {
    maxXmlBytes?: number;
    maxXmlDepth?: number;
    maxXmlNodes?: number;
    maxXmlTextChars?: number;
  };

export interface WordPart {
  name: string;
  bytes: number;
  contentType: string | null;
  referencedBy: { part: string; relationshipId: string }[];
  parseStatus: 'unparsed' | 'safe-xml';
  disposition: string;
  storyIds: string[];
  activeOrExternal?: boolean;
}

export interface WordRelationship {
  id: string;
  owner: string;
  type: string;
  target: string;
  external: boolean;
  part?: string;
  fragment?: string | null;
}

export function isWord(node: XmlNode | undefined, name?: string): boolean {
  return node !== undefined && WORD_NAMESPACES.has(node.ns) && (name === undefined || node.local === name);
}

export function wordChild(node: XmlNode | undefined, name: string): XmlNode | undefined {
  if (!node) return undefined;
  for (const child of node.children) if (child.local === name && WORD_NAMESPACES.has(child.ns)) return child;
  return undefined;
}

function extension(name: string): string {
  return name.slice(name.lastIndexOf('.') + 1).toLowerCase();
}

export class WordPackage {
  readonly parts: WordPart[] = [];
  readonly partMap = new Map<string, WordPart>();
  readonly relationships = new Map<string, Map<string, WordRelationship>>();
  readonly budget: XmlBudget;
  main = '';

  private constructor(private readonly archive: XlsxZip, private readonly limits: WordPackageLimits) {
    this.budget = new XmlBudget(wordFailures, limits.maxXmlNodes ?? Number.MAX_SAFE_INTEGER,
      limits.maxNestingDepth ?? limits.maxXmlDepth ?? DEFAULT_CONFIG.maxNestingDepth,
      limits.maxXmlTextChars ?? limits.maxArtifactBytes);
  }

  static async open(bytes: Buffer, limits: WordPackageLimits, signal?: AbortSignal): Promise<WordPackage> {
    const archive = await XlsxZip.open(bytes, limits as unknown as DocumentConfig, signal, false, wordFailures);
    const opened = new WordPackage(archive, limits);
    for (const name of archive.physicalNames) {
      if (name.endsWith('/')) continue;
      const part: WordPart = { name, bytes: archive.size(name)!, contentType: null, referencedBy: [],
        parseStatus: 'unparsed', disposition: 'unexplained', storyIds: [] };
      opened.parts.push(part);
      opened.partMap.set(name, part);
    }
    if (!opened.partMap.has(CONTENT_TYPES) || !opened.partMap.has('_rels/.rels')) {
      wordFailures.corrupt('Word OPC package lacks content types or root relationships.');
    }
    await opened.readContentTypes();
    for (const part of opened.parts) if (part.name.endsWith('.rels')) await opened.readRelationships(part.name);
    const mains = [...opened.relationships.get('')!.values()]
      .filter(relation => OFFICE_RELATIONSHIPS.some(prefix => relation.type === `${prefix}officeDocument`));
    if (mains.length !== 1 || mains[0]!.external) {
      wordFailures.mismatch('Word OPC package must identify exactly one internal main part.');
    }
    opened.main = mains[0]!.part!;
    if (!MAIN_TYPES.has(opened.partMap.get(opened.main)!.contentType?.toLowerCase() ?? '')) {
      wordFailures.mismatch('OPC main part is not a supported Word document.');
    }
    return opened;
  }

  physicalName(name: string): string | undefined {
    return this.archive.physicalName(name);
  }

  related(owner: string, kind: string): WordRelationship[] {
    const relations = this.relationships.get(owner);
    return relations ? [...relations.values()].filter(relation => OFFICE_RELATIONSHIPS.some(prefix => relation.type === prefix + kind)) : [];
  }

  partStream(name: string) {
    return this.archive.read(name, this.limits.maxArtifactBytes);
  }

  async hashPart(name: string): Promise<string> {
    const digest = createHash('sha256');
    for await (const chunk of this.partStream(name)) digest.update(chunk);
    return digest.digest('hex');
  }

  async bytes(name: string): Promise<Buffer> {
    const chunks: Buffer[] = [];
    for await (const chunk of this.partStream(name)) chunks.push(chunk);
    return Buffer.concat(chunks);
  }

  private budgetFor(name: string): XmlBudget {
    const budget = this.budget;
    return this.partMap.get(name)?.parseStatus === 'safe-xml'
      ? new XmlBudget(wordFailures, budget.maxNodes, budget.maxDepth, budget.maxTextChars) : budget;
  }

  private xmlSource(name: string) {
    const size = this.archive.size(name), limit = this.limits.maxXmlBytes ?? this.limits.maxUncompressedBytes ?? DEFAULT_CONFIG.maxUncompressedBytes;
    if (size !== undefined && size > limit) wordFailures.tooLarge(`Word XML byte budget exceeded (actual=${size} bytes; limit=${limit} bytes).`);
    return this.archive.read(name, limit);
  }

  async stream(name: string, visitor: XmlVisitor, afterChunk?: () => Promise<void> | undefined): Promise<void> {
    const cacheProperties = (this.partMap.get(name)?.bytes ?? 0) >= LARGE_WORD_PART_BYTES;
    if (await readXml(this.xmlSource(name), this.budgetFor(name), visitor, undefined, afterChunk, cacheProperties)) {
      this.partMap.get(name)!.parseStatus = 'safe-xml';
    }
  }

  isXml(name: string): boolean {
    if (name.endsWith('.xml') || name.endsWith('.rels')) return true;
    const type = this.partMap.get(name)?.contentType ?? '';
    return type.endsWith('+xml') || type === 'application/xml' || type === 'text/xml';
  }

  bytesSync(name: string): Buffer {
    return this.archive.readSync(name, this.limits.maxArtifactBytes);
  }

  async tree(name: string): Promise<XmlNode> {
    const root = await readXmlTree(this.xmlSource(name), this.budgetFor(name));
    this.partMap.get(name)!.parseStatus = 'safe-xml';
    return root;
  }

  private async readContentTypes(): Promise<void> {
    const defaults = new Map<string, string>(), overrides = new Map<string, string>();
    for (const entry of (await this.tree(CONTENT_TYPES)).children) {
      const type = attr(entry, 'ContentType');
      if (type === undefined) continue;
      if (entry.local === 'Default') {
        const name = attr(entry, 'Extension');
        if (name !== undefined) defaults.set(name.toLowerCase(), type);
      } else if (entry.local === 'Override') {
        const written = (attr(entry, 'PartName') ?? '').replace(/^\/+/, '');
        let decoded = written;
        try { decoded = decodeURIComponent(written); } catch {}
        const name = this.archive.physicalName(decoded) ?? this.archive.physicalName(written);
        if (name !== undefined) overrides.set(name, type);
      }
    }
    for (const part of this.parts) part.contentType = overrides.get(part.name) ?? defaults.get(extension(part.name)) ?? null;
  }

  private async readRelationships(name: string): Promise<void> {
    const root = await this.tree(name);
    if (!PACKAGE_RELATIONSHIPS.has(root.ns) || root.local !== 'Relationships') {
      wordFailures.corrupt('OPC relationship XML has an invalid root.');
    }
    const written = relationshipOwner(name);
    if (written === undefined) return wordFailures.corrupt('OPC relationship part has an invalid path.');
    const owner = written && this.archive.physicalName(written);
    if (owner === undefined) return wordFailures.corrupt('Relationship owner part is missing.');
    let table = this.relationships.get(owner);
    if (!table) this.relationships.set(owner, table = new Map());
    for (const entry of root.children) {
      if (!PACKAGE_RELATIONSHIPS.has(entry.ns) || entry.local !== 'Relationship') {
        wordFailures.corrupt('OPC relationship node is invalid.');
      }
      const id = attr(entry, 'Id'), type = attr(entry, 'Type'), target = attr(entry, 'Target'), mode = attr(entry, 'TargetMode');
      if (!id || table.has(id) || !type || !target || mode !== undefined && mode !== 'Internal' && mode !== 'External') {
        return wordFailures.corrupt('OPC relationship metadata is invalid.');
      }
      const relation: WordRelationship = { id, owner, type, target, external: mode === 'External' };
      if (!relation.external) {
        const resolved = resolvePart(owner, target);
        if (resolved === undefined) return wordFailures.corrupt('OPC relationship target is unsafe.');
        const part = this.archive.physicalName(resolved);
        if (part === undefined) return wordFailures.corrupt('OPC relationship target part is missing.');
        const fragment = target.indexOf('#');
        relation.part = part;
        relation.fragment = fragment >= 0 && fragment < target.length - 1 ? target.slice(fragment + 1) : null;
        this.partMap.get(part)!.referencedBy.push({ part: owner, relationshipId: id });
      }
      table.set(id, relation);
    }
  }
}
