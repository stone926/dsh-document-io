import { open } from 'node:fs/promises';
import { DocumentError } from './errors.js';
import { P, isNamespace, isXml, xmlInteger } from './pptx-xml.js';
import type { DocumentConfig } from './service-types.js';
import { readXml, XmlBudget } from './word-xml.js';
import type { XmlNode, XmlVisitor } from './word-xml.js';
import { WorkbookBudget } from './xlsx-budget.js';
import { identifyOfficePackage, readOfficeXml, readRelationships, relationshipId, relationshipKind } from './xlsx-opc.js';
import type { XlsxRelationship } from './xlsx-opc.js';
import { attr } from './xlsx-xml.js';
import { XlsxZip } from './xlsx-zip.js';

const RELATIONSHIP_NAMESPACES = new Set([
  'http://schemas.microsoft.com/office/2018/10/relationships',
  'http://schemas.microsoft.com/office/2014/relationships',
  'http://schemas.microsoft.com/office/2007/relationships',
]);
const MAX_SLIDE_DIRECTORY_OBJECTS = 100_000;
export const PPTX_MAPPING_VERSION = 'pptx-source-order-1';

const parseDiagnostic = { stage: 'parse', backend: 'native-pptx' };
export const pptxFailures = {
  corrupt(message: string): never {
    throw new DocumentError('DOCUMENT_CORRUPT', message, parseDiagnostic);
  },
  tooLarge(message: string): never {
    throw new DocumentError('DOCUMENT_TOO_LARGE', message, parseDiagnostic);
  },
  encrypted(message: string): never {
    throw new DocumentError('DOCUMENT_ENCRYPTED', message, parseDiagnostic);
  },
};

export function slideMappingUnavailable() {
  return new DocumentError('DOCUMENT_PAGE_MAPPING_UNAVAILABLE', 'The source presentation does not identify an unambiguous ordered slide list.',
    { stage: 'inspect', reason: 'page-mapping-unavailable' });
}

export function hiddenSlide(ns: string, local: string, show: string | undefined): boolean {
  if (!isNamespace(ns, P) || local !== 'sld') throw slideMappingUnavailable();
  if (show === '0' || show === 'false') return true;
  if (show === undefined || show === '1' || show === 'true') return false;
  throw slideMappingUnavailable();
}

export interface PresentationSection {
  name: string;
  slides: number[];
}

export interface SlideDirectory {
  slides: string[];
  slideIndexByPart: Map<string, number>;
  liveSlideCount: number;
  firstSlideNumber: number;
  size?: { width: number; height: number };
  sections?: PresentationSection[];
  relations: Map<string, XlsxRelationship>;
}

export async function readSlideDirectory(archive: XlsxZip, main: string, budget: WorkbookBudget,
  limit: number, signal?: AbortSignal): Promise<SlideDirectory> {
  const relations = await readRelationships(archive, main, budget, signal);
  const slides: string[] = [], seen = new Set<string>(), identifiers = new Set<string>();
  const slideIndexById = new Map<string, number>();
  const slideIndexByPart = new Map<string, number>();
  const rawSections: { name: string; slideIds: string[] }[] = [];
  let activeSection: { name: string; slideIds: string[] } | undefined;
  let sectionListDepth = 0;
  const path: string[] = [];
  const rawLocals: string[] = [];
  let listFound = false, firstSlideNumber = 1, size: SlideDirectory['size'];
  await readOfficeXml(archive, main, budget, {
    open(tag) {
      path.push(isNamespace(tag.uri, P) ? tag.local : '');
      rawLocals.push(tag.local);
      if (path[0] !== 'presentation') throw slideMappingUnavailable();
      if (path.length === 1) firstSlideNumber = xmlInteger(attr(tag, 'firstSlideNum')) ?? 1;
      if (path.length === 2 && path[1] === 'sldSz') {
        const width = xmlInteger(attr(tag, 'cx')), height = xmlInteger(attr(tag, 'cy'));
        if (width && height && width > 0 && height > 0) size = { width, height };
      }
      if (path.length === 2 && path[1] === 'sldIdLst') {
        if (listFound) throw slideMappingUnavailable();
        listFound = true;
      } else if (path.length === 3 && path[1] === 'sldIdLst' && path[2] === 'sldId') {
        const ref = relations.get(relationshipId(tag) ?? '');
        const part = ref?.part && archive.physicalName(ref.part), id = attr(tag, 'id');
        if (!ref || relationshipKind(ref) !== 'slide' || !part || seen.has(part) || id !== undefined && identifiers.has(id)) {
          throw slideMappingUnavailable();
        }
        seen.add(part);
        const slideIndex = seen.size;
        if (id !== undefined) {
          identifiers.add(id);
          slideIndexById.set(id, slideIndex);
        }
        if (slides.length < limit) {
          slides.push(part);
          slideIndexByPart.set(part.toLowerCase(), slideIndex);
        }
      } else if (tag.local === 'sectionLst' && path[1] === 'extLst') {
        sectionListDepth = rawLocals.length;
      } else if (sectionListDepth > 0 && rawLocals.length === sectionListDepth + 1 && tag.local === 'section') {
        const name = (attr(tag, 'name') ?? '').replace(/[\u0000-\u001f\u007f]+/gu, ' ').trim();
        activeSection = { name: name || `Section ${rawSections.length + 1}`, slideIds: [] };
        rawSections.push(activeSection);
      } else if (activeSection && tag.local === 'sldId' && rawLocals.at(-2) === 'sldIdLst') {
        const sid = attr(tag, 'id');
        if (sid) activeSection.slideIds.push(sid);
      }
    },
    close() {
      const depth = rawLocals.length;
      const closed = rawLocals.pop();
      path.pop();
      if (sectionListDepth > 0) {
        if (depth === sectionListDepth) sectionListDepth = 0;
        else if (depth === sectionListDepth + 1 && closed === 'section') activeSection = undefined;
      }
    },
  }, signal);
  const sections: PresentationSection[] = [];
  for (const sec of rawSections) {
    const resolvedSlides = sec.slideIds
      .map(id => slideIndexById.get(id))
      .filter((n): n is number => n !== undefined && n <= slides.length);
    if (resolvedSlides.length) {
      sections.push({ name: sec.name, slides: resolvedSlides });
    }
  }
  const DEFAULT_SECTION_NAME = /^(?:默认节|default\s+section|untitled\s+section)$/iu;
  const meaningfulSections = sections.length === 1
    && sections[0]!.slides.length === slides.length
    && DEFAULT_SECTION_NAME.test(sections[0]!.name.trim())
    ? []
    : sections;
  return {
    slides,
    slideIndexByPart,
    liveSlideCount: seen.size,
    firstSlideNumber,
    size,
    ...(meaningfulSections.length ? { sections: meaningfulSections } : {}),
    relations,
  };
}

export function pptxRelationshipKind(relation: XlsxRelationship): string | undefined {
  const separator = relation.type.lastIndexOf('/');
  return relationshipKind(relation) ?? (RELATIONSHIP_NAMESPACES.has(relation.type.slice(0, separator))
    ? relation.type.slice(separator + 1) : undefined);
}

export class PptxPackage {
  private constructor(readonly archive: XlsxZip, readonly directory: SlideDirectory, private readonly main: string, private readonly budget: WorkbookBudget,
    readonly contentType: (name: string) => string | undefined,
    private readonly signal?: AbortSignal) {}

  static async open(source: string, config: DocumentConfig, signal?: AbortSignal): Promise<PptxPackage> {
    const file = await open(source, 'r');
    let bytes: Buffer;
    try {
      const info = await file.stat();
      if (info.size > config.maxInputBytes) pptxFailures.tooLarge('Presentation exceeds its input byte budget.');
      bytes = await file.readFile({ signal });
    } finally { await file.close(); }
    const archive = await XlsxZip.open(bytes, config, signal, false, pptxFailures);
    const budget = new WorkbookBudget({ ...config, maxWorkbookObjects: MAX_SLIDE_DIRECTORY_OBJECTS }, signal);
    const pkg = await identifyOfficePackage(archive, budget, signal);
    if (pkg?.format !== 'pptx') {
      throw new DocumentError('DOCUMENT_TYPE_MISMATCH', 'The Office package has a different main document type.', parseDiagnostic);
    }
    const directory = await readSlideDirectory(archive, pkg.part, budget, config.maxDocumentPages, signal);
    if (!directory.slides.length) throw slideMappingUnavailable();
    return new PptxPackage(archive, directory, pkg.part, budget, pkg.contentType, signal);
  }

  check(): void { this.budget.check(); }

  forkInventory(config: DocumentConfig): PptxPackage {
    return new PptxPackage(this.archive, this.directory, this.main, new WorkbookBudget(config, this.signal), this.contentType, this.signal);
  }

  relations(part: string) { return readRelationships(this.archive, part, this.budget, this.signal); }

  target(relation: XlsxRelationship | undefined): string | undefined {
    if (!relation?.part || relation.external) return;
    return this.archive.physicalName(relation.part);
  }

  private async visitXml(part: string, visitor: XmlVisitor): Promise<void> {
    const budget = new XmlBudget(pptxFailures, this.budget.remaining('xmlNodes'), this.budget.maxDepth, this.budget.maxTextChars);
    try {
      await readXml(this.archive.read(part, this.budget.remaining('xmlBytes')), budget, visitor, count => {
        this.check();
        this.budget.add('xmlBytes', count);
      });
    } finally { this.budget.add('xmlNodes', Math.min(budget.nodes, budget.maxNodes)); }
  }

  async xml(part: string, rootName?: string, rootNamespace = P): Promise<XmlNode> {
    let root: XmlNode | undefined;
    await this.visitXml(part, {
      open(node) {
        if (!rootName || !node.parent && isXml(node, rootNamespace, rootName)) return 'keep';
        return pptxFailures.corrupt('A presentation part has an invalid root element.');
      },
      element(node) { root = node; },
    });
    return root ?? pptxFailures.corrupt('A presentation part is missing its root element.');
  }

  async presentationTextStyles() {
    let defaults: XmlNode | undefined, repeatedDefaults = false;
    let embeddedFonts: XmlNode | undefined, repeatedFonts = false;
    await this.visitXml(this.main, {
      open(node) {
        if (!node.parent) return 'stream';
        return isXml(node, P, 'defaultTextStyle') || isXml(node, P, 'embeddedFontLst') ? 'keep' : 'skip';
      },
      element(node) {
        if (node.local === 'embeddedFontLst') {
          repeatedFonts ||= embeddedFonts !== undefined;
          embeddedFonts = node;
        } else {
          repeatedDefaults ||= defaults !== undefined;
          defaults = node;
        }
      },
    });
    return { part: this.main, defaults: defaults && !repeatedDefaults ? { root: defaults, part: this.main } : undefined,
      embeddedFonts: repeatedFonts ? null : embeddedFonts };
  }
}
