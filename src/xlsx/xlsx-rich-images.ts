import { createHash } from 'node:crypto';
import { extname } from 'node:path';
import { readArtifact } from '../cache.js';
import { DocumentError, aborted } from '../errors.js';
import type { WorkbookIR, WorksheetIR } from '../grid-types.js';
import { inspectOriginalImage } from '../image/original-image.js';
import { WindowsMetafileRenderer } from '../office/office-metafile.js';
import { planStaticImage } from '../office/office-static-image.js';
import { encodeStaticPng, staticImageInput } from '../office/office-static-png.js';
import type { DocumentConfig } from '../service-types.js';
import { readXmlTree, XmlBudget } from '../word/word-xml.js';
import { workbookFailures, type WorkbookBudget } from './xlsx-budget.js';
import { readRelationships, type XlsxRelationship } from './xlsx-opc.js';
import type { XlsxZip } from './xlsx-zip.js';
import type { XmlNode } from '../word/word-xml.js';
import { imageExtension, type ImageMediaType } from '../image/image-delivery.js';

export const WORKBOOK_IMAGES_MANIFEST = 'workbook-images.json';
export const WORKBOOK_IMAGES_DIRECTORY = 'workbook-images';

export interface RichCellImageRef {
  target: string;
  alt?: string;
}

export interface WorkbookMediaImageEntry {
  route: string;
  sheetIndex: number;
  figureId: number;
  target: string;
  file: string;
  sha256: string;
  bytes: number;
  width: number;
  height: number;
  mimeType: ImageMediaType;
  alt?: string;
}

const IMAGE_MEDIA_TYPES: Readonly<Record<string, ImageMediaType>> = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.webp': 'image/webp',
  '.gif': 'image/gif',
};
const METAFILE_EXTENSIONS = new Set(['.emf', '.wmf']);

function mediaTypeForPart(part: string): ImageMediaType | undefined {
  return IMAGE_MEDIA_TYPES[extname(part).toLowerCase()];
}

function isMetafilePart(part: string): boolean {
  return METAFILE_EXTENSIONS.has(extname(part).toLowerCase());
}

function xmlAttr(node: XmlNode | undefined, local: string): string | undefined {
  if (!node) return undefined;
  for (let i = 0; i < node.attrs.length; i += 2) {
    const key = node.attrs[i]!;
    if (key === local || key.endsWith(`:${local}`)) return node.attrs[i + 1];
  }
  return undefined;
}

function allByLocal(root: XmlNode, local: string): XmlNode[] {
  const found: XmlNode[] = [];
  const stack = [root];
  while (stack.length) {
    const node = stack.pop()!;
    if (node.local === local) found.push(node);
    for (let i = node.children.length - 1; i >= 0; i--) stack.push(node.children[i]!);
  }
  return found;
}

async function safeXmlTree(archive: XlsxZip, part: string | undefined, budget: WorkbookBudget): Promise<XmlNode | undefined> {
  if (!part) return undefined;
  const physical = archive.physicalName(part);
  if (!physical) return undefined;
  const size = archive.size(physical);
  if (size === undefined || size === 0 || size > Math.min(budget.remaining('xmlBytes'), 8 * 1024 * 1024)) return undefined;
  try {
    const xmlBudget = new XmlBudget(workbookFailures, Math.min(budget.remaining('xmlNodes'), 200_000), budget.maxDepth, budget.maxTextChars);
    const tree = await readXmlTree(archive.read(physical, size), xmlBudget);
    budget.add('xmlNodes', xmlBudget.nodes);
    return tree;
  } catch {
    return undefined;
  }
}

export async function readWorkbookRichImages(
  archive: XlsxZip,
  workbookRelations: ReadonlyMap<string, XlsxRelationship>,
  budget: WorkbookBudget,
  signal?: AbortSignal,
): Promise<Map<number, RichCellImageRef>> {
  const result = new Map<number, RichCellImageRef>();
  aborted(signal);
  const metadataRel = [...workbookRelations.values()].find(rel => !rel.external && rel.type.endsWith('/sheetMetadata'));
  const metadataPart = metadataRel?.part ?? 'xl/metadata.xml';
  const metadataRoot = await safeXmlTree(archive, metadataPart, budget);
  if (!metadataRoot) return result;

  // Map 1-based vm -> 0-based richValue index via <valueMetadata><bk><rc v="..."/></bk></valueMetadata>
  const vmToRichIndex = new Map<number, number>();
  const valueMetadata = allByLocal(metadataRoot, 'valueMetadata')[0];
  if (!valueMetadata) return result;
  const blocks = valueMetadata.children.filter(c => c.local === 'bk');
  for (let i = 0; i < blocks.length; i++) {
    const rc = blocks[i]!.children.find(c => c.local === 'rc');
    const rawIdx = xmlAttr(rc, 'v');
    if (rawIdx !== undefined && /^\d+$/.test(rawIdx)) {
      vmToRichIndex.set(i + 1, Number(rawIdx));
    }
  }
  if (!vmToRichIndex.size) return result;

  // Locate richData parts
  const relListPart = archive.physicalName('xl/richData/richValueRel.xml') ?? archive.physicalName('xl/richData/rdRichValueRel.xml');
  const rvDataPart = archive.physicalName('xl/richData/rdrichvalue.xml') ?? archive.physicalName('xl/richData/rdRichValue.xml');
  const rvStructPart = archive.physicalName('xl/richData/rdrichvaluestructure.xml') ?? archive.physicalName('xl/richData/rdRichValueStructure.xml');
  if (!relListPart || !rvDataPart || !rvStructPart) return result;

  const [relTree, rvTree, structTree] = await Promise.all([
    safeXmlTree(archive, relListPart, budget),
    safeXmlTree(archive, rvDataPart, budget),
    safeXmlTree(archive, rvStructPart, budget),
  ]);
  if (!relTree || !rvTree || !structTree) return result;

  const richRels = await readRelationships(archive, relListPart, budget, signal).catch(() => undefined);
  if (!richRels) return result;

  // Index 0-based rel index -> xl/media/* target
  const relTargets: (string | undefined)[] = [];
  for (const relNode of allByLocal(relTree, 'rel')) {
    const rId = xmlAttr(relNode, 'id');
    const rel = rId ? richRels.get(rId) : undefined;
    const part = rel && !rel.external && rel.part ? archive.physicalName(rel.part) : undefined;
    relTargets.push(part);
  }

  // Parse structures to find field offsets for LocalImageIdentifier & Description/AltText
  const structFields: { imgField: number; altField: number }[] = [];
  for (const sNode of allByLocal(structTree, 's')) {
    let imgField = -1;
    let altField = -1;
    const keys = sNode.children.filter(c => c.local === 'k');
    for (let kIdx = 0; kIdx < keys.length; kIdx++) {
      const name = xmlAttr(keys[kIdx], 'n') ?? '';
      if (name === '_rvRel:LocalImageIdentifier' || name === 'LocalImageIdentifier') imgField = kIdx;
      else if (name === 'Description' || name === 'AltText' || name === 'Text') altField = kIdx;
    }
    structFields.push({ imgField, altField });
  }

  // Parse <rv s="..."><v>...</v></rv>
  const richImages: (RichCellImageRef | undefined)[] = [];
  for (const rvNode of allByLocal(rvTree, 'rv')) {
    const sIdx = Number(xmlAttr(rvNode, 's') ?? '0');
    const fields = structFields[sIdx];
    if (!fields || fields.imgField < 0) {
      richImages.push(undefined);
      continue;
    }
    const vals = rvNode.children.filter(c => c.local === 'v').map(c => c.text.trim());
    const relIdxRaw = vals[fields.imgField];
    const relIdx = relIdxRaw !== undefined && /^\d+$/.test(relIdxRaw) ? Number(relIdxRaw) : -1;
    const target = relIdx >= 0 ? relTargets[relIdx] : undefined;
    if (!target) {
      richImages.push(undefined);
      continue;
    }
    const alt = fields.altField >= 0 ? vals[fields.altField] || undefined : undefined;
    richImages.push({ target, ...(alt ? { alt: alt.slice(0, 160) } : {}) });
  }

  for (const [vm, rvIndex] of vmToRichIndex) {
    const img = richImages[rvIndex];
    if (img) result.set(vm, img);
  }
  return result;
}

// Route numbers belong to the source worksheet. Reserve each target once
// while scanning all cell/shape references, before clipping a selection.
// Only selected targets are opened and validated by the media collector.
export class WorksheetFigures {
  private readonly order = new Map<string, number>();

  number(target: string) {
    const id = this.order.get(target) ?? this.order.size + 1;
    this.order.set(target, id);
    return id;
  }
}

export async function collectWorkbookMediaImages(
  archive: Pick<XlsxZip, 'size' | 'physicalName' | 'readSync'>,
  sheets: readonly WorksheetIR[],
  config: DocumentConfig,
  figures: readonly WorksheetFigures[],
  signal?: AbortSignal,
): Promise<{ images: WorkbookMediaImageEntry[]; files: Map<string, Buffer> }> {
  const images: WorkbookMediaImageEntry[] = [];
  const files = new Map<string, Buffer>();
  const maxSingle = config.maxImageBytes;
  const maxTotal = Math.min(config.maxArtifactBytes, config.maxUncompressedBytes);
  let totalBytes = 0;
  let metafileRenderer: WindowsMetafileRenderer | undefined;

  try {
    for (let sheetIdx = 0; sheetIdx < sheets.length; sheetIdx++) {
      const sheet = sheets[sheetIdx]!;
      if (!sheet.expanded) continue;
      const sheetNumber = sheetIdx + 1;
      const routeByTarget = new Map<string, string>();

      const register = async (target: string | undefined, alt?: string): Promise<string | undefined> => {
        if (!target) return undefined;
        aborted(signal);
        const existing = routeByTarget.get(target);
        if (existing) return existing;
        const physical = archive.physicalName(target);
        if (!physical) return undefined;
        const mediaType = mediaTypeForPart(physical);
        const metafile = !mediaType && isMetafilePart(physical);
        if (!mediaType && !metafile && extname(physical)) return undefined;
        const size = archive.size(physical);
        if (size === undefined || size <= 0 || size > maxSingle || totalBytes + size > maxTotal) return undefined;
        let raw: Buffer;
        try {
          raw = archive.readSync(physical, maxSingle);
        } catch {
          return undefined;
        }
        let payload = raw;
        let width: number;
        let height: number;
        let outputMediaType: ImageMediaType;
        let ext: string;
        if (metafile) {
          try {
            const plan = await planStaticImage(raw, { maxImagePixels: config.maxImagePixels }, { metafileRenderer: true, signal });
            if (plan.status !== 'ready') return undefined;
            if (plan.backend === 'windows-gdiplus') metafileRenderer ??= new WindowsMetafileRenderer(signal);
            const prepared = await staticImageInput(raw, plan, config.maxImagePixels, true, signal, metafileRenderer);
            const limit = Math.min(maxSingle, maxTotal - totalBytes);
            payload = prepared.nativePng && prepared.nativePng.length <= limit
              ? prepared.nativePng
              : await encodeStaticPng(prepared.open(), plan.width, plan.height, limit, signal);
            width = plan.width;
            height = plan.height;
            outputMediaType = 'image/png';
            ext = '.png';
          } catch (error) {
            if (error instanceof DocumentError && error.code === 'FS_ABORTED') throw error;
            return undefined;
          }
        } else {
          const inspected = inspectOriginalImage(raw, config, mediaType);
          if (!inspected) return undefined;
          width = inspected.width;
          height = inspected.height;
          outputMediaType = inspected.mediaType;
          ext = extname(physical).toLowerCase() || '.' + imageExtension(inspected.mediaType);
        }
        const sha256 = createHash('sha256').update(payload).digest('hex');
        const file = `${WORKBOOK_IMAGES_DIRECTORY}/${sha256}${ext}`;
        if (!files.has(file)) {
          if (payload.length > maxSingle || totalBytes + payload.length > maxTotal) return undefined;
          totalBytes += payload.length;
          files.set(file, payload);
        }
        const figureId = figures[sheetIdx]!.number(target);
        const route = `sheets/${sheetNumber}/figures/${figureId}/image.png`;
        routeByTarget.set(target, route);
        images.push({
          route,
          sheetIndex: sheetNumber,
          figureId,
          target: physical,
          file,
          sha256,
          bytes: payload.length,
          width,
          height,
          mimeType: outputMediaType,
          ...(alt ? { alt } : {}),
        });
        return route;
      };

      for (const cell of sheet.cells ?? []) {
        if (!cell.richImage?.target) continue;
        const route = await register(cell.richImage.target, cell.richImage.alt);
        if (route) cell.richImage.route = route;
      }
      for (const obj of sheet.objects ?? []) {
        for (const pic of obj.drawing?.pictures ?? []) {
          if (!pic.target) continue;
          const route = await register(pic.target, pic.description ?? pic.name);
          if (route) pic.figureRoute = route;
        }
      }
    }
  } finally {
    metafileRenderer?.dispose();
  }

  return { images, files };
}

export function workbookImageArtifactKey(entry: Pick<WorkbookMediaImageEntry, 'file'>): string {
  return `workbook-image:${entry.file}`;
}

export function parseWorkbookImagesManifest(bytes: Buffer): WorkbookMediaImageEntry[] {
  const parsed = JSON.parse(bytes.toString('utf8')) as { images?: unknown } | null;
  if (!parsed || !Array.isArray(parsed.images)) {
    throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid workbook image manifest.', { stage: 'parse' });
  }
  return parsed.images as WorkbookMediaImageEntry[];
}

export async function loadWorkbookImageArtifacts(
  directory: string,
  manifestName: string,
  remaining: number,
  config: DocumentConfig,
  signal?: AbortSignal,
): Promise<Record<string, Buffer>> {
  if (manifestName !== WORKBOOK_IMAGES_MANIFEST) {
    throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid workbook image manifest name.', { stage: 'parse' });
  }
  const manifest = await readArtifact(directory, manifestName, remaining);
  const artifacts: Record<string, Buffer> = { [manifestName]: manifest };
  let budget = remaining - manifest.length;
  for (const item of parseWorkbookImagesManifest(manifest)) {
    aborted(signal);
    const key = workbookImageArtifactKey(item);
    if (artifacts[key]) continue;
    const payload = await readArtifact(directory, item.file, Math.min(config.maxImageBytes, item.bytes, budget));
    if (payload.byteLength !== item.bytes || createHash('sha256').update(payload).digest('hex') !== item.sha256) {
      throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Workbook image artifact failed integrity check.', { stage: 'parse' });
    }
    budget -= payload.length;
    artifacts[key] = payload;
  }
  return artifacts;
}
