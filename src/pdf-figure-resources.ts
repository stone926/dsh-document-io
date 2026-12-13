import { readArtifact } from './cache.js';
import { inspectOriginalImage } from './original-image.js';
import { pdfJob } from './pdf-job.js';
import type { PdfResources } from './pdf-resources.js';
import { hash } from './resource-registry.js';
import { IMAGE_RESOURCE_LEAF, IMAGE_RESOURCE_LEAF_PATTERN } from './resource-uri.js';
import type { BoundResource, PdfPageIndexEntry, ResourceState, TextResource } from './resource-types.js';
import { fail, ref } from './resource-projection-utils.js';
import { lineRange } from './reading-facts.js';

const figure = new RegExp('^pages/([1-9]\\d*)/figures/([1-9]\\d*)/(' + IMAGE_RESOURCE_LEAF_PATTERN + '|meta\\.json)$');

export function figureIndex(page: PdfPageIndexEntry, uri: (path: string) => string, limit: number): TextResource {
  const lines = ['[Embedded bitmaps in source pixel coordinates. Page clipping, masks and overlays can change their appearance.]'];
  if (page.images?.length === limit) lines.push('[Image inventory limit reached. The page may contain additional images.]');
  const references = [];
  for (const [i, image] of (page.images ?? []).entries()) {
    if (!image.pixelWidth || !image.pixelHeight) {
      lines.push((i + 1) + '. [Source dimensions unavailable. Inspect the page image.]');
      continue;
    }
    const path = 'pages/' + page.page + '/figures/' + (i + 1) + '/' + IMAGE_RESOURCE_LEAF;
    lines.push((i + 1) + '. ' + image.pixelWidth + '×' + image.pixelHeight + ' px — ' + path);
    references.push({ ...ref(uri(path), 'PDF image ' + (i + 1), 'image'), lines: [lineRange(lines.length)] });
  }
  return { type: 'text', selection: 'PDF page ' + page.page + ' images', lines, references, alerts: [],
    representation: 'pdf-figure-index-v1', processedUnits: 1, totalUnits: 1 };
}

export function pdfFigurePage(route: string) {
  const match = figure.exec(route) ?? /^pages\/([1-9]\d*)\/figures\/index\.txt$/.exec(route);
  return match && Number(match[1]);
}

export async function ensurePdfFigure(pdf: PdfResources, bound: BoundResource, route: string): Promise<ResourceState> {
  const match = figure.exec(route);
  const page = pdfFigurePage(route);
  if (!page) fail('RESOURCE_NOT_FOUND', 'Unknown PDF figure.');
  const state = await pdf.ensure(bound, page);
  if (state.resources[route]) return state;
  if (!match) fail('RESOURCE_NOT_FOUND', 'This page has no registered embedded images. Read the page image.');
  const ordinal = Number(match[2]);
  const item = pdf.selection(state, page).pages.find(entry => entry.page === page)?.images?.[ordinal - 1];
  if (!item) fail('RESOURCE_NOT_FOUND', 'Unknown PDF figure on this page. Read its figures/index.txt.');
  const prefix = 'pages/' + page + '/figures/' + ordinal + '/';
  const metadata = { page, figure: ordinal, width: item.pixelWidth, height: item.pixelHeight,
    clippedBounds: item.bbox, coordinateOrigin: 'TOPLEFT', unit: 'pdf-point' };
  const { registry, owner } = pdf;
  const { config, service } = owner;
  if (route.endsWith('/meta.json')) {
    return registry.locked(state.mount, current => {
      if (!current.resources[route]) registry.publish(current, route, {
        type: 'text', selection: 'PDF figure metadata', representation: 'pdf-figure-metadata-v1',
        lines: JSON.stringify(metadata, null, 2).split('\n'), raw: metadata, references: [], alerts: [], processedUnits: 1, totalUnits: 1,
      });
      return current;
    }, bound.args.signal);
  }
  return owner.flights.run(state.mount + ':' + prefix, async signal => {
    const png = await pdfJob(service, { ...bound, state }, 'pdf_figure', { page, figure: ordinal },
      config.pdfPageRenderTimeoutMs, async (result, directory) => {
        const bytes = await readArtifact(directory, result.artifacts?.image, Math.min(config.maxImageBytes, config.maxArtifactBytes));
        const info = inspectOriginalImage(bytes, config, 'image/png');
        if (!info || result.page !== page || result.figure !== ordinal || result.preparedSha256 !== hash(bytes)
          || info.width !== metadata.width || info.height !== metadata.height || info.frames !== 1) {
          fail('WORKER_PROTOCOL', 'PDF figure does not match its registered page, dimensions or content digest.');
        }
        return bytes;
      }, signal);
    const artifact = await registry.putBytes(state, png, 'png');
    return registry.locked(state.mount, current => {
      const path = prefix + IMAGE_RESOURCE_LEAF;
      if (!current.resources[path]) registry.publish(current, path, {
        type: 'image', selection: 'PDF page ' + page + ' embedded image ' + ordinal, evidenceKind: 'embedded-asset',
        artifact, imageHash: hash(png), metadata: { width: metadata.width, height: metadata.height,
          renderer: 'PDFium', pageKind: 'embedded-asset', warnings: [] },
      });
      return current;
    }, signal);
  }, bound.args.signal);
}
