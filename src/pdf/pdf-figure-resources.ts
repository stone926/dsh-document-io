import { readArtifact } from '../cache.js';
import { inspectOriginalImage } from '../image/original-image.js';
import { pdfJob } from './pdf-job.js';
import type { PdfResources } from './pdf-resources.js';
import { hash } from '../resource-registry.js';
import { relativePosition } from '../office/office-reading-order.js';
import { displayRoute, IMAGE_RESOURCE_LEAF, IMAGE_RESOURCE_LEAF_PATTERN } from '../resource-uri.js';
import type { BoundResource, PdfPageIndexEntry, ResourceState, TextResource } from '../resource-types.js';
import { fail, ref } from '../resource-projection-utils.js';
import { lineRange } from '../reading-facts.js';

const figure = new RegExp('^(?:meta/)?pages/([1-9]\\d*)/figures/([1-9]\\d*)/(' + IMAGE_RESOURCE_LEAF_PATTERN + '|record\\.json)$');

export function figureIndex(page: PdfPageIndexEntry, uri: (path: string) => string): TextResource {
  const lines = ['[Source bitmaps · see pages/' + page.page + ' for clipping and overlays]'];
  const references = [];
  const images = (page.images ?? []).map((image, index) => ({ ...image, number: index + 1 }));
  images.sort((a, b) => Number(!!a.beside) - Number(!!b.beside) || a.bbox[1] - b.bbox[1] || a.bbox[0] - b.bbox[0] || a.number - b.number);
  for (const image of images) {
    const { bbox: box, pixelWidth, pixelHeight, number, beside } = image;
    const path = 'pages/' + page.page + '/figures/' + number + '/' + IMAGE_RESOURCE_LEAF;
    const position = page.visual && (box[2] - box[0]) * (box[3] - box[1]) >= page.visual.width * page.visual.height * .8
      ? 'page-sized' : page.visual && relativePosition(box, page.visual);
    const details = [position, beside && 'beside ' + JSON.stringify(beside)];
    if (!pixelWidth || !pixelHeight) {
      lines.push([...details, '[Source dimensions unknown. See page image]'].filter(Boolean).join(' · '));
      continue;
    }
    lines.push([displayRoute(path, 'read_image'), ...details, pixelWidth + '×' + pixelHeight + ' px'].filter(Boolean).join(' · '));
    references.push({ ...ref(uri(path), 'PDF image ' + number, 'image'), lines: [lineRange(lines.length)] });
  }
  return { type: 'text', selection: 'PDF page ' + page.page + ' images', lines, references, alerts: [],
    representation: 'pdf-figure-index', processedUnits: 1, totalUnits: 1 };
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
  if (route.endsWith('/record.json')) {
    return registry.locked(state.mount, current => {
      if (!current.resources[route]) registry.publish(current, route, {
        type: 'text', selection: 'PDF figure metadata', representation: 'pdf-figure-metadata',
        lines: JSON.stringify(metadata, null, 2).split('\n'), raw: metadata, references: [], alerts: [], processedUnits: 1, totalUnits: 1,
      });
      return current;
    }, bound.args.signal);
  }
  return owner.flights.run(state.mount + ':' + prefix, async signal => {
    const png = await pdfJob(service, { ...bound, state }, 'pdf_figure', { page, figure: ordinal },
      config.totalTimeoutMs, async (result, directory) => {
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
