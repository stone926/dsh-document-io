import type { DocumentResources } from '../../document-resources.js';
import type { BoundResource, ExportFile, ResourceAlert, ResourceRenderResult, ResourceState } from '../../resource-types.js';
import type { ServiceArgs } from '../../service-types.js';
import { isEbook, isPresentation, isWord, isWorkbook } from '../../document-formats.js';
import { checkedExportBytes } from '../../export-options.js';
import { distinctLeafAlerts } from '../../reading-facts.js';
import { jsonBytes } from '../../resource-registry.js';
import { fail, label } from '../../resource-projection-utils.js';
import { isImageResourceRoute, parseResourceUri, resourceUri } from '../../resource-uri.js';
import type { PreparedExport } from '../types.js';

function sanitizeRangeToken(range: string): string {
  return range.trim().replaceAll(':', '-').replace(/[^A-Za-z0-9_-]/g, '_');
}

function uniqueName(base: string, extension: string, used: Set<string>): string {
  const candidate = `${base}${extension}`;
  if (!used.has(candidate.toLowerCase())) {
    used.add(candidate.toLowerCase());
    return candidate;
  }
  for (let suffix = 2; ; suffix++) {
    const next = `${base}-${String(suffix).padStart(2, '0')}${extension}`;
    if (!used.has(next.toLowerCase())) {
      used.add(next.toLowerCase());
      return next;
    }
  }
}

function renderedItemFileName(
  item: ResourceRenderResult,
  index: number,
  state: ResourceState,
  used: Set<string>,
): string {
  if (item.label.evidence === 'worksheet range' || item.selection?.sheet || item.selection?.range) {
    const sheetName = item.label.sheet ?? item.selection?.sheet;
    const sheetIndex = (sheetName ? state.workbook?.sheetNames.indexOf(sheetName) ?? -1 : -1) + 1
      || item.sourceWorksheetOrder || index + 1;
    const range = item.label.range ?? item.selection?.range;
    const base = range
      ? `sheet-${String(sheetIndex).padStart(2, '0')}-${sanitizeRangeToken(range)}`
      : `sheet-${String(sheetIndex).padStart(2, '0')}`;
    return uniqueName(base, '.png', used);
  }
  const unit = item.page ?? item.label.index ?? index + 1;
  const prefix = isPresentation(state.format) ? 'slide' : 'page';
  return uniqueName(`${prefix}-${String(unit).padStart(4, '0')}`, '.png', used);
}

export async function producePngRender(
  owner: Pick<DocumentResources, 'config' | 'registry' | 'render' | 'renderBatch' | 'sourceDto'>,
  bound: BoundResource,
  requestedRoute: string | undefined,
  authorizedSource: ServiceArgs['source'],
  includeEvidence: boolean,
): Promise<PreparedExport> {
  const { state, args } = bound;
  const parsedUri = args.resourceUri ? parseResourceUri(args.resourceUri, { preferImage: true }) : undefined;
  const singleImageLeaf = Boolean(parsedUri && (parsedUri.nodeLevel !== 'A' || isImageResourceRoute(parsedUri.route)));
  if (isEbook(state.format) && !singleImageLeaf) {
    fail('PAGE_TEXT_UNAVAILABLE', 'Ebooks have no fixed physical page numbers. Export an embedded image URI as PNG.');
  }
  const imageArgs: ServiceArgs = {
    ...args,
    ...(state.source.embedding ? { source: authorizedSource } : {}),
    ...(singleImageLeaf && requestedRoute
      ? { resourceUri: resourceUri(owner.registry.addressName(state.mount), requestedRoute, bound.version) }
      : parsedUri
        ? { resourceUri: parsedUri.rootUri }
        : {}),
    expectedResourceMount: state.mount,
    imageLimits: undefined,
    imageOutput: 'png',
    maxImages: owner.config.maxDocumentPages,
    maxTotalImageBytes: owner.config.maxArtifactBytes,
  };

  const mainFiles: ExportFile[] = [];
  const alerts: ResourceAlert[] = [];
  let payloadBytes = 0;
  let dpi: number | undefined = args.dpi;
  let selection = requestedRoute ?? label(state.format, undefined, args.selection ?? state.recipe.selection);
  let representation = 'rendered-images-v5';

  if (singleImageLeaf) {
    const rendered = await owner.render(imageArgs);
    payloadBytes = checkedExportBytes(rendered.image.length, owner.config.maxArtifactBytes);
    mainFiles.push({
      name: 'image.png',
      data: rendered.image,
      encoding: 'binary',
      width: rendered.width,
      height: rendered.height,
      ...(rendered.page !== undefined ? { page: rendered.page } : {}),
    });
    alerts.push(...(rendered.alerts ?? []));
    dpi = rendered.dpi ?? dpi;
    selection = rendered.selectionLabel ?? selection;
    if (isWord(state.format)) {
      representation = requestedRoute?.startsWith('layout/') ? 'word-layout-image-v2' : 'word-static-preview-v2';
    }
  } else {
    const batch = await owner.renderBatch(imageArgs);
    const freshState = await owner.registry.load(state.mount, args.signal).catch(() => state);
    const used = new Set<string>();
    for (const [index, item] of batch.items.entries()) {
      payloadBytes = checkedExportBytes(payloadBytes + item.image.length, owner.config.maxArtifactBytes);
      const name = renderedItemFileName(item, index, freshState, used);
      mainFiles.push({
        name,
        data: item.image,
        encoding: 'binary',
        width: item.width,
        height: item.height,
        ...(item.page !== undefined ? { page: item.page } : {}),
      });
      alerts.push(...(item.alerts ?? []));
    }
    alerts.push(...batch.alerts);
    dpi = batch.dpi ?? batch.items[0]?.dpi ?? dpi;
    if (args.selection?.sheet) {
      selection = label(state.format, undefined, args.selection);
    } else if (isWorkbook(state.format) && args.pages === undefined) {
      selection = `visible worksheets (${mainFiles.length} image${mainFiles.length === 1 ? '' : 's'})`;
    } else {
      const units = mainFiles.map(file => file.page).filter((page): page is number => page !== undefined);
      const unitLabel = isPresentation(state.format) ? 'slides' : 'pages';
      selection = units.length ? `${unitLabel} ${units.join(',')}` : `${mainFiles.length} rendered image(s)`;
    }
    if (isWord(state.format)) {
      representation = 'word-layout-image-v2';
    }
  }

  const evidenceFiles: ExportFile[] = [];
  if (includeEvidence) {
    if (isWord(state.format)) {
      evidenceFiles.push({
        name: 'coverage.json',
        data: jsonBytes({
          scope: selection,
          representation,
          sourceObjectAccounting: 'not-requested',
          semanticFidelity: 'not-proven',
          objectToPageMapping: 'unknown',
        }),
        encoding: 'utf8',
      });
    }
    if (alerts.length) {
      evidenceFiles.push({
        name: 'issues.json',
        data: jsonBytes(distinctLeafAlerts(alerts).map((item, index) => ({
          id: `export-${index + 1}`,
          ...item,
          source: state.source.sourcePath,
          selection,
        }))),
        encoding: 'utf8',
      });
    }
  }

  const main = mainFiles.length === 1 ? mainFiles[0]!.name : null;
  const defaultFileName = main ?? 'image.png';

  return {
    format: 'png',
    category: 'render',
    source: owner.sourceDto(state, bound.version),
    representation,
    selection,
    defaultFileName,
    main,
    pageCount: mainFiles.length,
    ...(dpi !== undefined ? { dpi } : {}),
    mainFiles,
    assetFiles: [],
    assetRecords: [],
    evidenceFiles,
    coverage: {
      selectedProcessingComplete: true,
      projectionComplete: true,
      assets: 'not-applicable',
      semanticQuality: 'not-verified',
    },
    alerts: distinctLeafAlerts(alerts),
  };
}
