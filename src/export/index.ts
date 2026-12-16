import { publicAlerts } from '../reading-facts.js';
import { resourceReport } from '../resource-report.js';
import type { ServiceArgs, Source } from '../service-types.js';
import type { BoundResource } from '../resource-types.js';
import { aborted, DocumentError } from '../errors.js';
import { isOfficeConversionFormat, isWorkbook } from '../document-formats.js';
import { jsonBytes, parseResourceUri } from '../resource-registry.js';
import { RECALCULATED_WORKBOOK } from '../xlsx/workbook-routes.js';
import { fail } from '../resource-projection-utils.js';
import { defaultAssetsEnabled, exportCategoryFor, isExportFormat, SOURCE_FORMAT_HINT, supportsAssets, supportsRecalculateFormat } from './capabilities.js';
import { assertExportTotalBudget } from './package.js';
import { producePdfPages } from './producers/pdf-pages.js';
import { produceOfficeConversion } from './producers/convert.js';
import { produceContentExtract, type ExtractOwner } from './producers/extract.js';
import { produceRawExport } from './producers/raw.js';
import { producePngRender } from './producers/render.js';
import type { ExportFormat, ExtractExportFormat, PreparedExport, RawExportFormat } from './types.js';
import { withRecoveryMode } from '../recovery-policy.js';
import { resolveWorkbookSelections } from '../xlsx/workbook-view.js';

export async function prepareDocumentExport(owner: ExtractOwner, args: ServiceArgs): Promise<PreparedExport> {
  const rawFormat = args.exportFormat;
  if (!isExportFormat(rawFormat)) {
    if (rawFormat === 'source') {
      fail('INVALID_ARGUMENT', SOURCE_FORMAT_HINT);
    }
    fail('INVALID_ARGUMENT', 'Unsupported export format.');
  }
  const format = rawFormat;
  const category = exportCategoryFor(format);

  const parsedUri = args.resourceUri
    ? parseResourceUri(args.resourceUri, { maxEmbeddedDepth: owner.config.maxEmbeddedDepth, preferImage: format === 'png' })
    : undefined;
  const hasRangeSelection = Boolean(args.selection?.sheet || args.selection?.range || args.worksheetReferences?.length);
  if (parsedUri && parsedUri.nodeLevel !== 'A' && (args.pages !== undefined || hasRangeSelection)) {
    fail('INVALID_ARGUMENT', `Selectors cannot be combined with a ${parsedUri.nodeLevel === 'B' ? 'unit' : 'leaf'} URI; pass them on ${parsedUri.rootUri}.`);
  }
  if (args.include_assets !== undefined && !supportsAssets(format)) {
    fail('INVALID_ARGUMENT', 'assets applies only to text, markdown, html, and json exports.');
  }
  if (args.dpi !== undefined && format !== 'png') {
    fail('INVALID_ARGUMENT', 'dpi applies only to png exports.');
  }
  if (args.pages !== undefined && hasRangeSelection) {
    fail('INVALID_ARGUMENT', 'pages and range are mutually exclusive.');
  }
  const pdfSelection = format === 'pdf' && args.format === 'pdf';
  if ((category === 'convert' || category === 'raw') && ((!pdfSelection && args.pages !== undefined) || hasRangeSelection)) {
    fail('INVALID_ARGUMENT', `${format} export cannot be combined with pages or range.`);
  }

  const uriContent = parsedUri?.contentBasis;
  if (args.content !== undefined && uriContent !== undefined && args.content !== uriContent) {
    fail('INVALID_ARGUMENT', `content="${args.content}" conflicts with a ${uriContent}/ resource URI.`);
  }
  const effectiveContent = args.content ?? uriContent;
  if (effectiveContent !== undefined && effectiveContent !== 'visible' && category !== 'extract') {
    fail('INVALID_ARGUMENT', `content="${effectiveContent}" applies only to text, markdown, html, json, csv, and tsv exports.`);
  }
  const bound = await owner.bind({
    ...args,
    ...(effectiveContent && effectiveContent !== 'visible' ? { content: effectiveContent } : {}),
    ...(parsedUri ? { resourceUri: parsedUri.canonicalUri } : {}),
    intent: format === 'png' ? 'image' : 'text',
  });
  if (bound.args.worksheetReferences?.length && !bound.args.selection?.sheet) {
    const selections = await resolveWorkbookSelections(owner, bound, bound.args.worksheetReferences);
    if (selections.length !== 1) {
      fail('INVALID_ARGUMENT', 'export range must select a single worksheet or area.');
    }
    bound.args = { ...bound.args, selection: selections[0], worksheetReferences: undefined };
  }
  return withRecoveryMode(bound.args.recoveryMode ?? 'strict', () =>
    produceBoundExport(owner, bound, format, bound.args.resourceUri ? parseResourceUri(bound.args.resourceUri).route : undefined, args.source));
}

async function produceBoundExport(owner: ExtractOwner, bound: BoundResource, format: ExportFormat,
  requestedRoute: string | undefined, authorizedSource: Source): Promise<PreparedExport> {
  const boundArgs = bound.args;
  const category = exportCategoryFor(format);
  const recalculatedRoute = requestedRoute !== undefined && requestedRoute.startsWith(RECALCULATED_WORKBOOK);

  if (boundArgs.recalculate !== undefined) {
    if (!isWorkbook(boundArgs.format)) {
      throw new DocumentError('INVALID_ARGS', 'recalculate applies only to XLS and XLSX workbooks.', { stage: 'export' });
    }
    if (boundArgs.recalculate === false && recalculatedRoute) {
      throw new DocumentError('INVALID_ARGS', 'recalculate=false conflicts with a recalculated/ resource URI.', { stage: 'export' });
    }
    if (boundArgs.recalculate === true && !supportsRecalculateFormat(format)) {
      throw new DocumentError('INVALID_ARGS', `recalculate cannot be combined with ${format} exports.`, { stage: 'export' });
    }
  }

  const shouldRecalculate = boundArgs.recalculate === true || (recalculatedRoute && boundArgs.recalculate !== false);
  const includeAssets = supportsAssets(format)
    ? (boundArgs.include_assets ?? defaultAssetsEnabled(format, boundArgs.format))
    : false;
  const includeEvidence = boundArgs.includeEvidence === true;
  const assetLinkPrefix = boundArgs.assetLinkPrefix ?? 'assets';
  const evidenceLinkPrefix = boundArgs.evidenceLinkPrefix ?? 'evidence';

  let prepared: PreparedExport;
  if (format === 'pdf' && boundArgs.format === 'pdf') {
    prepared = await producePdfPages(owner, bound, requestedRoute);
  } else if (isOfficeConversionFormat(format)) {
    if (boundArgs.pages !== undefined) fail('INVALID_ARGUMENT', 'Office conversion exports the entire document.');
    const allowedRoute = requestedRoute === undefined
      || requestedRoute === 'reading.txt'
      || (isWorkbook(boundArgs.format) && requestedRoute === `${RECALCULATED_WORKBOOK}reading.txt`);
    if (!allowedRoute) {
      fail('INVALID_ARGUMENT', `${format} conversion requires a document path or document root URI (reading.txt).`);
    }
    prepared = await produceOfficeConversion(owner, bound, format, shouldRecalculate);
  } else if (format === 'png') {
    prepared = await producePngRender(owner, bound, requestedRoute, authorizedSource, includeEvidence);
  } else if (category === 'raw') {
    prepared = await produceRawExport(owner, bound, format as RawExportFormat, requestedRoute, includeEvidence);
  } else {
    prepared = await produceContentExtract(owner, bound, format as ExtractExportFormat, requestedRoute, authorizedSource, {
      includeAssets,
      includeEvidence,
      assetLinkPrefix,
      evidenceLinkPrefix,
      recalculate: shouldRecalculate,
    });
  }

  if (includeEvidence) {
    const report = resourceReport(bound.state, { alerts: publicAlerts(prepared.alerts) }, {
      coverage: prepared.coverage, diagnostics: { selection: prepared.selection, representation: prepared.representation,
        format, recalculated: prepared.recalculated },
    });
    prepared.evidenceFiles.push({ name: 'report.json', data: jsonBytes(report), encoding: 'utf8' });
  }
  assertExportTotalBudget(prepared, owner.config.maxArtifactBytes);
  aborted(boundArgs.signal);
  return prepared;
}
