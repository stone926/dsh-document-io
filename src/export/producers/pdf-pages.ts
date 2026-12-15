import { pdfJob } from '../../pdf/pdf-job.js';
import { readArtifact } from '../../cache.js';
import { DocumentError } from '../../errors.js';
import { hash } from '../../resource-registry.js';
import type { BoundResource, PreparedExport } from '../../resource-types.js';
import { alert, fail } from '../../resource-projection-utils.js';
import { parsePageSelection, resolvePages } from '../../view/pages.js';
import { defaultMainFileName } from '../capabilities.js';
import type { ExtractOwner } from './extract.js';

export async function producePdfPages(owner: ExtractOwner, bound: BoundResource, route?: string): Promise<PreparedExport> {
  const { state, source, args } = bound;
  const unit = route && /^pages\/([1-9]\d*)\/reading\.txt$/.exec(route);
  if (route && route !== 'reading.txt' && !unit) fail('INVALID_ARGUMENT', 'PDF page export requires the document root or a page reading.');
  const pages = unit ? unit[1] : args.pages;
  if (pages === undefined) fail('INVALID_ARGUMENT', 'Specify pages to extract a PDF selection, or use format="original" for the complete source.');
  const { maxDocumentPages, maxArtifactBytes, exportTimeoutMs } = owner.config;
  const selection = typeof pages === 'string' ? parsePageSelection(pages, maxDocumentPages) : pages;
  return pdfJob(owner.service, bound, 'pdf_copy_pages', { pages: selection }, exportTimeoutMs, async (result, directory) => {
    const invalid = () => new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'PDF page output does not match its source or selection.');
    const selected = resolvePages(selection, result.pageCount!, maxDocumentPages);
    if (result.selectedCount !== selected.length || !selected.length || selected.some(n => n > result.pageCount!)) throw invalid();
    const data = await readArtifact(directory, result.artifacts?.document, maxArtifactBytes);
    if (data.toString('ascii', 0, 5) !== '%PDF-' || hash(data) !== result.preparedSha256) throw invalid();
    const main = defaultMainFileName('pdf', source.path, 'pdf');
    return {
      format: 'pdf', category: 'convert', source: owner.sourceDto(state, bound.version),
      representation: 'pdf-page-selection-v1', selection: 'physical PDF pages ' + selected.join(','),
      defaultFileName: main, main, pageCount: selected.length,
      mainFiles: [{ name: main, data, encoding: 'binary' }], assetFiles: [], assetRecords: [], evidenceFiles: [],
      alerts: [alert('PDF_PAGE_SELECTION', 'Copied physical pages. Document bookmarks, form behavior, signatures and cross-page links may change.', 'info')],
      coverage: { selectedProcessingComplete: true, projectionComplete: true, assets: 'not-applicable', semanticQuality: 'not-verified' },
    };
  });
}
