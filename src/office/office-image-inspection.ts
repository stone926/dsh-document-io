import { DocumentError } from '../errors.js';
import type { DocumentConfig } from '../service-types.js';
import type { WorkerResult } from '../worker-types.js';
import { WorkbookBudget } from '../xlsx/xlsx-budget.js';
import { identifyOfficePackage, readOfficeXml } from '../xlsx/xlsx-opc.js';
import { editOfficeXml, officeOpenTag } from './office-xml-edits.js';
import { attr, type XlsxXmlTag } from '../xlsx/xlsx-xml.js';
import { XlsxZip } from '../xlsx/xlsx-zip.js';
import { hiddenSlide, PPTX_MAPPING_VERSION, readSlideDirectory } from '../pptx/pptx-package.js';

export async function inspectOfficeImageInput(bytes: Buffer, format: 'docx' | 'pptx', config: DocumentConfig, pageLimit = true, reveal = false): Promise<{ metadata: WorkerResult; prepared?: Buffer }> {
  const archive = await XlsxZip.open(bytes, config);
  const budget = new WorkbookBudget(config);
  const pkg = await identifyOfficePackage(archive, budget);
  if (pkg?.format !== format) throw new DocumentError('DOCUMENT_TYPE_MISMATCH', 'The Office package has a different main document type.', { stage: 'inspect' });
  if (format === 'docx') return { metadata: { format, pageCount: null, slideCount: null, hiddenSlides: [], locationKind: 'structural', warnings: [] } };

  const limit = pageLimit ? config.maxDocumentPages : Infinity;
  const { slides, liveSlideCount } = await readSlideDirectory(archive, pkg.part, budget, limit);
  const hiddenSlides: number[] = [], edits = new Map<string, Buffer>();
  for (const [index, part] of slides.entries()) {
    let root = true;
    const hidden = (tag: XlsxXmlTag) => {
      if (!root) return false;
      root = false;
      if (!hiddenSlide(tag.uri, tag.local, attr(tag, 'show'))) return false;
      hiddenSlides.push(index + 1);
      return true;
    };
    if (reveal) {
      const patch = await editOfficeXml(archive, part, budget, (event, token, replace) => {
        if (event === 'open' && hidden(token.tag)) replace(token.start, token.end, officeOpenTag(token.tag, { show: '1' }));
      });
      if (patch) edits.set(part, patch);
    } else await readOfficeXml(archive, part, budget, { open: hidden });
  }
  const truncated = liveSlideCount - slides.length;
  const metadata = { format, slideCount: slides.length, pageCount: slides.length, locationKind: 'slide', liveSlideCount,
    truncatedSlideCount: truncated, pageMapping: truncated ? 'truncated' : 'source-order-verified', mappingVersion: PPTX_MAPPING_VERSION,
    hiddenSlides, warnings: truncated ? [`Source slide order was inspected for the first ${slides.length} of ${liveSlideCount} slides.`] : [] };
  return { metadata, prepared: edits.size ? await archive.replace(edits, config) : undefined };
}
