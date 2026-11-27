import { DocumentError } from './errors.js';
import type { DocumentConfig } from './service-types.js';
import type { WorkerResult } from './worker-types.js';
import { WorkbookBudget } from './xlsx-budget.js';
import { identifyOfficePackage, readOfficeXml, readRelationships, relationshipId, relationshipKind } from './xlsx-opc.js';
import { editOfficeXml, officeOpenTag } from './office-xml-edits.js';
import { attr, type XlsxXmlTag } from './xlsx-xml.js';
import { XlsxZip } from './xlsx-zip.js';

const presentationNamespaces = new Set(['http://schemas.openxmlformats.org/presentationml/2006/main', 'http://purl.oclc.org/ooxml/presentationml/main']);
const malformed = () => new DocumentError('DOCUMENT_PAGE_MAPPING_UNAVAILABLE', 'The source presentation does not identify an unambiguous ordered slide list.',
  { stage: 'inspect', reason: 'page-mapping-unavailable' });

export async function inspectOfficeImageInput(bytes: Buffer, format: 'docx' | 'pptx', config: DocumentConfig, pageLimit = true, reveal = false): Promise<{ metadata: WorkerResult; prepared?: Buffer }> {
  const archive = await XlsxZip.open(bytes, config);
  const budget = new WorkbookBudget(config);
  const pkg = await identifyOfficePackage(archive, budget);
  if (pkg?.format !== format) throw new DocumentError('DOCUMENT_TYPE_MISMATCH', 'The Office package has a different main document type.', { stage: 'inspect' });
  if (format === 'docx') return { metadata: { format, pageCount: null, slideCount: null, hiddenSlides: [], locationKind: 'structural', warnings: [] } };

  const relations = await readRelationships(archive, pkg.part, budget);
  const slides: string[] = [], seen = new Set<string>();
  const limit = pageLimit ? config.maxDocumentPages : Infinity;
  const path: string[] = [];
  let listFound = false;
  await readOfficeXml(archive, pkg.part, budget, {
    open(tag) {
      path.push(presentationNamespaces.has(tag.uri) ? tag.local : '');
      if (path[0] !== 'presentation') throw malformed();
      if (path.length === 2 && path[1] === 'sldIdLst') {
        if (listFound) throw malformed();
        listFound = true;
      } else if (path.length === 3 && path[1] === 'sldIdLst' && path[2] === 'sldId') {
        const ref = relations.get(relationshipId(tag) ?? '');
        const part = ref?.part && archive.physicalName(ref.part);
        if (!ref || relationshipKind(ref) !== 'slide' || !part || seen.has(part)) throw malformed();
        seen.add(part);
        if (slides.length < limit) slides.push(part);
      }
    },
    close() { path.pop(); },
  });
  const hiddenSlides: number[] = [], edits = new Map<string, Buffer>();
  for (const [index, part] of slides.entries()) {
    let root = true;
    const hidden = (tag: XlsxXmlTag) => {
      if (!root) return false;
      root = false;
      if (!presentationNamespaces.has(tag.uri) || tag.local !== 'sld') throw malformed();
      const show = attr(tag, 'show');
      if (show === '0' || show === 'false') { hiddenSlides.push(index + 1); return true; }
      if (show !== undefined && show !== '1' && show !== 'true') throw malformed();
      return false;
    };
    if (reveal) {
      const patch = await editOfficeXml(archive, part, budget, (event, token, replace) => {
        if (event === 'open' && hidden(token.tag)) replace(token.start, token.end, officeOpenTag(token.tag, { show: '1' }));
      });
      if (patch) edits.set(part, patch);
    } else await readOfficeXml(archive, part, budget, { open: hidden });
  }
  const truncated = seen.size - slides.length;
  const metadata = { format, slideCount: slides.length, pageCount: slides.length, locationKind: 'slide', liveSlideCount: seen.size,
    truncatedSlideCount: truncated, pageMapping: truncated ? 'truncated' : 'source-order-verified', mappingVersion: 'pptx-source-order-1',
    hiddenSlides, warnings: truncated ? [`Source slide order was inspected for the first ${slides.length} of ${seen.size} slides.`] : [] };
  return { metadata, prepared: edits.size ? await archive.replace(edits, config) : undefined };
}
