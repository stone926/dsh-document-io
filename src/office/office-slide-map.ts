import { DocumentError } from '../errors.js';
import type { OfficeInspection } from './office-types.js';

export function slideMappingError(reason = 'page-mapping-unavailable') {
  return new DocumentError('DOCUMENT_PAGE_MAPPING_UNAVAILABLE', 'Could not verify the PDF page against the source slide order.',
    { stage: 'export-pdf', reason });
}

export function sourceSlideMap(inspection: OfficeInspection | undefined, format: string) {
  const { slideCount, liveSlideCount, truncatedSlideCount, pageMapping, hiddenSlides, mappingVersion } = inspection ?? {};
  if (pageMapping === 'truncated') throw slideMappingError('page-mapping-truncated');
  if (typeof slideCount !== 'number' || !Number.isSafeInteger(slideCount) || slideCount < 1 ||
    pageMapping !== 'source-order-verified' || liveSlideCount !== slideCount || truncatedSlideCount !== 0 ||
    (format === 'ppt' && mappingVersion !== 'ppt-live-persist-1') || !Array.isArray(hiddenSlides) ||
    hiddenSlides.some((number, i) => !Number.isSafeInteger(number) || number < 1 || number > slideCount || (i > 0 && number <= hiddenSlides[i - 1]!))) {
    throw slideMappingError();
  }
  return { count: slideCount, hidden: hiddenSlides as number[] };
}
