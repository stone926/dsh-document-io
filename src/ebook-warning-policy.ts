import type { EbookSectionIssues } from './ebook-parser.js';

const informational = new Set(['EBOOK_IMAGE_PIXELS_DEFERRED', 'EBOOK_NONLINEAR_SPINE_INCLUDED', 'EBOOK_DUPLICATE_MANIFEST_ITEM_IGNORED',
  'EBOOK_LINKED_RESOURCE_INCLUDED', 'EBOOK_STYLESHEET_IMAGE_UNAVAILABLE']);
export const EBOOK_OMITTED_CONTENT = 'EBOOK_ACTIVE_CONTENT_OMITTED';
export const ebookInformationalCode = (code: string) => informational.has(code);

export function ebookScriptOnly(section: EbookSectionIssues) {
  const elements = Object.keys(section.omittedElements ?? {});
  return elements.length === 1 && elements[0] === 'script';
}

export function ebookWarningHasKnownLoss(warning: string, sections: readonly EbookSectionIssues[]) {
  const code = warning.split(':', 1)[0]!;
  if (ebookInformationalCode(code)) return false;
  if (code !== EBOOK_OMITTED_CONTENT) return true;
  const affected = sections.filter(section => section.issueCodes?.includes(code));
  return !affected.length || !affected.every(ebookScriptOnly);
}
