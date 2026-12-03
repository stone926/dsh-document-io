const informational = new Set(['EBOOK_IMAGE_PIXELS_DEFERRED', 'EBOOK_NONLINEAR_SPINE_INCLUDED', 'EBOOK_DUPLICATE_MANIFEST_ITEM_IGNORED',
  'EBOOK_LINKED_RESOURCE_INCLUDED', 'EBOOK_STYLESHEET_IMAGE_UNAVAILABLE']);
export const ebookInformationalCode = (code: string) => informational.has(code);
export const ebookWarningHasKnownLoss = (warning: string) => !ebookInformationalCode(warning.split(':', 1)[0]!);
