import { fieldReading } from '../document-fields.js';
import { annotationReading, fieldGroup, pdfFields } from './pdf-annotation-reading.js';
import type { PdfBookmark, PdfPageVisual, PdfStructure } from './pdf-structure.js';
import type { DocumentConfig } from '../service-types.js';
import type { TextResource } from '../resource-types.js';
import { alert } from '../resource-projection-utils.js';

export function pdfStructureRoute(route: string) {
  return /^(?:bookmarks\.txt|(?:pages\/([1-9]\d*)\/)?(comments|links|forms)\.txt)$/u.exec(route);
}

export function bookmarkLine(bookmark: PdfBookmark) {
  const indent = '  '.repeat(Math.min(bookmark.depth - 1, 12));
  const target = bookmark.page ? 'pages/' + bookmark.page : '[page target unavailable]';
  return indent + '- ' + bookmark.title + ' — ' + target;
}

export function structureReading(route: string, structure: PdfStructure | undefined, config: DocumentConfig,
  pages: Iterable<PdfPageVisual> = []): TextResource {
  const [, number, group] = pdfStructureRoute(route)!;
  const alerts = structure?.incomplete ? [alert('PDF_STRUCTURE_INCOMPLETE',
    'PDF navigation, fields or annotations could only be read in part. Inspect the source for additional records.')] : [];
  if (!group) {
    const lines = (structure?.bookmarks ?? []).map(bookmarkLine);
    return fieldReading('PDF bookmarks', lines, config, alerts);
  }
  const entries = annotationReading(structure, group, number ? Number(number) : undefined, pages);
  return fieldReading('PDF ' + group, entries, config, alerts);
}

export function structureRoutes(structure: PdfStructure | undefined) {
  const scopes = new Map<number, Map<string, number>>();
  const labels: Record<string, string> = { bookmarks: 'PDF bookmarks', forms: 'Form values', links: 'PDF links', comments: 'PDF annotations' };
  const root = new Map<string, number>();
  scopes.set(0, root);
  if (structure?.bookmarks.length) root.set('bookmarks', structure.bookmarks.length);
  for (const { item } of pdfFields(structure)) {
    const leaf = fieldGroup(item);
    root.set(leaf, (root.get(leaf) ?? 0) + 1);
    if (!item.page) continue;
    const group = scopes.get(item.page) ?? new Map<string, number>();
    group.set(leaf, (group.get(leaf) ?? 0) + 1);
    scopes.set(item.page, group);
  }
  const attachmentPages = new Set(structure?.attachments?.map(item => item.page));
  return (page = 0) => {
    const prefix = page ? 'pages/' + page + '/' : '';
    const group = scopes.get(page);
    const references: { route: string; label: string; itemCount?: number }[] = [];
    if (attachmentPages.size && (!page || page === 1 || attachmentPages.has(page))) {
      references.push({ route: 'embedded/index.txt', label: 'PDF attachments', itemCount: structure?.attachments?.length });
    }
    for (const [key, itemCount] of group ?? []) {
      references.push({ route: prefix + key + '.txt', label: labels[key]!, itemCount });
    }
    return references;
  };
}
