import { fieldReading } from '../document-fields.js';
import type { PdfAnnotation, PdfBookmark, PdfStructure } from './pdf-structure.js';
import type { DocumentConfig } from '../service-types.js';
import type { TextResource } from '../resource-types.js';
import { alert } from '../resource-projection-utils.js';

export function pdfStructureRoute(route: string) {
  return /^(?:bookmarks\.txt|(?:pages\/([1-9]\d*)\/)?(comments|links|forms)\.txt)$/u.exec(route);
}

export function bookmarkLine(bookmark: PdfBookmark) {
  const indent = '  '.repeat(Math.min(bookmark.depth - 1, 12));
  const target = bookmark.page ? 'pages/' + bookmark.page + '/reading.txt' : '[page target unavailable]';
  return indent + '- ' + bookmark.title + ' — ' + target;
}

function kind(item: PdfAnnotation) {
  return item.type === 'Link' ? 'links' : item.type === 'Widget' ? 'forms' : 'comments';
}

function format(item: PdfAnnotation) {
  const where = item.page ? 'page ' + item.page : 'document';
  const id = item.id ? ' ' + item.id : '';
  const hiddenTag = item.hidden ? ' [hidden]' : '';
  if (item.type === 'Link') {
    const target = item.uri ?? 'pages/' + item.destination + '/reading.txt';
    return { prefix: '[' + where + '] ', content: target + (item.contents ? ' · ' + item.contents : '') + hiddenTag };
  }
  if (item.type === 'Widget') {
    const label = '[' + where + '] ' + item.name + ' = ';
    if (item.displayValue) return label + item.displayValue + ' [value ' + JSON.stringify(item.value) + ']' + hiddenTag;
    const exported = item.exportValue ? ' [export ' + JSON.stringify(item.exportValue) + ']' : '';
    return label + (item.value ?? '[unset]') + exported + hiddenTag;
  }
  const reply = item.replyTo ? ' reply to ' + item.replyTo : '';
  const location = item.rect ? ' rect ' + item.rect.join(',') : '';
  return { prefix: '[' + where + ' ' + item.type + id + reply + location + hiddenTag + '] ',
    content: [item.author, item.modified, item.contents].filter(Boolean).join(' · ') };
}

export function structureReading(route: string, structure: PdfStructure | undefined, config: DocumentConfig): TextResource {
  const [, number, group] = pdfStructureRoute(route)!;
  const alerts = structure?.incomplete ? [alert('PDF_STRUCTURE_INCOMPLETE',
    'PDF navigation, fields or annotations could only be read in part. Inspect the source for additional records.')] : [];
  if (!group) {
    const lines = (structure?.bookmarks ?? []).map(bookmarkLine);
    return fieldReading('PDF bookmarks', lines, config, alerts);
  }
  const shown = new Set<string>();
  const fields = structure?.annotations.filter(item => {
    if (number && item.page !== Number(number) || kind(item) !== group) return false;
    if (item.type !== 'Widget' || !item.fieldId) return true;
    const key = JSON.stringify([item.fieldId, item.page, item.name, item.value, item.exportValue, item.displayValue]);
    if (shown.has(key)) return false;
    shown.add(key);
    return true;
  }) ?? [];
  return fieldReading('PDF ' + group, fields.map(format), config, alerts);
}

export function structureRoutes(structure: PdfStructure | undefined) {
  const scopes = new Map<number, Map<string, number>>();
  const labels: Record<string, string> = { bookmarks: 'PDF bookmarks', forms: 'Form values', links: 'PDF links', comments: 'PDF annotations' };
  const root = new Map<string, number>();
  scopes.set(0, root);
  if (structure?.bookmarks.length) root.set('bookmarks', structure.bookmarks.length);
  for (const item of structure?.annotations ?? []) {
    const leaf = kind(item);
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
