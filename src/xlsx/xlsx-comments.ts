import { columnName, parseAddress, parseRange } from '../grid.js';
import type { WorkbookComment } from '../grid-types.js';
import { xlsxCorrupt, xlsxTooLarge } from './xlsx-budget.js';
import type { WorkbookBudget } from './xlsx-budget.js';
import { xmlInteger } from './xlsx-cell.js';
import { readOfficeXml, relatedPart } from './xlsx-opc.js';
import type { XlsxRelationship } from './xlsx-opc.js';
import { attr, decodeSpreadsheetText, isSpreadsheetNamespace, SpreadsheetRichText } from './xlsx-xml.js';
import type { XlsxXmlTag } from './xlsx-xml.js';
import type { XlsxZip } from './xlsx-zip.js';

const THREAD_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
const THREAD_REL = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
export const COMMENT_PERSON_REL = 'http://schemas.microsoft.com/office/2017/10/relationships/person';
const LIMIT_MESSAGE = 'Worksheet comments exceed their artifact budget. Choose a smaller sheet or range.';
const MAX_COMMENT_INDEX_BYTES = 16 * 1024 * 1024;

function checkIndexSize(bytes: number) {
  if (bytes > MAX_COMMENT_INDEX_BYTES) xlsxTooLarge('Workbook comment index exceeds its metadata budget.');
}

function commentAddress(value: string | undefined): string {
  try {
    const { row, col } = parseAddress(value);
    return `${columnName(col)}${row}`;
  } catch {
    return xlsxCorrupt('Worksheet comment cell coordinate is invalid.');
  }
}

export async function readCommentAuthors(archive: XlsxZip, part: string | undefined, budget: WorkbookBudget, signal?: AbortSignal) {
  const persons = new Map<string, string>();
  if (!part) return persons;
  let depth = 0, bytes = 0;
  await readOfficeXml(archive, part, budget, {
    open(tag) {
      budget.add('objects');
      if (++depth === 1 && (tag.uri !== THREAD_NAMESPACE || tag.local !== 'personList')) {
        xlsxCorrupt('Workbook comment authors part has an invalid root element.');
      }
      if (depth !== 2 || tag.uri !== THREAD_NAMESPACE || tag.local !== 'person') return;
      const id = attr(tag, 'id')?.toLowerCase(), name = decodeSpreadsheetText(attr(tag, 'displayName') ?? '');
      if (!id || persons.has(id)) xlsxCorrupt('Workbook comment author has a missing or duplicate ID.');
      bytes += Buffer.byteLength(id) + Buffer.byteLength(name);
      checkIndexSize(bytes);
      persons.set(id, name);
    },
    close() { depth--; },
  }, signal);
  return persons;
}

interface ThreadLocation { address?: string; parentId?: string }
type AddComment = (address: string, comment: WorkbookComment) => void;

async function readNotes(
  archive: XlsxZip, part: string, budget: WorkbookBudget, threads: ReadonlyMap<string, ThreadLocation>,
  includes: (address: string) => boolean, add: AddComment, remaining: () => number, signal?: AbortSignal,
) {
  const authors: string[] = [], addresses = new Set<string>(), placeholders = new Map<string, string[]>();
  const path: string[] = [];
  let namespace = '', bytes = 0, author: string[] = [];
  let pending: { address: string; author: string; text: string } | undefined, rich: SpreadsheetRichText | undefined;
  await readOfficeXml(archive, part, budget, {
    open(tag) {
      budget.add('objects');
      if (!path.length) {
        if (!isSpreadsheetNamespace(tag.uri) || tag.local !== 'comments') {
          xlsxCorrupt('Worksheet comments part has an invalid root element.');
        }
        namespace = tag.uri;
      }
      const parent = path.at(-1), local = tag.uri === namespace ? tag.local : '';
      path.push(local);
      if (rich) rich.open(tag);
      else if (path.length === 3 && parent === 'authors' && local === 'author') author = [];
      else if (path.length === 3 && parent === 'commentList' && local === 'comment') {
        const address = commentAddress(attr(tag, 'ref')), index = xmlInteger(attr(tag, 'authorId') ?? '');
        if (addresses.has(address) || !(index >= 0 && index < authors.length)) {
          xlsxCorrupt('Worksheet note has a duplicate coordinate or invalid author index.');
        }
        addresses.add(address);
        const author = authors[index]!;
        const id = author.match(/tc=(\{[a-f0-9-]+\})/iu)?.[1]?.toLowerCase();
        const root = id && threads.get(id);
        if (id && root && !root.parentId) {
          const locations = placeholders.get(id);
          if (locations) locations.push(address);
          else placeholders.set(id, [address]);
        } else if (includes(address)) pending = { address, author, text: '' };
      } else if (pending && path.length === 4 && local === 'text') {
        rich = new SpreadsheetRichText(budget.maxTextChars, remaining(), LIMIT_MESSAGE);
      }
    },
    text(value) {
      if (rich) rich.text(value);
      else if (path.length === 3 && path[1] === 'authors' && path[2] === 'author') author.push(value);
    },
    close(tag) {
      if (rich && path.length > 4) rich.close(tag);
      else if (rich) {
        pending!.text = rich.finish().value;
        rich = undefined;
      } else if (pending && path.length === 3) {
        add(pending.address, { kind: 'note', text: pending.text, author: pending.author });
        pending = undefined;
      } else if (path.length === 3 && path[1] === 'authors' && path[2] === 'author') {
        const name = decodeSpreadsheetText(author.join(''));
        bytes += Buffer.byteLength(name);
        checkIndexSize(bytes);
        authors.push(name);
      }
      path.pop();
    },
  }, signal);
  return placeholders;
}

async function visitThreads(
  archive: XlsxZip, part: string, budget: WorkbookBudget, countObjects: boolean,
  visit: (tag: XlsxXmlTag) => ((text: string) => void) | undefined, signal?: AbortSignal,
) {
  let depth = 0;
  let pending: ((text: string) => void) | undefined, chunks: string[] | undefined, body = '';
  await readOfficeXml(archive, part, budget, {
    open(tag) {
      if (countObjects) budget.add('objects');
      if (++depth === 1 && (tag.uri !== THREAD_NAMESPACE || tag.local !== 'ThreadedComments')) {
        xlsxCorrupt('Worksheet threaded comments part has an invalid root element.');
      }
      if (tag.uri !== THREAD_NAMESPACE) return;
      if (depth === 2 && tag.local === 'threadedComment') {
        pending = visit(tag);
        body = '';
      } else if (pending && depth === 3 && tag.local === 'text') chunks = [];
    },
    text(value) { if (depth === 3) chunks?.push(value); },
    close() {
      if (depth === 3 && chunks) {
        body = decodeSpreadsheetText(chunks.join(''));
        chunks = undefined;
      } else if (depth === 2 && pending) {
        pending(body);
        pending = undefined;
      }
      depth--;
    },
  }, signal);
}

export async function readWorksheetComments(
  archive: XlsxZip, relationships: ReadonlyMap<string, XlsxRelationship>, persons: ReadonlyMap<string, string>,
  range: string | undefined, budget: WorkbookBudget, signal?: AbortSignal,
): Promise<Map<string, WorkbookComment[]>> {
  const notesPart = relatedPart(archive, relationships, 'comments');
  const threadPart = relatedPart(archive, relationships, THREAD_REL);
  const comments = new Map<string, WorkbookComment[]>(), threads = new Map<string, ThreadLocation>();
  const selected = range ? parseRange(range) : undefined;
  const includes = (address: string) => {
    if (!selected) return true;
    const { row, col } = parseAddress(address);
    return row >= selected.firstRow && row <= selected.lastRow && col >= selected.firstCol && col <= selected.lastCol;
  };
  let bytes = 0, indexBytes = 0;
  const remaining = () => budget.remaining('artifactBytes') - bytes;
  const add: AddComment = (address, comment) => {
    bytes += Buffer.byteLength(JSON.stringify(comment)) + 1;
    if (remaining() < 0) xlsxTooLarge(LIMIT_MESSAGE);
    const entries = comments.get(address);
    if (entries) entries.push(comment);
    else comments.set(address, [comment]);
  };

  if (threadPart) await visitThreads(archive, threadPart, budget, true, tag => {
    const id = attr(tag, 'id')?.toLowerCase(), parentId = attr(tag, 'parentId')?.toLowerCase(), ref = attr(tag, 'ref');
    if (!id || !attr(tag, 'personId') || threads.has(id)) xlsxCorrupt('Worksheet threaded comment has a missing or duplicate ID.');
    indexBytes += Buffer.byteLength(id) + Buffer.byteLength(parentId ?? '');
    checkIndexSize(indexBytes);
    threads.set(id, { address: ref === undefined ? undefined : commentAddress(ref), parentId });
    return undefined;
  }, signal);
  const placeholders = notesPart ? await readNotes(archive, notesPart, budget, threads, includes, add, remaining, signal)
    : new Map<string, string[]>();
  for (const [id, locations] of placeholders) placeholders.set(id, locations.filter(includes));
  const destinations = new Map<string, string[]>();
  for (const [id, { address, parentId }] of threads) {
    const rootId = parentId ?? id;
    const locations = placeholders.get(rootId);
    if (locations) {
      if (locations.length) destinations.set(id, locations);
    } else {
      const location = threads.get(rootId)?.address ?? address;
      if (!location) xlsxCorrupt('Worksheet threaded comment has no cell coordinate.');
      if (includes(location)) destinations.set(id, [location]);
    }
  }
  if (threadPart && destinations.size) {
    await visitThreads(archive, threadPart, budget, false, tag => {
      const id = attr(tag, 'id')!, personId = attr(tag, 'personId')!, parentId = attr(tag, 'parentId');
      const locations = destinations.get(id.toLowerCase());
      if (!locations) return undefined;
      const createdAt = attr(tag, 'dT'), done = attr(tag, 'done');
      return text => {
        const comment = { kind: 'threaded', id, personId, parentId, createdAt, author: persons.get(personId.toLowerCase()),
          resolved: done === undefined ? undefined : done === '1' || done === 'true', text } as const;
        for (const address of locations) add(address, comment);
      };
    }, signal);
    for (const records of comments.values()) {
      records.sort((a, b) => Number(a.kind === 'threaded' && Boolean(a.parentId)) - Number(b.kind === 'threaded' && Boolean(b.parentId)));
    }
  }
  return comments;
}
