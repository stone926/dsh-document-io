import { aborted, DocumentError } from '../errors.js';
import type { Selection, WorkbookIR, WorksheetIR } from '../grid-types.js';
import type { ResourceRegistry } from '../resource-registry.js';
import type { ResourceState } from '../resource-types.js';

export interface WorkbookEvidence {
  metadata: string;
  sheets: string[];
  selection?: Selection;
  text?: true;
}

export type SharedSheetFiles = WeakMap<WorksheetIR, { name: string; size: number }>;
type WorkbookStorage = Pick<ResourceRegistry, 'bytes' | 'maxBytes' | 'putBytes'>;

function storageLimit(): never {
  throw new DocumentError('DOCUMENT_TOO_LARGE', 'Resource artifact exceeds its budget.');
}

export async function storeWorkbookEvidence(registry: WorkbookStorage, state: ResourceState, book: WorkbookIR,
  signal?: AbortSignal, shared?: SharedSheetFiles): Promise<WorkbookEvidence> {
  const header = Buffer.from(JSON.stringify({ ...book, sheets: [] }));
  const metadata = await registry.putBytes(state, header, 'json');
  let total = header.length + Math.max(0, book.sheets.length - 1);
  const sheets: string[] = [];
  for (const sheet of book.sheets) {
    aborted(signal);
    let file = shared?.get(sheet);
    if (!file) {
      const data = Buffer.from(JSON.stringify(sheet));
      if (total + data.length > registry.maxBytes) storageLimit();
      file = { name: await registry.putBytes(state, data, 'json'), size: data.length };
      shared?.set(sheet, file);
    }
    total += file.size;
    if (total > registry.maxBytes) storageLimit();
    sheets.push(file.name);
  }
  return { metadata, sheets };
}

function workbookReader(registry: Pick<WorkbookStorage, 'bytes'>, state: ResourceState,
  evidence: WorkbookEvidence, signal?: AbortSignal) {
  const load = async (name: string) => {
    aborted(signal);
    const bytes = await registry.bytes(state, name);
    aborted(signal);
    return bytes;
  };
  return {
    async metadata(): Promise<WorkbookIR> {
      const book = JSON.parse((await load(evidence.metadata)).toString('utf8')) as WorkbookIR;
      if (evidence.selection) book.selection = evidence.selection;
      return book;
    },
    async *worksheets() {
      for (const name of evidence.sheets) yield await load(name);
    },
  };
}

export async function readWorkbookEvidence(registry: Pick<WorkbookStorage, 'bytes'>, state: ResourceState,
  evidence: WorkbookEvidence, signal?: AbortSignal): Promise<WorkbookIR> {
  const reader = workbookReader(registry, state, evidence, signal);
  const book = await reader.metadata();
  for await (const bytes of reader.worksheets()) book.sheets.push(JSON.parse(bytes.toString('utf8')) as WorksheetIR);
  return book;
}

export async function exportWorkbookEvidence(registry: Pick<WorkbookStorage, 'bytes'>, state: ResourceState,
  evidence: WorkbookEvidence, signal?: AbortSignal): Promise<Buffer> {
  const reader = workbookReader(registry, state, evidence, signal);
  const metadata = await reader.metadata();
  const comma = Buffer.from(',');
  const parts: Buffer[] = [Buffer.from('{')];
  for (const [key, value] of Object.entries(metadata)) {
    if (parts.length > 1) parts.push(comma);
    const member = `${JSON.stringify(key)}:`;
    if (key !== 'sheets') {
      parts.push(Buffer.from(member + JSON.stringify(value)));
      continue;
    }
    parts.push(Buffer.from(`${member}[`));
    let first = true;
    for await (const sheet of reader.worksheets()) {
      if (!first) parts.push(comma);
      parts.push(sheet);
      first = false;
    }
    parts.push(Buffer.from(']'));
  }
  parts.push(Buffer.from('}'));
  return Buffer.concat(parts);
}
