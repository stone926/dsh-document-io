import { PDFArray, PDFDict, PDFHexString, PDFName, PDFNumber, PDFRawStream, PDFRef, PDFString, type PDFObject } from './pdf-native-declaration-library.js';
import { pdfInteger, pdfName, preservePdfSourceFailure, readObject, readPdfActualText, resolveObject } from './pdf-native-declaration-objects.js';
import { PDF_COMMENTS, type PdfAnnotation, type PdfAttachment, type PdfStructure } from './pdf-structure.js';
import { pdfStructurePolicy, type PdfNativeConfig } from './pdf-native-policy.js';

function clean(text?: string) {
  return text?.replace(/[\u0000-\u001f\u007f-\u009f\u061c\u200e\u200f\u2028-\u202e\u2066-\u2069]+/gu, ' ').trim();
}

function text(value: PDFObject | undefined) {
  return clean(readPdfActualText(value));
}

function nameKey(value: PDFObject | undefined): string | undefined {
  if (value instanceof PDFName || value instanceof PDFString || value instanceof PDFHexString) {
    return Buffer.from(value.asBytes()).toString('hex');
  }
}

function rect(item: PDFDict) {
  const array = resolveObject(item, 'Rect');
  if (!(array instanceof PDFArray) || array.size() !== 4) return;
  const values = [0, 1, 2, 3].map(i => array.lookup(i)).filter(value => value instanceof PDFNumber).map(value => value.asNumber());
  if (values.length === 4 && values.every(Number.isFinite)) return values;
}

function refId(ref?: PDFObject) {
  return ref instanceof PDFRef ? ref.toString() : undefined;
}

const stopped = Symbol('pdf-structure-limit');

class CatalogReader {
  readonly result: PdfStructure = { bookmarks: [], annotations: [] };
  private readonly numbers = new Map<PDFDict, number>();
  private readonly destinations = new Map<string, PDFObject>();
  private readonly files = new Map<PDFDict, PdfAttachment>();
  private readonly fields = new Set<PDFDict>();
  private readonly limits;
  private visits = 0;
  private bytes = 0;

  constructor(private readonly catalog: PDFDict, private readonly pages: readonly { dictionary: PDFDict }[], config: PdfNativeConfig,
    private readonly attachments?: PDFRawStream[]) {
    this.limits = pdfStructurePolicy(config);
    pages.forEach(({ dictionary }, i) => this.numbers.set(dictionary, i + 1));
  }

  private visit(depth = 1) {
    if (++this.visits > this.limits.maxPdfStructureNodes || depth > this.limits.maxPdfStructureDepth) throw stopped;
  }

  private add<T extends object>(target: T[], item: T) {
    this.bytes += Buffer.byteLength(JSON.stringify(item)) + 1;
    if (this.bytes > this.limits.maxPdfStructureBytes) throw stopped;
    target.push(item);
  }

  private inspect(work: () => void) {
    try { work(); }
    catch (error) {
      preservePdfSourceFailure(error);
      this.result.incomplete = true;
      if (error === stopped) throw error;
    }
  }

  private attachment(spec: PDFObject | undefined, page?: number, fallback?: string) {
    if (!(spec instanceof PDFDict)) return;
    const known = this.files.get(spec);
    if (known) {
      if (page && !known.page) known.page = page;
      return;
    }
    const embedded = resolveObject(spec, 'EF');
    if (!(embedded instanceof PDFDict)) return;
    const stream = resolveObject(embedded, 'UF') ?? resolveObject(embedded, 'F');
    if (!(stream instanceof PDFRawStream)) return;
    const name = text(resolveObject(spec, 'UF')) || text(resolveObject(spec, 'F')) || fallback || 'attachment';
    const attachment = { name, page };
    if (!this.result.attachments) this.bytes += Buffer.byteLength(',"attachments":[]');
    this.bytes += 24; // A page reference can also follow a name-tree entry.
    this.add(this.result.attachments ??= [], attachment);
    this.files.set(spec, attachment);
    this.attachments?.push(stream);
  }

  private associated(owner: PDFDict, page?: number) {
    const files = resolveObject(owner, 'AF');
    if (!(files instanceof PDFArray)) return;
    for (let i = 0; i < files.size(); i++) {
      this.visit();
      this.attachment(files.lookup(i), page);
    }
  }

  private readNames(tree: 'Dests' | 'EmbeddedFiles') {
    const names = resolveObject(this.catalog, 'Names');
    if (!(names instanceof PDFDict)) return;
    const root = resolveObject(names, tree);
    const seen = new Set<PDFDict>();
    const pending = [{ node: root, depth: 1 }];
    while (pending.length) {
      const { node, depth } = pending.pop()!;
      if (!(node instanceof PDFDict)) continue;
      this.visit(depth);
      if (seen.has(node)) { this.result.incomplete = true; continue; }
      seen.add(node);
      const entries = resolveObject(node, 'Names');
      if (entries instanceof PDFArray) for (let i = 0; i + 1 < entries.size(); i += 2) {
        this.visit();
        const entry = entries.lookup(i + 1);
        if (tree === 'EmbeddedFiles') {
          this.attachment(entry, undefined, text(entries.lookup(i)));
          continue;
        }
        const key = nameKey(entries.lookup(i));
        if (key && entry && !this.destinations.has(key)) this.destinations.set(key, entry);
      }
      const kids = resolveObject(node, 'Kids');
      if (kids instanceof PDFArray) for (let i = kids.size() - 1; i >= 0; i--) {
        this.visit();
        pending.push({ node: kids.lookup(i), depth: depth + 1 });
      }
    }
  }

  private destination(dict: PDFDict) {
    let value = resolveObject(dict, 'Dest');
    if (!value) {
      const action = resolveObject(dict, 'A');
      if (!(action instanceof PDFDict) || pdfName(resolveObject(action, 'S')) !== 'GoTo') return;
      value = resolveObject(action, 'D');
    }
    const key = nameKey(value);
    if (key) {
      const legacy = resolveObject(this.catalog, 'Dests');
      const old = value instanceof PDFName && legacy instanceof PDFDict ? legacy.lookup(value) : undefined;
      value = old ?? this.destinations.get(key);
    }
    if (value instanceof PDFDict) value = resolveObject(value, 'D');
    if (!(value instanceof PDFArray) || !value.size()) return;
    const page = value.lookup(0);
    return page instanceof PDFDict ? this.numbers.get(page) : undefined;
  }

  private outlines() {
    const root = resolveObject(this.catalog, 'Outlines');
    if (!(root instanceof PDFDict)) return;
    const pending = [{ node: resolveObject(root, 'First'), depth: 1 }];
    const seen = new Set<PDFDict>();
    while (pending.length) {
      const { node, depth } = pending.pop()!;
      if (!(node instanceof PDFDict)) continue;
      this.visit(depth);
      if (seen.has(node)) { this.result.incomplete = true; continue; }
      seen.add(node);
      this.inspect(() => {
        const title = text(resolveObject(node, 'Title'));
        const page = this.destination(node);
        if (title) this.add(this.result.bookmarks, { title, depth, page });
      });
      pending.push({ node: resolveObject(node, 'Next'), depth }, { node: resolveObject(node, 'First'), depth: depth + 1 });
    }
  }

  private field(node: PDFDict, id: string | undefined, page?: number) {
    if (this.fields.has(node)) return;
    this.fields.add(node);
    const names: string[] = [];
    let type: string | undefined, flags: number | undefined, value: PDFObject | undefined;
    const parents = new Set<PDFDict>();
    for (let current: PDFObject | undefined = node; current instanceof PDFDict; current = resolveObject(current, 'Parent')) {
      if (parents.has(current)) { this.result.incomplete = true; return; }
      parents.add(current);
      this.visit(parents.size);
      const name = text(resolveObject(current, 'T'));
      if (name) names.push(name);
      type ??= pdfName(resolveObject(current, 'FT'));
      flags ??= pdfInteger(resolveObject(current, 'Ff'));
      value ??= resolveObject(current, 'V');
    }
    if (!type || !['Tx', 'Btn', 'Ch'].includes(type)) return;
    const bits = flags ?? 0;
    if (type === 'Btn' && (bits & 1 << 16)) return; // Push buttons carry actions, not a selection.
    const name = names.reverse().join('.') || text(resolveObject(node, 'TU'));
    if (!name) return;
    let current: string | undefined;
    if (type === 'Tx' && (bits & 1 << 13)) current = '[password]';
    else if (type === 'Btn') {
      const selected = clean(pdfName(value) ?? text(value) ?? pdfName(resolveObject(node, 'AS')));
      if (selected) current = selected === 'Off' ? '[ ]' : (bits & 1 << 15) ? selected : '[x] ' + selected;
    } else if (value instanceof PDFArray) {
      const values = [];
      for (let i = 0; i < value.size(); i++) {
        this.visit();
        const entry = text(value.lookup(i));
        if (entry !== undefined) values.push(entry);
      }
      current = values.join(', ');
    } else current = text(value);
    const owner = resolveObject(node, 'P');
    page ??= owner instanceof PDFDict ? this.numbers.get(owner) : undefined;
    this.add(this.result.annotations, { type: 'Widget', name, value: current, id, page, rect: rect(node) });
  }

  private annotation(item: PDFDict, id: string | undefined, page: number) {
    const type = pdfName(resolveObject(item, 'Subtype'));
    if (type === 'FileAttachment') return this.attachment(resolveObject(item, 'FS'), page);
    if (type === 'Widget') return this.field(item, id, page);
    if (type === 'Link') {
      const action = resolveObject(item, 'A');
      const uri = action instanceof PDFDict && pdfName(resolveObject(action, 'S')) === 'URI'
        ? text(resolveObject(action, 'URI')) : undefined;
      const destination = this.destination(item);
      if (uri || destination) this.add(this.result.annotations, {
        type, id, page, uri, destination, rect: rect(item), contents: text(resolveObject(item, 'Contents')),
      });
    } else if (type && PDF_COMMENTS.includes(type)) {
      const data: PdfAnnotation = { type, id, page, rect: rect(item), author: text(resolveObject(item, 'T')),
        contents: text(resolveObject(item, 'Contents')), modified: text(resolveObject(item, 'M')),
        replyTo: refId(readObject(item, 'IRT')) };
      this.add(this.result.annotations, data);
    }
  }

  private formFields() {
    const form = resolveObject(this.catalog, 'AcroForm');
    if (!(form instanceof PDFDict)) return;
    const seen = new Set<PDFDict>();
    const pending = [{ array: resolveObject(form, 'Fields'), depth: 1 }];
    while (pending.length) {
      const { array, depth } = pending.pop()!;
      if (!(array instanceof PDFArray)) continue;
      for (let i = 0; i < array.size(); i++) {
        this.visit(depth);
        const field = array.lookup(i);
        if (!(field instanceof PDFDict) || seen.has(field)) continue;
        seen.add(field);
        const kids = resolveObject(field, 'Kids');
        if (kids instanceof PDFArray && kids.size()) pending.push({ array: kids, depth: depth + 1 });
        else this.inspect(() => this.field(field, refId(array.get(i))));
      }
    }
  }

  read(): PdfStructure | undefined {
    this.bytes = Buffer.byteLength(JSON.stringify({ ...this.result, incomplete: true }));
    try {
      this.inspect(() => this.readNames('Dests'));
      this.inspect(() => this.readNames('EmbeddedFiles'));
      this.inspect(() => this.associated(this.catalog));
      this.inspect(() => this.outlines());
      for (const [number, page] of this.pages.entries()) {
        this.inspect(() => this.associated(page.dictionary, number + 1));
        const annotations = resolveObject(page.dictionary, 'Annots');
        if (!(annotations instanceof PDFArray)) continue;
        for (let i = 0; i < annotations.size(); i++) {
          this.visit();
          this.inspect(() => {
            const item = annotations.lookup(i);
            if (item instanceof PDFDict) this.annotation(item, refId(annotations.get(i)), number + 1);
          });
        }
      }
      this.inspect(() => this.formFields());
    } catch (error) {
      preservePdfSourceFailure(error);
      this.result.incomplete = true;
    }
    return this.result.bookmarks.length || this.result.annotations.length || this.result.attachments?.length || this.result.incomplete ? this.result : undefined;
  }
}

export function readPdfStructure(catalog: PDFDict, pages: readonly { dictionary: PDFDict }[], config: PdfNativeConfig,
  attachments?: PDFRawStream[]) {
  return new CatalogReader(catalog, pages, config, attachments).read();
}
