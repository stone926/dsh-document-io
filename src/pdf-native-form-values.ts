import { PDFArray, PDFDict, PDFName, type PDFObject } from './pdf-native-declaration-library.js';
import { cleanPdfLabel as clean, pdfInteger, pdfName, readPdfActualText, resolveObject } from './pdf-native-declaration-objects.js';
import type { PdfAnnotation } from './pdf-structure.js';

type Selection = Pick<PdfAnnotation, 'value' | 'exportValue' | 'displayValue'>;

function option(item: PDFObject | undefined) {
  if (!(item instanceof PDFArray)) {
    const value = readPdfActualText(item);
    return { value, label: value };
  }
  if (item.size() !== 2) return {};
  return { value: readPdfActualText(item.lookup(0)), label: readPdfActualText(item.lookup(1)) };
}

export class PdfFormValues {
  // Sibling widgets share the field's value and option table.
  private readonly cache = new WeakMap<PDFDict, { type: string; flags: number; raw: PDFObject; result: Selection }>();

  constructor(private readonly visit: () => void, private readonly checkBytes: (bytes: number) => void) {}

  read(field: PDFDict, widget: PDFDict, type: string, flags: number, raw: PDFObject | undefined): Selection {
    if (type === 'Tx' && (flags & 1 << 13)) return { value: '[password]' };
    if (type === 'Btn') raw ??= resolveObject(widget, 'AS');
    if (!raw) return {};
    const saved = this.cache.get(field);
    if (saved && saved.raw === raw && saved.type === type && saved.flags === flags) return saved.result;
    const result = type === 'Btn' ? this.button(field, raw, flags)
      : type === 'Ch' ? this.choice(field, raw) : { value: clean(readPdfActualText(raw)) };
    this.cache.set(field, { type, flags, raw, result });
    return result;
  }

  private button(field: PDFDict, raw: PDFObject, flags: number): Selection {
    const state = clean(pdfName(raw) ?? readPdfActualText(raw));
    if (!state) return {};
    if (state === 'Off') return { value: '[ ]' };
    const value = flags & 1 << 15 ? state : '[x] ' + state;
    const options = resolveObject(field, 'Opt');
    if (!(options instanceof PDFArray) || !(raw instanceof PDFName)) return { value };
    const kids = resolveObject(field, 'Kids');
    const count = kids instanceof PDFArray ? kids.size() : 1;
    if (count !== options.size()) return { value };
    // /V names an appearance. Locate that state in the widget's normal
    // appearances, or verify its /AS when the appearance dictionary is absent.
    let exportValue: string | undefined;
    for (let i = 0; i < count; i++) {
      this.visit();
      const widget = kids instanceof PDFArray ? kids.lookup(i) : field;
      if (!(widget instanceof PDFDict)) return { value };
      const appearance = resolveObject(widget, 'AP');
      const normal = appearance instanceof PDFDict && resolveObject(appearance, 'N');
      const matches = normal instanceof PDFDict ? normal.has(raw)
        : !appearance && resolveObject(widget, 'AS') === raw;
      if (!matches) continue;
      const label = clean(readPdfActualText(options.lookup(i)));
      if (!label || exportValue !== undefined && exportValue !== label) return { value };
      exportValue = label;
    }
    return exportValue && exportValue !== state ? { value, exportValue } : { value };
  }

  private choice(field: PDFDict, raw: PDFObject): Selection {
    const values: string[] = [];
    let bytes = 0;
    const count = raw instanceof PDFArray ? raw.size() : 1;
    for (let i = 0; i < count; i++) {
      this.visit();
      const value = readPdfActualText(raw instanceof PDFArray ? raw.lookup(i) : raw);
      if (value === undefined) continue;
      bytes += Buffer.byteLength(value) + (i ? 2 : 0);
      this.checkBytes(bytes);
      values.push(value);
    }
    if (!values.length) return {};
    const value = values.map(clean).join(', ');
    const options = resolveObject(field, 'Opt');
    if (!(options instanceof PDFArray) || values.length !== count) return { value };
    const indices = resolveObject(field, 'I');
    const labels = indices instanceof PDFArray && indices.size() === count
      ? this.indexed(options, indices, values) : undefined;
    const names = labels ?? this.unique(options, values);
    let size = 0;
    for (const name of names) {
      size += Buffer.byteLength(name) + 2;
      this.checkBytes(size);
    }
    const displayValue = names.map(clean).join(', ');
    return displayValue && displayValue !== value ? { value, displayValue } : { value };
  }

  private indexed(options: PDFArray, indices: PDFArray, values: string[]) {
    const result: string[] = [];
    let previous = -1, bytes = 0;
    for (const [i, selected] of values.entries()) {
      this.visit();
      const index = pdfInteger(indices.lookup(i));
      if (index === undefined || index <= previous || index >= options.size()) return;
      previous = index;
      const { value, label } = option(options.lookup(index));
      if (value !== selected || !label) return;
      bytes += Buffer.byteLength(label);
      this.checkBytes(bytes);
      result.push(label);
    }
    return result;
  }

  private unique(options: PDFArray, values: string[]) {
    const wanted = new Set(values);
    const labels = new Map<string, string | undefined>();
    let bytes = 0;
    for (let i = 0; i < options.size(); i++) {
      this.visit();
      const { value, label } = option(options.lookup(i));
      if (value === undefined || !wanted.has(value)) continue;
      if (!labels.has(value)) {
        if (label) bytes += Buffer.byteLength(label);
        this.checkBytes(bytes);
        labels.set(value, label);
      } else if (labels.get(value) !== label) labels.set(value, undefined);
    }
    return values.map(value => labels.get(value) || value);
  }
}
