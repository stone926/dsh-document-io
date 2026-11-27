import { xlsxCorrupt } from './xlsx-budget.js';
import type { WorkbookBudget } from './xlsx-budget.js';
import { unknownExcelFormat } from './xlsx-cell-date.js';
import { xmlInteger } from './xlsx-cell.js';
import { readOfficeXml } from './xlsx-opc.js';
import { attr, decodeSpreadsheetText, isSpreadsheetNamespace } from './xlsx-xml.js';
import type { XlsxZip } from './xlsx-zip.js';

const BUILTIN_FORMATS = new Map<number, string>([
  ...['General', '0', '0.00', '#,##0', '#,##0.00', '"$"#,##0_);("$"#,##0)',
    '"$"#,##0_);[Red]("$"#,##0)', '"$"#,##0.00_);("$"#,##0.00)', '"$"#,##0.00_);[Red]("$"#,##0.00)',
    '0%', '0.00%', '0.00E+00', '# ?/?', '# ??/??', 'mm-dd-yy', 'd-mmm-yy', 'd-mmm', 'mmm-yy',
    'h:mm AM/PM', 'h:mm:ss AM/PM', 'h:mm', 'h:mm:ss', 'm/d/yy h:mm'].map((format, id): [number, string] => [id, format]),
  [37, '#,##0_);(#,##0)'], [38, '#,##0_);[Red](#,##0)'], [39, '#,##0.00_);(#,##0.00)'], [40, '#,##0.00_);[Red](#,##0.00)'],
  [41, String.raw`_(* #,##0_);_(* \(#,##0\);_(* "-"_);_(@_)`], [42, String.raw`_("$"* #,##0_);_("$"* \(#,##0\);_("$"* "-"_);_(@_)`],
  [43, String.raw`_(* #,##0.00_);_(* \(#,##0.00\);_(* "-"??_);_(@_)`], [44, String.raw`_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)`],
  [45, 'mm:ss'], [46, '[h]:mm:ss'], [47, 'mmss.0'], [48, '##0.0E+0'], [49, '@'],
]);

interface StyleFormat { format?: number; parent?: number; apply: boolean }

function styleId(value: string | undefined): number {
  const id = xmlInteger(value ?? '');
  return id >= 0 && id <= 0xffffffff ? id : xlsxCorrupt('Workbook has an invalid style or number format identifier.');
}

export async function readNumberFormats(archive: XlsxZip, part: string | undefined, budget: WorkbookBudget, signal?: AbortSignal): Promise<string[]> {
  if (!part) return [];
  const formats = new Map<number, string>(), parentFormats: number[] = [], cellFormats: StyleFormat[] = [];
  const path: string[] = [];
  await readOfficeXml(archive, part, budget, {
    open(tag) {
      budget.add('objects');
      const name = isSpreadsheetNamespace(tag.uri) ? tag.local : '';
      const parent = path.at(-1);
      path.push(name);
      if (path.length === 1 && name !== 'styleSheet') xlsxCorrupt('Workbook styles part has an invalid root element.');
      if (path.length !== 3) return;
      if (parent === 'numFmts' && name === 'numFmt') {
        const id = styleId(attr(tag, 'numFmtId'));
        const code = attr(tag, 'formatCode');
        if (code === undefined || formats.has(id)) xlsxCorrupt('Workbook has an incomplete or duplicate number format.');
        formats.set(id, decodeSpreadsheetText(code));
      } else if (name === 'xf' && (parent === 'cellXfs' || parent === 'cellStyleXfs')) {
        const formatId = attr(tag, 'numFmtId'), parentId = attr(tag, 'xfId');
        const format = formatId === undefined ? undefined : styleId(formatId);
        if (parent === 'cellStyleXfs') parentFormats.push(format ?? 0);
        else cellFormats.push({ format, parent: parentId === undefined ? undefined : styleId(parentId),
          apply: !['0', 'false'].includes(attr(tag, 'applyNumberFormat') ?? '') });
      }
    },
    close() { path.pop(); },
  }, signal);
  return cellFormats.map(style => {
    const baseFormat = style.parent === undefined ? undefined : parentFormats[style.parent];
    const id = (style.apply ? style.format ?? baseFormat : baseFormat ?? style.format) ?? 0;
    return formats.get(id) ?? BUILTIN_FORMATS.get(id) ?? unknownExcelFormat(id);
  });
}
