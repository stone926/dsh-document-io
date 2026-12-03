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

interface StyleEntry {
  format?: number;
  parent?: number;
  applyFormat: boolean;
  font?: number;
  applyFont: boolean;
}

export interface WorkbookStyles {
  numberFormats: string[];
  fontNames: (string | undefined)[];
}

function styleId(value: string | undefined): number {
  const id = xmlInteger(value ?? '');
  return id >= 0 && id <= 0xffffffff ? id : xlsxCorrupt('Workbook has an invalid style or number format identifier.');
}

export async function readWorkbookStyles(archive: XlsxZip, part: string | undefined, budget: WorkbookBudget, signal?: AbortSignal): Promise<WorkbookStyles> {
  if (!part) return { numberFormats: [], fontNames: [] };
  const formats = new Map<number, string>();
  const fonts: (string | undefined)[] = [];
  const parentFormats: number[] = [];
  const parentFonts: (number | undefined)[] = [];
  const cellStyles: StyleEntry[] = [];
  const path: string[] = [];
  let inFont = false;
  let currentFontName: string | undefined;
  await readOfficeXml(archive, part, budget, {
    open(tag) {
      budget.add('objects');
      const name = isSpreadsheetNamespace(tag.uri) ? tag.local : '';
      const parent = path.at(-1);
      path.push(name);
      if (path.length === 1 && name !== 'styleSheet') xlsxCorrupt('Workbook styles part has an invalid root element.');
      if (path.length === 3 && parent === 'fonts' && name === 'font') {
        inFont = true;
        currentFontName = undefined;
      } else if (path.length === 4 && inFont && name === 'name') {
        const val = attr(tag, 'val');
        if (val !== undefined) currentFontName = decodeSpreadsheetText(val);
      } else if (path.length === 3 && parent === 'numFmts' && name === 'numFmt') {
        const id = styleId(attr(tag, 'numFmtId'));
        const code = attr(tag, 'formatCode');
        if (code === undefined || formats.has(id)) xlsxCorrupt('Workbook has an incomplete or duplicate number format.');
        formats.set(id, decodeSpreadsheetText(code));
      } else if (path.length === 3 && name === 'xf' && (parent === 'cellXfs' || parent === 'cellStyleXfs')) {
        const formatId = attr(tag, 'numFmtId'), parentId = attr(tag, 'xfId'), fontId = attr(tag, 'fontId');
        const format = formatId === undefined ? undefined : styleId(formatId);
        const font = fontId === undefined ? undefined : styleId(fontId);
        if (parent === 'cellStyleXfs') {
          parentFormats.push(format ?? 0);
          parentFonts.push(font);
        } else {
          cellStyles.push({
            format,
            parent: parentId === undefined ? undefined : styleId(parentId),
            applyFormat: !['0', 'false'].includes(attr(tag, 'applyNumberFormat') ?? ''),
            font,
            applyFont: !['0', 'false'].includes(attr(tag, 'applyFont') ?? ''),
          });
        }
      }
    },
    close() {
      if (path.length === 3 && inFont) {
        fonts.push(currentFontName);
        inFont = false;
        currentFontName = undefined;
      }
      path.pop();
    },
  }, signal);
  const numberFormats = cellStyles.map(style => {
    const baseFormat = style.parent === undefined ? undefined : parentFormats[style.parent];
    const id = (style.applyFormat ? style.format ?? baseFormat : baseFormat ?? style.format) ?? 0;
    return formats.get(id) ?? BUILTIN_FORMATS.get(id) ?? unknownExcelFormat(id);
  });
  const fontNames = cellStyles.map(style => {
    const baseFont = style.parent === undefined ? undefined : parentFonts[style.parent];
    const id = (style.applyFont ? style.font ?? baseFont : baseFont ?? style.font);
    return id !== undefined && id >= 0 && id < fonts.length ? fonts[id] : undefined;
  });
  return { numberFormats, fontNames };
}

export async function readNumberFormats(archive: XlsxZip, part: string | undefined, budget: WorkbookBudget, signal?: AbortSignal): Promise<string[]> {
  return (await readWorkbookStyles(archive, part, budget, signal)).numberFormats;
}
