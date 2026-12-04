import { applyThemeColorTint } from './font-theme.js';
import { DocumentError } from './errors.js';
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

const THEME_INDEX_SLOTS = [
  'lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink',
] as const;

const THEME_NAMESPACES = new Set([
  'http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main',
]);

const INDEXED_COLORS: readonly string[] = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
  '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
  '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
  '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
];

interface FillColor { rgb?: string; theme?: string; tint?: string; indexed?: string }
function rgbHex(value: string | undefined) {
  const clean = value?.trim().toUpperCase();
  return clean && /^(?:[0-9A-F]{6}|[0-9A-F]{8})$/u.test(clean) ? clean.slice(-6) : undefined;
}

function resolveSpreadsheetColor(color: FillColor, indexedColors: readonly (string | undefined)[], themeColors?: ReadonlyMap<string, string>) {
  let hex: string | undefined;
  if (color.rgb !== undefined) {
    hex = rgbHex(color.rgb);
  } else if (color.theme !== undefined) {
    const slot = THEME_INDEX_SLOTS[xmlInteger(color.theme)];
    if (slot) hex = themeColors?.get(slot);
  } else if (color.indexed !== undefined) {
    hex = indexedColors[xmlInteger(color.indexed)];
  }
  const tint = color.tint === undefined ? undefined : Number(color.tint);
  return hex ? applyThemeColorTint(hex, tint) : undefined;
}

interface StyleEntry {
  format?: number;
  parent?: number;
  applyFormat: boolean;
  font?: number;
  applyFont: boolean;
  fill?: number;
  applyFill: boolean;
}

export interface WorkbookStyles {
  numberFormats: string[];
  fontNames: (string | undefined)[];
  fillColors: (string | undefined)[];
}

function styleId(value: string | undefined): number {
  const id = xmlInteger(value ?? '');
  return id >= 0 && id <= 0xffffffff ? id : xlsxCorrupt('Workbook has an invalid style or number format identifier.');
}

export async function readWorkbookStyles(
  archive: XlsxZip,
  part: string | undefined,
  budget: WorkbookBudget,
  signal?: AbortSignal,
  themeColors?: ReadonlyMap<string, string>,
): Promise<WorkbookStyles> {
  if (!part) return { numberFormats: [], fontNames: [], fillColors: [] };
  const formats = new Map<number, string>();
  const fonts: (string | undefined)[] = [];
  const fills: (FillColor | undefined)[] = [];
  const indexedColors: (string | undefined)[] = [];
  const parentFormats: number[] = [];
  const parentFonts: (number | undefined)[] = [];
  const parentFills: (number | undefined)[] = [];
  const cellStyles: StyleEntry[] = [];
  const path: string[] = [];
  let inFont = false;
  let currentFontName: string | undefined;
  let inFill = false;
  let solidFill = false;
  let currentFillColor: FillColor | undefined;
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
      } else if (path.length === 3 && parent === 'fills' && name === 'fill') {
        inFill = true;
        solidFill = false;
        currentFillColor = undefined;
      } else if (path.length === 4 && inFill && name === 'patternFill') {
        solidFill = attr(tag, 'patternType') === 'solid';
      } else if (path.length === 5 && inFill && solidFill && parent === 'patternFill' && name === 'fgColor') {
        currentFillColor = { rgb: attr(tag, 'rgb'), theme: attr(tag, 'theme'), tint: attr(tag, 'tint'), indexed: attr(tag, 'indexed') };
      } else if (path.length === 4 && path[1] === 'colors' && parent === 'indexedColors' && name === 'rgbColor') {
        indexedColors.push(rgbHex(attr(tag, 'rgb')));
      } else if (path.length === 3 && parent === 'numFmts' && name === 'numFmt') {
        const id = styleId(attr(tag, 'numFmtId'));
        const code = attr(tag, 'formatCode');
        if (code === undefined || formats.has(id)) xlsxCorrupt('Workbook has an incomplete or duplicate number format.');
        formats.set(id, decodeSpreadsheetText(code));
      } else if (path.length === 3 && name === 'xf' && (parent === 'cellXfs' || parent === 'cellStyleXfs')) {
        const formatId = attr(tag, 'numFmtId'), parentId = attr(tag, 'xfId'), fontId = attr(tag, 'fontId'), fillId = attr(tag, 'fillId');
        const format = formatId === undefined ? undefined : styleId(formatId);
        const font = fontId === undefined ? undefined : styleId(fontId);
        const fill = fillId === undefined ? undefined : styleId(fillId);
        if (parent === 'cellStyleXfs') {
          parentFormats.push(format ?? 0);
          parentFonts.push(font);
          parentFills.push(fill);
        } else {
          cellStyles.push({
            format,
            parent: parentId === undefined ? undefined : styleId(parentId),
            applyFormat: !['0', 'false'].includes(attr(tag, 'applyNumberFormat') ?? ''),
            font,
            applyFont: !['0', 'false'].includes(attr(tag, 'applyFont') ?? ''),
            fill,
            applyFill: !['0', 'false'].includes(attr(tag, 'applyFill') ?? ''),
          });
        }
      }
    },
    close() {
      if (path.length === 3 && inFont) {
        fonts.push(currentFontName);
        inFont = false;
        currentFontName = undefined;
      } else if (path.length === 3 && inFill) {
        fills.push(currentFillColor);
        inFill = false;
        solidFill = false;
        currentFillColor = undefined;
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
  const fillColors = cellStyles.map(style => {
    const baseFill = style.parent === undefined ? undefined : parentFills[style.parent];
    const id = style.applyFill ? style.fill ?? baseFill : baseFill ?? style.fill;
    const color = id === undefined ? undefined : fills[id];
    return color ? resolveSpreadsheetColor(color, indexedColors.length ? indexedColors : INDEXED_COLORS, themeColors) : undefined;
  });
  return { numberFormats, fontNames, fillColors };
}

export async function readWorkbookThemeColors(
  archive: XlsxZip,
  part: string | undefined,
  budget: WorkbookBudget,
  signal?: AbortSignal,
): Promise<ReadonlyMap<string, string>> {
  const colors = new Map<string, string>();
  if (!part) return colors;
  const slots = new Set<string>(THEME_INDEX_SLOTS);
  const path: string[] = [];
  const seen = new Set<string>();
  let schemeCount = 0;
  try {
    await readOfficeXml(archive, part, budget, {
      open(tag) {
        budget.add('objects');
        path.push(THEME_NAMESPACES.has(tag.uri) ? tag.local : '');
        if (path[0] !== 'theme' || path[1] !== 'themeElements' || path[2] !== 'clrScheme') return;
        if (path.length === 3) schemeCount++;
        const slot = path[3];
        if (!slot || !slots.has(slot)) return;
        if (path.length === 4 && seen.has(slot)) colors.delete(slot);
        if (path.length === 5 && !seen.has(slot)) {
          const hex = path[4] === 'srgbClr' ? attr(tag, 'val') : path[4] === 'sysClr' ? attr(tag, 'lastClr') : undefined;
          if (hex && /^[0-9a-fA-F]{6}$/u.test(hex)) colors.set(slot, hex.toUpperCase());
        }
      },
      close() {
        if (path.length === 4 && path[2] === 'clrScheme') seen.add(path[3]!);
        path.pop();
      },
    }, signal);
  } catch (error) {
    if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
    return new Map();
  }
  return schemeCount === 1 ? colors : new Map();
}

export async function readNumberFormats(archive: XlsxZip, part: string | undefined, budget: WorkbookBudget, signal?: AbortSignal): Promise<string[]> {
  return (await readWorkbookStyles(archive, part, budget, signal)).numberFormats;
}
