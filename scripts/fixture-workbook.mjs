import { officePackage, officeRelationships, relationships, xmlText } from './fixture-ooxml.mjs';

const spreadsheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const spreadsheetType = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
const workbookPart = 'xl/workbook.xml';
const stylesPart = 'xl/styles.xml';

function sheetCell(address, value, style) {
  const attributes = `r="${address}"${style ? ` s="${style}"` : ''}`;
  if (value === undefined) return style ? `<c ${attributes}/>` : '';
  if (typeof value === 'number') return `<c ${attributes} t="n"><v>${value}</v></c>`;
  if (typeof value === 'boolean') return `<c ${attributes} t="b"><v>${Number(value)}</v></c>`;
  if (typeof value === 'string') return `<c ${attributes} t="inlineStr"><is><t xml:space="preserve">${xmlText(value)}</t></is></c>`;
  const cached = 'cache' in value ? `<v>${xmlText(value.cache)}</v>` : '';
  return `<c ${attributes}><f>${xmlText(value.formula)}</f>${cached}</c>`;
}

function sheetXml(sheet) {
  const columnXml = sheet.columns?.map(({ min, max, width = 24, hidden = false }) =>
    `<col min="${min}" max="${max}" width="${width}" customWidth="1"${hidden ? ' hidden="1"' : ''}/>`).join('');
  const rows = Array.from(sheet.rows, (row, index) => {
    const { number = index + 1, height, hidden, cells, styles } = row;
    const attributes = `r="${number}"${height ? ` ht="${height}" customHeight="1"` : ''}${hidden ? ' hidden="1"' : ''}`;
    return `<row ${attributes}>${Array.from(cells, (value, column) =>
      sheetCell(`${String.fromCharCode(65 + column)}${number}`, value, styles?.[column])).join('')}</row>`;
  }).join('');
  return `<worksheet xmlns="${spreadsheet}"><sheetViews><sheetView workbookViewId="0"/></sheetViews>`
    + `<sheetFormatPr baseColWidth="8" defaultRowHeight="15"${sheet.zeroHeight ? ' zeroHeight="1"' : ''}/>`
    + `${columnXml ? `<cols>${columnXml}</cols>` : ''}<sheetData>${rows}</sheetData>`
    + (sheet.merges?.length ? `<mergeCells count="${sheet.merges.length}">${sheet.merges.map(range => `<mergeCell ref="${range}"/>`).join('')}</mergeCells>` : '')
    + '<pageMargins left="0.75" right="0.75" top="1" bottom="1" header="0.5" footer="0.5"/></worksheet>';
}

function stylesXml({ fonts = [], fills = [], borders = [], formats = [] } = {}) {
  const list = (tag, elements) => `<${tag} count="${elements.length}">${elements.join('')}</${tag}>`;
  const fontXml = [{}, ...fonts].map(({ name = 'Calibri', size = 11, bold = false, color = '000000' }) =>
    `<font><name val="${xmlText(name)}"/>${bold ? '<b/>' : ''}<color rgb="FF${color}"/><sz val="${size}"/></font>`);
  const fillXml = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>',
    ...fills.map(color => `<fill><patternFill patternType="solid"><fgColor rgb="FF${color}"/><bgColor indexed="64"/></patternFill></fill>`)];
  const borderXml = [undefined, ...borders].map(style => `<border>${['left', 'right', 'top', 'bottom'].map(side => style
    ? `<${side} style="${style}"><color rgb="FF000000"/></${side}>` : `<${side}/>`).join('')}<diagonal/></border>`);
  const cellXfs = [{}, ...formats].map(({ font = 0, fill = 0, border = 0, numFmt = 0, align }) =>
    `<xf numFmtId="${numFmt}" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0"`
    + `${numFmt ? ' applyNumberFormat="1"' : ''}${align ? ` applyAlignment="1"><alignment ${align}/></xf>` : '/>'}`);
  return `<styleSheet xmlns="${spreadsheet}">${list('fonts', fontXml)}${list('fills', fillXml)}${list('borders', borderXml)}`
    + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    + `${list('cellXfs', cellXfs)}<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
}

export function fixtureWorkbook(sheets, styles) {
  const definitions = sheets.map(({ name, state }, index) =>
    `<sheet name="${xmlText(name)}" sheetId="${index + 1}" state="${state ?? 'visible'}" r:id="rId${index + 1}"/>`).join('');
  const printAreas = sheets.flatMap(({ name, printArea }, index) => printArea ? [
    `<definedName name="_xlnm.Print_Area" localSheetId="${index}">${xmlText(`'${name.replaceAll("'", "''")}'!${printArea}`)}</definedName>`,
  ] : []).join('');
  const parts = {
    [workbookPart]: `<workbook xmlns="${spreadsheet}" xmlns:r="${officeRelationships}"><bookViews><workbookView/></bookViews>`
      + `<sheets>${definitions}</sheets>${printAreas ? `<definedNames>${printAreas}</definedNames>` : ''}</workbook>`,
    [stylesPart]: stylesXml(styles),
  };
  const overrides = { [workbookPart]: `${spreadsheetType}.sheet.main+xml`, [stylesPart]: `${spreadsheetType}.styles+xml` };
  const relations = sheets.map((sheet, index) => {
    const target = `worksheets/sheet${index + 1}.xml`, part = `xl/${target}`;
    parts[part] = sheetXml(sheet);
    overrides[part] = `${spreadsheetType}.worksheet+xml`;
    return [`rId${index + 1}`, 'worksheet', target];
  });
  parts['xl/_rels/workbook.xml.rels'] = relationships([...relations, [`rId${sheets.length + 1}`, 'styles', 'styles.xml']]);
  return officePackage(workbookPart, parts, overrides);
}
