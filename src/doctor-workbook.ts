import { writeFile } from 'node:fs/promises';
import { strToU8, zipSync } from 'fflate';

export async function writeDoctorWorkbook(path: string) {
  const sheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const pkg = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
  const xml = {
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${mime}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${mime}.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${mime}.styles+xml"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${pkg}"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<workbook xmlns="${sheet}" xmlns:r="${rel}"><sheets><sheet name="Data 数据" sheetId="1" r:id="r1"/></sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">'Data 数据'!$A$1:$B$3</definedName></definedNames></workbook>`,
    'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${pkg}"><Relationship Id="r1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="r2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`,
    'xl/styles.xml': `<styleSheet xmlns="${sheet}"><fonts count="2"><font/><font><b/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf fontId="1" applyFont="1"/></cellXfs></styleSheet>`,
    'xl/worksheets/sheet1.xml': `<worksheet xmlns="${sheet}"><dimension ref="A1:B3"/><cols><col min="1" max="2" width="24" customWidth="1"/></cols><sheetData>
      <row r="1"><c r="A1" s="1" t="inlineStr"><is><t>Document IO</t></is></c><c r="B1" t="inlineStr"><is><t>Saved values</t></is></c></row>
      <row r="2"><c r="A2" t="inlineStr"><is><t>Amount</t></is></c><c r="B2"><v>123</v></c></row>
      <row r="3"><c r="A3" t="inlineStr"><is><t>Formula</t></is></c><c r="B3"><f>B2*2</f><v>246</v></c></row>
    </sheetData></worksheet>`,
  };
  const entries = Object.fromEntries(Object.entries(xml).map(([name, value]) => [name, strToU8(value)]));
  await writeFile(path, zipSync(entries));
}
