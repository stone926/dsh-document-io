import { mkdir, writeFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { pdfDocumentBytes } from '../test/pdf-native-fixture.js';
import { officePackage, officeRelationships, relationships, xmlText } from './fixture-ooxml.mjs';
import { fixturePresentation } from './fixture-presentation.mjs';
import { fixtureWorkbook } from './fixture-workbook.mjs';

const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const wordType = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const paragraph = (text, heading = false) => `<w:p>${heading ? '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>' : ''}<w:r><w:t>${xmlText(text)}</w:t></w:r></w:p>`;

function wordFixture() {
  const main = 'word/document.xml';
  const grid = `<w:tbl><w:tblPr><w:tblW w:w="7200" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3600"/>'.repeat(2)}</w:tblGrid>`
    + `<w:tr><w:tc><w:tcPr><w:tcW w:w="7200" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr>${paragraph('A')}${paragraph('B')}</w:tc></w:tr>`
    + `<w:tr>${['C', 'D'].map(value => `<w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/></w:tcPr>${paragraph(value)}</w:tc>`).join('')}</w:tr></w:tbl>`;
  return officePackage(main, {
    [main]: `<w:document xmlns:w="${word}" xmlns:r="${officeRelationships}"><w:body>`
      + `${paragraph('Fixture heading', true)}${paragraph('Fixture paragraph </content> [Page 99]')}${grid}`
      + '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
    'word/styles.xml': `<w:styles xmlns:w="${word}"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>`
      + '<w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="36"/></w:rPr></w:style></w:styles>',
    'word/_rels/document.xml.rels': relationships([['rId1', 'styles', 'styles.xml']]),
  }, { [main]: `${wordType}.document.main+xml`, 'word/styles.xml': `${wordType}.styles+xml` });
}

function workbookFixture() {
  return fixtureWorkbook([{
    name: '预算 Sheet', merges: ['A5:E5'], printArea: '$A$1:$E$5', columns: [{ min: 1, max: 5 }],
    rows: [
      { cells: ['Workbook fixture', 'Amount', 'Stored formula', 'Code', 'False'], styles: [1, 1, 1, 1, 1] },
      { cells: ['Equipment', 1000, { formula: 'B2*0.13', cache: 130 }, '00123', false], styles: [0, 2] },
      { cells: ['Services', 250, { formula: 'SUM(B2:B3)' }, { formula: '""', cache: '' }, 0] },
      { number: 5, cells: ['Merged workbook fixture'] },
    ],
  }, { name: 'Second page', printArea: '$A$1:$C$5', rows: [{ cells: ['Second visible workbook sheet'] }] },
  { name: 'Hidden helper', state: 'hidden', rows: [{ cells: ['Stored hidden helper'] }] }],
  { fonts: [{ bold: true, size: 12 }], fills: ['DDEBF7'], formats: [{ font: 1, fill: 2 }, { numFmt: 4 }] });
}

export async function generateFixtures(root) {
  const pages = [['Document integration page one'], ['Document integration page two']];
  const slides = [1, 2, 3].map(number => ({ title: `Slide ${number} ${number === 2 ? 'hidden' : 'visible'}`,
    body: `Body of source slide ${number}`, hidden: number === 2 }));
  const visible = [1, 2].map(number => ({ title: `Visible fixture slide ${number}`, body: `Visible content on source slide ${number}` }));
  const manifest = { generatedBy: 'dsh-document-io synthetic fixtures v2', fixtures: {
    pdf: { file: 'sample.pdf', marker: pages[0][0], pageCount: pages.length },
    docx: { file: 'sample.docx', marker: 'Fixture heading', pageCount: null },
    pptx: { file: 'sample.pptx', marker: slides[1].title, pageCount: slides.length, hiddenSlides: [2] },
    'pptx-visible': { file: 'sample-visible.pptx', marker: visible[0].title, pageCount: visible.length, hiddenSlides: [] },
    xlsx: { file: 'sample.xlsx', marker: 'Workbook fixture', sheet: '预算 Sheet', range: 'A1:E5',
      formula: 'C2=B2*0.13', cached: '130', missingCache: 'C3', hiddenSheets: ['Hidden helper'] },
  } };
  await mkdir(root, { recursive: true });
  await Promise.all([
    writeFile(join(root, 'sample.pdf'), pdfDocumentBytes(pages)),
    writeFile(join(root, 'sample.docx'), wordFixture()),
    writeFile(join(root, 'sample.pptx'), fixturePresentation(slides)),
    writeFile(join(root, 'sample-visible.pptx'), fixturePresentation(visible)),
    writeFile(join(root, 'sample.xlsx'), workbookFixture()),
  ]);
  await writeFile(join(root, 'fixture-manifest.json'), JSON.stringify(manifest, null, 2) + '\n');
  return manifest;
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const [root] = process.argv.slice(2);
  if (!root) throw new Error('Usage: node scripts/generate-fixtures.mjs <output-directory>');
  await generateFixtures(resolve(root));
  console.log('Synthetic PDF, DOCX, PPTX and XLSX fixtures generated.');
}
