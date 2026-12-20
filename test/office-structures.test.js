import assert from 'node:assert/strict';
import { rm } from 'node:fs/promises';
import test from 'node:test';
import { strToU8, unzipSync, zipSync } from 'fflate';
import { Config, resolveConfig } from '../dist/config.js';
import { DocumentService } from '../dist/document-service.js';
import { planOutline } from '../dist/presentation/outline.js';
import { detectEmbeddedDocumentPayload, isStandaloneBiffChart } from '../dist/office/embedded-document-payload.js';
import { inspectStandaloneBiffChart } from '../dist/xlsx/legacy-xls.js';
import {
  createWorkbookFormulaResolver,
  ooxmlChartData,
  parseChartFormulaRange,
} from '../dist/office/ooxml-charts.js';
import { diagramCompanion, enrichOoxmlDiagramWithDrawing, ooxmlDiagramOutline } from '../dist/office/ooxml-diagrams.js';
import { extractStaticHtmlText } from '../dist/word/word-altchunk.js';
import { readXmlTree, XmlBudget } from '../dist/word/word-xml.js';
import { fixtureWorkbook } from '../scripts/fixture-workbook.mjs';
import { compoundFileWithStream } from './cfb-fixture.js';
import { memorySource } from './core-facts-fixtures.js';
import { docx } from './word-docx-fixture.js';
import { workspaceTemporary } from './workspace-temporary.js';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const P14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const DSP = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const SML = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

const PNG_1X1 = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC', 'base64');

async function parseXml(xml) {
  const failures = {
    corrupt: m => { throw new Error(m); },
    tooLarge: m => { throw new Error(m); },
  };
  return readXmlTree((async function* () { yield Buffer.from(xml, 'utf8'); })(), new XmlBudget(failures, 50_000, 64, 1_000_000));
}

function linesText(reading) {
  return reading.lines.map(l => l.text).join('\n');
}

function buildStandaloneBiff8ChartStream(title, seriesNames) {
  const recs = [];
  const pushRec = (id, body) => {
    const hdr = Buffer.alloc(4);
    hdr.writeUInt16LE(id, 0);
    hdr.writeUInt16LE(body.length, 2);
    recs.push(hdr, body);
  };
  const bof = Buffer.alloc(16, 0);
  bof.writeUInt16LE(0x0600, 0);
  bof.writeUInt16LE(0x0020, 2);
  pushRec(0x0809, bof);
  const cp = Buffer.alloc(2);
  cp.writeUInt16LE(1200, 0);
  pushRec(0x0042, cp);
  for (const label of [title, ...seriesNames]) {
    const textBytes = Buffer.from(label, 'utf16le');
    const body = Buffer.alloc(4 + textBytes.length);
    body.writeUInt16LE(0, 0);
    body.writeUInt8(label.length, 2);
    body.writeUInt8(0x01, 3);
    textBytes.copy(body, 4);
    pushRec(0x100d, body);
  }
  pushRec(0x000a, Buffer.alloc(0));
  return Buffer.concat(recs);
}

function buildCustomPptx({
  slides,
  sections = [],
  extraEntries = {},
  extraContentTypes = '',
}) {
  const entries = {
    '[Content_Types].xml': strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="mp4" ContentType="video/mp4"/>
  <Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  ${slides.map((_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('\n')}
  ${extraContentTypes}
</Types>`),
    '_rels/.rels': strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="${PKG}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`),
    'ppt/_rels/presentation.xml.rels': strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="${PKG}">
  ${slides.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`).join('\n')}
</Relationships>`),
    'ppt/presentation.xml': strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<p:presentation xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}">
  <p:sldIdLst>
    ${slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`).join('\n')}
  </p:sldIdLst>
  <p:sldSz cx="9144000" cy="6858000"/>
  ${sections.length ? `<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">
    <p14:sectionLst xmlns:p14="${P14}">
      ${sections.map((sec, sIdx) => `<p14:section name="${sec.name}" id="{SEC-${sIdx + 1}}"><p14:sldIdLst>${sec.slides.map(n => `<p14:sldId id="${255 + n}"/>`).join('')}</p14:sldIdLst></p14:section>`).join('\n')}
    </p14:sectionLst>
  </p:ext></p:extLst>` : ''}
</p:presentation>`),
  };

  slides.forEach((slide, i) => {
    const idx = i + 1;
    entries[`ppt/slides/slide${idx}.xml`] = strToU8(slide.xml);
    if (slide.rels) {
      entries[`ppt/slides/_rels/slide${idx}.xml.rels`] = strToU8(slide.rels);
    }
  });
  for (const [k, v] of Object.entries(extraEntries)) {
    entries[k] = typeof v === 'string' ? strToU8(v) : new Uint8Array(v);
  }
  return Buffer.from(zipSync(entries));
}

test('Uncached charts fall back to worksheet cells in Excel and embedded workbooks in PPTX', async t => {
  assert.deepEqual(parseChartFormulaRange("'Sales Q1'!$B$2:$B$4"), {
    sheet: 'Sales Q1',
    firstRow: 2,
    firstCol: 2,
    lastRow: 4,
    lastCol: 2,
  });

  const noCacheChartXml = `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}">
    <c:chart>
      <c:title><c:tx><c:rich><a:p><a:r><a:t>Programmatic Sales</a:t></a:r></a:p></c:rich></c:tx></c:title>
      <c:plotArea>
        <c:barChart>
          <c:barDir val="col"/>
          <c:ser>
            <c:tx><c:strRef><c:f>Data!$B$1</c:f></c:strRef></c:tx>
            <c:cat><c:strRef><c:f>Data!$A$2:$A$3</c:f></c:strRef></c:cat>
            <c:val><c:numRef><c:f>Data!$B$2:$B$3</c:f></c:numRef></c:val>
          </c:ser>
        </c:barChart>
      </c:plotArea>
    </c:chart>
  </c:chartSpace>`;

  // Unit check via resolver
  const root = await parseXml(noCacheChartXml);
  const resolver = createWorkbookFormulaResolver([{
    name: 'Data',
    cells: [
      { address: 'B1', value: 'Revenue' },
      { address: 'A2', value: 'Q1' },
      { address: 'A3', value: 'Q2' },
      { address: 'B2', value: 120 },
      { address: 'B3', value: 180 },
    ],
  }]);
  const parsedChart = ooxmlChartData(root, { resolveFormula: resolver });
  assert.equal(parsedChart?.valueSource, 'formula-fallback');
  assert.deepEqual(parsedChart?.columns, ['', 'Revenue']);
  assert.deepEqual(parsedChart?.rows, [['Q1', '120'], ['Q2', '180']]);

  const workspace = await workspaceTemporary('dsh-gap-chart-fallback-');
  const service = new DocumentService({}, { workspace });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });

  // 1) End-to-end PPTX embedded workbook fallback
  const embeddedBook = fixtureWorkbook([{
    name: 'Data',
    rows: [
      { cells: ['Quarter', 'Revenue'] },
      { cells: ['Q1', 210] },
      { cells: ['Q2', 340] },
    ],
  }]);
  const pptxBytes = buildCustomPptx({
    slides: [{
      xml: `<?xml version="1.0" encoding="UTF-8"?>
<p:sld xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
    <p:graphicFrame>
      <p:nvGraphicFramePr><p:cNvPr id="2" name="Chart 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
      <p:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="3000000"/></p:xfrm>
      <a:graphic><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" r:id="rIdChart"/></a:graphicData></a:graphic>
    </p:graphicFrame>
  </p:spTree></p:cSld>
</p:sld>`,
      rels: `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="${PKG}">
  <Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>`,
    }],
    extraEntries: {
      'ppt/charts/chart1.xml': noCacheChartXml,
      'ppt/charts/_rels/chart1.xml.rels': `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="${PKG}">
  <Relationship Id="rIdBook" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/chart-data.xlsx"/>
</Relationships>`,
      'ppt/embeddings/chart-data.xlsx': embeddedBook,
    },
    extraContentTypes: `<Override PartName="/ppt/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`,
  });

  const read = await service.readResource({ source: memorySource('chart-fallback.pptx', pptxBytes), format: 'pptx', limit: 200 });
  const text = linesText(read);
  assert.match(text, /Programmatic Sales/);
  assert.match(text, /from embedded workbook/);
  assert.match(text, /Q1/);
  assert.match(text, /210/);
  assert.match(text, /340/);

  // 2) End-to-end Excel worksheet cells fallback for uncached chart
  const xlFiles = unzipSync(new Uint8Array(embeddedBook));
  xlFiles['xl/worksheets/sheet1.xml'] = strToU8(
    Buffer.from(xlFiles['xl/worksheets/sheet1.xml']).toString('utf8')
      .replace('<worksheet ', `<worksheet xmlns:r="${R}" `)
      .replace('</worksheet>', '<drawing r:id="rIdDrw1"/></worksheet>'),
  );
  xlFiles['xl/worksheets/_rels/sheet1.xml.rels'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="${PKG}">
  <Relationship Id="rIdDrw1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>`);
  xlFiles['xl/drawings/drawing1.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:r="${R}" xmlns:c="${C}">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
      <xdr:xfrm/><a:graphic><a:graphicData uri="${C}"><c:chart r:id="rIdC1"/></a:graphicData></a:graphic>
    </xdr:graphicFrame><xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>`);
  xlFiles['xl/drawings/_rels/drawing1.xml.rels'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="${PKG}">
  <Relationship Id="rIdC1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>`);
  xlFiles['xl/charts/chart1.xml'] = strToU8(noCacheChartXml);
  xlFiles['[Content_Types].xml'] = strToU8(
    Buffer.from(xlFiles['[Content_Types].xml']).toString('utf8').replace(
      '</Types>',
      `<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
       <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>`,
    ),
  );
  const xlSource = memorySource('xl-chart-fallback.xlsx', Buffer.from(zipSync(xlFiles)));
  const xlRead = await service.readResource({ source: xlSource, format: 'xlsx', limit: 200 });
  const xlText = linesText(xlRead);
  assert.match(xlText, /Programmatic Sales/);
  assert.match(xlText, /from worksheet cells/);
  assert.match(xlText, /sheets\/1\/charts\/1/);
  assert.match(xlText, /A2="Q1" B2=210/);
  assert.doesNotMatch(xlText, /\| Q1 \| 210 \|/);
  const chart = await service.readResource({ source: xlSource, format: 'xlsx', resourceUri: xlRead.root + '/sheets/1/charts/1' });
  assert.match(linesText(chart), /\| Q1 \| 210 \|/);
  assert.match(linesText(chart), /\| Q2 \| 340 \|/);
});

test('Standalone BIFF8 chart stream extracts title and series labels instead of discarding them', async () => {
  const biffStream = buildStandaloneBiff8ChartStream('Quarterly Growth', ['North', 'South']);
  const cfbBytes = compoundFileWithStream('Workbook', biffStream);

  const fakeStream = {
    size: biffStream.length,
    read: (offset, len) => biffStream.subarray(offset, offset + len),
  };
  const summary = inspectStandaloneBiffChart(fakeStream);
  assert.equal(summary?.title, 'Quarterly Growth');
  assert.deepEqual(summary?.seriesLabels, ['North', 'South']);

  const detected = await detectEmbeddedDocumentPayload(cfbBytes, resolveConfig());
  assert.equal(isStandaloneBiffChart(detected), true);
  assert.equal(detected.chartTitle, 'Quarterly Growth');
  assert.deepEqual(detected.seriesLabels, ['North', 'South']);
});

test('SmartArt drawing*.xml fallback extracts text when data1.xml is empty and flags embedded node images', async () => {
  const emptyDataXml = `<dgm:dataModel xmlns:dgm="${DGM}" xmlns:a="${A}">
    <dgm:ptLst>
      <dgm:pt modelId="{doc}" type="doc"><dgm:prSet loTypeId="urn:microsoft.com/office/officeart/2005/8/layout/hProcess1"/></dgm:pt>
      <dgm:pt modelId="{p1}" type="node"/>
    </dgm:ptLst>
    <dgm:cxnLst/>
  </dgm:dataModel>`;
  const drawingXml = `<dsp:drawing xmlns:dsp="${DSP}" xmlns:a="${A}" xmlns:r="${R}">
    <dsp:spTree>
      <dsp:sp modelId="{p1}">
        <dsp:spPr><a:blipFill><a:blip r:embed="rIdImg1"/></a:blipFill></dsp:spPr>
        <dsp:txBody><a:p><a:r><a:t>CEO Alice</a:t></a:r></a:p></dsp:txBody>
      </dsp:sp>
      <dsp:sp modelId="{p2}">
        <dsp:txBody><a:p><a:r><a:t>CTO Bob</a:t></a:r></a:p></dsp:txBody>
      </dsp:sp>
    </dsp:spTree>
  </dsp:drawing>`;

  const base = ooxmlDiagramOutline(await parseXml(emptyDataXml));
  assert.equal(base.points.length, 0);
  const enriched = enrichOoxmlDiagramWithDrawing(base, await parseXml(drawingXml));
  assert.equal(enriched?.source, 'drawing-fallback');
  assert.equal(enriched?.embeddedImageCount, 1);
  assert.equal(enriched?.points.length, 2);
  assert.equal(enriched?.points[0]?.text, 'CEO Alice');
  assert.equal(enriched?.points[0]?.hasImage, true);
  assert.equal(enriched?.points[1]?.text, 'CTO Bob');
});

test('PPTX supports sections in outline/index, text & jump hyperlinks, media markers, and inferred connectors with edge labels', async t => {
  const pptxBytes = buildCustomPptx({
    sections: [
      { name: 'Introduction', slides: [1] },
      { name: 'Architecture Flow', slides: [2] },
    ],
    slides: [
      {
        xml: `<?xml version="1.0" encoding="UTF-8"?>
<p:sld xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}" xmlns:p14="${P14}">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
    <p:sp>
      <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="6000000" cy="600000"/></a:xfrm></p:spPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:t>Welcome Deck</a:t></a:r></a:p></p:txBody>
    </p:sp>
    <p:sp>
      <p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="0" y="800000"/><a:ext cx="6000000" cy="600000"/></a:xfrm></p:spPr>
      <p:txBody><a:bodyPr/><a:p>
        <a:r><a:rPr><a:hlinkClick r:id="rIdExt"/></a:rPr><a:t>Docs </a:t></a:r>
        <a:r><a:rPr><a:hlinkClick r:id="rIdExt"/></a:rPr><a:t>Portal</a:t></a:r>
        <a:r><a:t> and </a:t></a:r>
        <a:r><a:rPr><a:hlinkClick r:id="rIdJump" action="ppaction://hlinksldjump"/></a:rPr><a:t>Go Flow</a:t></a:r>
      </a:p></p:txBody>
    </p:sp>
    <p:pic>
      <p:nvPicPr>
        <p:cNvPr id="4" name="Video 1"/>
        <p:cNvPicPr/>
        <p:nvPr>
          <a:videoFile r:link="rIdVid"/>
          <p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"><p14:media r:embed="rIdMedia"/></p:ext></p:extLst>
        </p:nvPr>
      </p:nvPicPr>
      <p:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
      <p:spPr><a:xfrm><a:off x="0" y="1800000"/><a:ext cx="2000000" cy="1200000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
    </p:pic>
  </p:spTree></p:cSld>
</p:sld>`,
        rels: `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="${PKG}">
  <Relationship Id="rIdExt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/docs" TargetMode="External"/>
  <Relationship Id="rIdJump" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide2.xml"/>
  <Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/preview.png"/>
  <Relationship Id="rIdVid" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/video" Target="../media/demo.mp4"/>
  <Relationship Id="rIdMedia" Type="http://schemas.microsoft.com/office/2007/relationships/media" Target="../media/demo.mp4"/>
</Relationships>`,
      },
      {
        xml: `<?xml version="1.0" encoding="UTF-8"?>
<p:sld xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
    <p:sp>
      <p:nvSpPr><p:cNvPr id="10" name="StartBox"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="100000" y="1000000"/><a:ext cx="1000000" cy="500000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:t>Validate</a:t></a:r></a:p></p:txBody>
    </p:sp>
    <p:sp>
      <p:nvSpPr><p:cNvPr id="11" name="EndBox"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="2500000" y="1000000"/><a:ext cx="1000000" cy="500000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:t>Approve</a:t></a:r></a:p></p:txBody>
    </p:sp>
    <p:cxnSp>
      <p:nvCxnSpPr><p:cNvPr id="12" name="FreeArrow"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>
      <p:spPr>
        <a:xfrm><a:off x="1120000" y="1250000"/><a:ext cx="1360000" cy="0"/></a:xfrm>
        <a:prstGeom prst="line"><a:avLst/></a:prstGeom>
        <a:ln><a:tailEnd type="triangle"/></a:ln>
      </p:spPr>
    </p:cxnSp>
    <p:sp>
      <p:nvSpPr><p:cNvPr id="13" name="EdgeLabel"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="1650000" y="1050000"/><a:ext cx="300000" cy="180000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:t>Yes</a:t></a:r></a:p></p:txBody>
    </p:sp>
  </p:spTree></p:cSld>
</p:sld>`,
      },
    ],
    extraEntries: {
      'ppt/media/preview.png': PNG_1X1,
      'ppt/media/demo.mp4': Buffer.from('00000018667479706d7034320000000069736f6d6d703432', 'hex'),
    },
  });

  const workspace = await workspaceTemporary('dsh-gap-pptx-');
  const service = new DocumentService({ resourceNamespace: 'test-gap-pptx' }, { workspace });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });

  const source = memorySource('deck.pptx', pptxBytes);
  const full = await service.readResource({ source, format: 'pptx', limit: 200 });
  const text = linesText(full);

  assert.match(text, /Docs Portal \[link "https:\/\/example\.org\/docs"\]/);
  assert.match(text, /Go Flow \[link -> slide 2\]/);
  assert.match(text, /\[video slides\/1\/media\/1\.mp4 · export only\]/);
  // Strict mode does not emit geometrically snapped unbound arrows.
  assert.doesNotMatch(text, /\[connections\]/);
  assert.doesNotMatch(text, /\[inferred/);

  const heuristicFull = await service.readResource({ source, format: 'pptx', recoveryMode: 'heuristic', limit: 200 });
  const heuristicText = linesText(heuristicFull);
  assert.match(heuristicText, /\[inferred connections/);
  assert.match(heuristicText, /```mermaid/);
  assert.match(heuristicText, /"Validate"\] -->\|"inferred label: Yes"\| n2\["Approve"\]/);
  assert.doesNotMatch(heuristicText, /\[connections\]/);

  const rootUri = full.resourceUri.replace(/\/reading\.txt$/, '');
  const idx = await service.readResource({ source, format: 'pptx', resourceUri: `${rootUri}/index.txt`, limit: 200 });
  const idxText = linesText(idx);
  assert.match(idxText, /## Introduction \(slide 1\)/);
  assert.match(idxText, /## Architecture Flow \(slide 2\)/);

  const frozen = await service.readNavigation({ source, format: 'pptx', resourceUri: full.resourceUri });
  const outline = await planOutline(frozen, { offset: 1, limit: 200, maxBytes: 16384 });
  const outlineText = outline.lines.map(h => h.text).join('\n');
  assert.match(outlineText, /Section: Introduction \(slide 1\)/);
  assert.match(outlineText, /Section: Architecture Flow \(slide 2\)/);
});

test('Word supports comment reply threads with [resolved], safe static HTML altChunk, and linked textbox chains', async t => {
  const htmlChunk = `<html><head><script>alert(1)</script><style>.x{color:red}</style></head>
    <body><h1>Clause A</h1><p>Imported &amp; verified clause.</p><ul><li>Item One</li></ul></body></html>`;
  assert.equal(extractStaticHtmlText(htmlChunk, 1000), 'Clause A\nImported & verified clause.\n- Item One');

  const bodyXml = `
    <w:p>
      <w:r><w:t>Reviewed paragraph</w:t></w:r>
      <w:r><w:commentReference w:id="1"/></w:r>
      <w:r><w:commentReference w:id="2"/></w:r>
    </w:p>
    <w:altChunk r:id="rIdAltHtml"/>
    <w:p>
      <w:r><w:drawing><wp:inline>
        <a:graphic><a:graphicData uri="${WPS}">
          <wps:wsp>
            <wps:txbx id="7"><w:txbxContent><w:p><w:r><w:t>Column one text continues into box two.</w:t></w:r></w:p></w:txbxContent></wps:txbx>
          </wps:wsp>
        </a:graphicData></a:graphic>
      </wp:inline></w:drawing></w:r>
      <w:r><w:drawing><wp:inline>
        <a:graphic><a:graphicData uri="${WPS}">
          <wps:wsp>
            <wps:linkedTxbx id="7" seq="1"/>
          </wps:wsp>
        </a:graphicData></a:graphic>
      </wp:inline></w:drawing></w:r>
    </w:p>
  `;

  const base = docx(bodyXml);
  const files = unzipSync(base);
  const docXml = Buffer.from(files['word/document.xml']).toString('utf8');
  const needed = [
    ['wp', WP], ['a', A], ['wps', WPS], ['r', R],
  ].filter(([prefix]) => !docXml.includes(`xmlns:${prefix}=`)).map(([p, uri]) => `xmlns:${p}="${uri}"`).join(' ');
  files['word/document.xml'] = strToU8(docXml.replace(/<([a-z]+:document)\s/, `<$1 ${needed} `));
  files['word/_rels/document.xml.rels'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="${PKG}">
  <Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>
  <Relationship Id="rIdCommentsEx" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>
  <Relationship Id="rIdAltHtml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk" Target="chunk1.html"/>
</Relationships>`);
  files['word/comments.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<w:comments xmlns:w="${W}" xmlns:w14="${W14}">
  <w:comment w:id="1" w:author="Alice" w:date="2026-01-01T00:00:00Z">
    <w:p w14:paraId="11111111"><w:r><w:t>Please clarify the scope.</w:t></w:r></w:p>
  </w:comment>
  <w:comment w:id="2" w:author="Bob" w:date="2026-01-02T00:00:00Z">
    <w:p w14:paraId="22222222"><w:r><w:t>Clarified in section 2.</w:t></w:r></w:p>
  </w:comment>
</w:comments>`);
  files['word/commentsExtended.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<w15:commentsEx xmlns:w15="${W15}">
  <w15:commentEx w15:paraId="11111111" w15:done="0"/>
  <w15:commentEx w15:paraId="22222222" w15:paraIdParent="11111111" w15:done="1"/>
</w15:commentsEx>`);
  files['word/chunk1.html'] = strToU8(htmlChunk);
  files['[Content_Types].xml'] = strToU8(
    Buffer.from(files['[Content_Types].xml']).toString('utf8').replace(
      '</Types>',
      `<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
       <Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/>
       <Override PartName="/word/chunk1.html" ContentType="text/html"/></Types>`,
    ),
  );

  const workspace = await workspaceTemporary('dsh-gap-word-');
  const service = new DocumentService({ resourceNamespace: 'test-gap-word' }, { workspace });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });

  const wordSource = memorySource('contract.docx', Buffer.from(zipSync(files)));
  const body = await service.readResource({ source: wordSource, format: 'docx', limit: 200 });
  const bodyText = linesText(body);

  assert.match(bodyText, /comment 2 by Bob \(reply to stories\/comments\/1, resolved\)/);
  assert.match(bodyText, /Clause A/);
  assert.match(bodyText, /Imported & verified clause\./);
  assert.doesNotMatch(bodyText, /alert\(1\)/);
  assert.match(bodyText, /stories\/textboxes\/1 · part 1\/2/);
  assert.match(bodyText, /textbox continuation · part 2\/2/);

  const rootUri = body.resourceUri.replace(/\/reading\.txt$/, '');
  const idx = await service.readResource({ source: wordSource, format: 'docx', resourceUri: `${rootUri}/index.txt`, limit: 200 });
  const idxText = linesText(idx);
  assert.match(idxText, /## Comments \(2 total: 1 open, 1 resolved\)/);
  assert.match(idxText, /stories\/comments\/1 · Alice/);
  assert.match(idxText, /  - stories\/comments\/2 · Bob · resolved/);
  assert.match(idxText, /## Linked Textbox Chains/);
  assert.match(idxText, /stories\/textboxes\/1 -> stories\/textboxes\/2/);

  const c2 = await service.readResource({ source: wordSource, format: 'docx', resourceUri: `${rootUri}/stories/comments/2/reading.txt`, limit: 200 });
  const c2Text = linesText(c2);
  assert.match(c2Text, /reply to stories\/comments\/1/);
  assert.match(c2Text, /· resolved\]/);
  assert.doesNotMatch(bodyText + idxText, /chain 7/);
  assert.doesNotMatch(idxText.split('\n').find(line => line.startsWith('- Body')), /Alice|Bob|Please clarify|Clarified/);
});

test('Excel supports PivotTable metadata, ListObject tables, active autoFilter criteria, definedNames in index, and scoped conditional rules and validation evidence', async t => {
  const baseBytes = fixtureWorkbook([
    {
      name: 'RawData',
      rows: [
        { cells: ['Region', 'Amount', 'Status'] },
        { cells: ['APAC', 100, 'Open'] },
        { cells: ['EMEA', 200, 'Closed'] },
        { cells: ['APAC', 300, 'Open'] },
      ],
    },
  ]);

  const files = unzipSync(new Uint8Array(baseBytes));
  const wbXml = Buffer.from(files['xl/workbook.xml']).toString('utf8').replace(
    '</workbook>',
    `<definedNames>
      <definedName name="_xlnm.Print_Area" localSheetId="0">RawData!$A$1:$C$4</definedName>
      <definedName name="TaxRate">0.13</definedName>
      <definedName name="SalesSource">RawData!$A$1:$C$4</definedName>
    </definedNames></workbook>`,
  );
  files['xl/workbook.xml'] = strToU8(wbXml);

  const sheetXml = Buffer.from(files['xl/worksheets/sheet1.xml']).toString('utf8').replace(
    '</worksheet>',
    `<autoFilter ref="A1:C4">
      <filterColumn colId="0"><filters><filter val="APAC"/></filters></filterColumn>
      <filterColumn colId="1"><customFilters><customFilter operator="greaterThanOrEqual" val="100"/></customFilters></filterColumn>
    </autoFilter>
    <dataValidations count="1">
      <dataValidation type="list" allowBlank="1" sqref="C2:C4"><formula1>"Open,Closed"</formula1></dataValidation>
    </dataValidations>
    <conditionalFormatting sqref="B2:B4">
      <cfRule type="cellIs" operator="greaterThan" priority="1"><formula>150</formula></cfRule>
    </conditionalFormatting>
    <tableParts count="1"><tablePart r:id="rIdTbl1"/></tableParts>
    <pivotTablePart r:id="rIdPvt1"/>
    </worksheet>`,
  ).replace('<worksheet ', `<worksheet xmlns:r="${R}" `);
  files['xl/worksheets/sheet1.xml'] = strToU8(sheetXml);

  files['xl/worksheets/_rels/sheet1.xml.rels'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="${PKG}">
  <Relationship Id="rIdTbl1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
  <Relationship Id="rIdPvt1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/>
</Relationships>`);

  files['xl/tables/table1.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<table xmlns="${SML}" id="1" name="SalesTable" displayName="SalesTable" ref="A1:C4" headerRowCount="1" totalsRowCount="1">
  <tableColumns count="3">
    <tableColumn id="1" name="Region"/>
    <tableColumn id="2" name="Amount"/>
    <tableColumn id="3" name="Status"/>
  </tableColumns>
</table>`);

  files['xl/pivotTables/pivotTable1.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<pivotTableDefinition xmlns="${SML}" name="SalesSummary" cacheId="1">
  <location ref="E1:G5"/>
  <pivotFields count="3">
    <pivotField axis="axisPage"><items count="2"><item x="0"/><item x="1" h="1"/></items></pivotField>
    <pivotField dataField="1"/>
    <pivotField axis="axisRow"/>
  </pivotFields>
  <rowFields count="1"><field x="2"/></rowFields>
  <pageFields count="1"><pageField fld="0" item="0"/></pageFields>
  <dataFields count="1"><dataField name="Sum of Amount" fld="1" subtotal="sum"/></dataFields>
</pivotTableDefinition>`);

  files['xl/pivotTables/_rels/pivotTable1.xml.rels'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="${PKG}">
  <Relationship Id="rIdCache1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/>
</Relationships>`);

  files['xl/pivotCache/pivotCacheDefinition1.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<pivotCacheDefinition xmlns="${SML}">
  <cacheSource type="worksheet"><worksheetSource ref="A1:C4" sheet="RawData"/></cacheSource>
  <cacheFields count="3">
    <cacheField name="Region"><sharedItems count="2"><s v="APAC"/><s v="EMEA"/></sharedItems></cacheField>
    <cacheField name="Amount"><sharedItems/></cacheField>
    <cacheField name="Status"><sharedItems count="2"><s v="Open"/><s v="Closed"/></sharedItems></cacheField>
  </cacheFields>
</pivotCacheDefinition>`);

  const ctXml = Buffer.from(files['[Content_Types].xml']).toString('utf8').replace(
    '</Types>',
    `<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>
     <Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>
     <Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>
    </Types>`,
  );
  files['[Content_Types].xml'] = strToU8(ctXml);

  const workspace = await workspaceTemporary('dsh-gap-xlsx-');
  const service = new DocumentService({ resourceNamespace: 'test-gap-xlsx' }, { workspace });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });

  const xlSource = memorySource('rich-meta.xlsx', Buffer.from(zipSync(files)));
  const reading = await service.readResource({ source: xlSource, format: 'xlsx', limit: 200 });
  const text = linesText(reading);

  assert.match(text, /active filters \(A1:C4\): A in \["APAC"\]; B ≥ "100"/);
  assert.match(text, /\[PivotTable "SalesSummary" at E1:G5 · source RawData!A1:C4 · cache freshness unverified · 0 stored result cells in view · rows Status · values SUM\(Amount\) as "Sum of Amount" · filter Region="APAC"\]/);
  assert.match(text, /\[Table "SalesTable" at A1:C4; columns: Region, Amount, Status; totals row\]/);
  assert.match(text, /\[Conditional format B2:B4 value > 150\]/);
  assert.doesNotMatch(text, /dataValidation/);

  const rootUri = reading.resourceUri.replace(/\/reading\.txt$/, '');
  const idx = await service.readResource({ source: xlSource, format: 'xlsx', resourceUri: `${rootUri}/index.txt`, limit: 200 });
  const idxText = linesText(idx);
  assert.match(idxText, /## Defined Names \(2 non-builtin\)/);
  assert.match(idxText, /TaxRate = 0\.13/);
  assert.match(idxText, /SalesSource = RawData!\$A\$1:\$C\$4/);
  assert.doesNotMatch(idxText, /_xlnm\.Print_Area/);

  const c2 = await service.readResource({ source: xlSource, format: 'xlsx', resourceUri: `${rootUri}/meta/sheets/1/cells/C2.json`, limit: 200 });
  const c2Text = linesText(c2);
  assert.match(c2Text, /"dataValidations"/);
  assert.match(c2Text, /Open,Closed/);

  const b2 = await service.readResource({ source: xlSource, format: 'xlsx', resourceUri: `${rootUri}/meta/sheets/1/cells/B2.json`, limit: 200 });
  const b2Text = linesText(b2);
  assert.match(b2Text, /"conditionalFormattings"/);
  assert.match(b2Text, /"greaterThan"/);

  const utf8 = part => Buffer.from(files[part]).toString('utf8');
  const pivot = 'xl/pivotTables/pivotTable1.xml';
  files[pivot] = strToU8(utf8(pivot).replace('<item x="0"/><item x="1"', '<item x="1"/><item x="0"')
    .replace('subtotal="sum"', 'subtotal="sum" showDataAs="percentOfTotal"'));
  const x14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
  const x15 = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
  files['xl/workbook.xml'] = strToU8(wbXml.replace('sheetId="1"', 'sheetId="12"').replace('</workbook>', `<extLst>
    <ext xmlns:x14="${x14}"><x14:slicerCaches><x14:slicerCache r:id="sc"/></x14:slicerCaches></ext>
    <ext xmlns:x15="${x15}"><x15:timelineCacheRefs><x15:timelineCacheRef r:id="tc"/></x15:timelineCacheRefs></ext>
    </extLst></workbook>`));
  const rels = 'xl/_rels/workbook.xml.rels';
  files[rels] = strToU8(utf8(rels).replace('</Relationships>', `
    <Relationship Id="tc" Type="http://schemas.microsoft.com/office/2010/relationships/TimelineCache" Target="timelineCaches/one.xml"/>
    <Relationship Id="sc" Type="http://schemas.microsoft.com/office/2007/relationships/slicerCache" Target="slicerCaches/one.xml"/>
    </Relationships>`));
  const binding = '<pivotTables><pivotTable tabId="12" name="SalesSummary"/></pivotTables>';
  files['xl/slicerCaches/one.xml'] = strToU8(`<slicerCacheDefinition xmlns="${x14}" name="Slicer_Status" sourceName="Status">
    ${binding}<data><tabular><items><i x="0"/><i x="1" s="1"/></items></tabular></data></slicerCacheDefinition>`);
  const timeline = 'xl/timelineCaches/one.xml';
  files[timeline] = strToU8(`<timelineCacheDefinition xmlns="${x15}" name="Timeline_Year" sourceName="Year">${binding}
    <state><selection startDate="2025-01-01T00:00:00" endDate="2025-02-01T00:00:00"/></state></timelineCacheDefinition>`);
  const changed = async file => linesText(await service.readResource({
    source: memorySource(file, Buffer.from(zipSync(files))), format: 'xlsx', limit: 200 }));
  const conflict = await changed('reordered.xlsx');
  assert.match(conflict, /filter Region conflict \(field item "EMEA", cache position "APAC" \(hidden\)\)/);
  assert.doesNotMatch(conflict, /filter Region=/);
  assert.match(conflict, /SUM\(Amount\).*% of total/);
  assert.match(conflict, /slicer Status "Closed"/);
  assert.match(conflict, /timeline Year 2025-01-01.*2025-02-01/);
  assert.match(conflict, /meta\/sheets\/1\/ir\.json/);
  files[timeline] = strToU8(utf8(timeline).replace('tabId="12"', 'tabId="1"'));
  files[pivot] = strToU8(utf8(pivot).replace('item="0"', 'item="3"'));
  const unresolved = await changed('wrong-id.xlsx');
  assert.match(unresolved, /Region unresolved/);
  assert.doesNotMatch(unresolved, /timeline Year|filter Region=/);
});

test('SmartArt companions are local to the data or explicitly linked from the containing part', async () => {
  const model = async (...references) => parseXml('<dataModel>' +
    references.map(id => '<dataModelExt relId="' + id + '"/>').join('') + '</dataModel>');
  const link = part => ({ type: 'urn:office/diagramDrawing', external: false, part });
  const a = link('drawings/a.xml'), b = link('drawings/b.xml');
  const local = new Map([['r1', a]]);
  const container = new Map([['r2', b], ['r1', a]]);
  assert.equal(diagramCompanion(await model(), undefined, container), undefined);
  assert.equal(diagramCompanion(await model(), local, container), a);
  assert.equal(diagramCompanion(await model('r2'), local, container), b);
  assert.equal(diagramCompanion(await model('r1'), local, new Map([['r1', b]])), undefined);
  assert.equal(diagramCompanion(await model(), container, undefined), undefined);
  assert.equal(diagramCompanion(await model('missing'), local, container), undefined);
  assert.equal(diagramCompanion(await model('r1', 'r2'), local, container), undefined);
  for (const bad of [{ ...a, external: true }, { ...a, type: 'urn:office/image' }]) {
    assert.equal(diagramCompanion(await model('r1'), new Map([['r1', bad]])), undefined);
  }
});
