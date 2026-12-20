import assert from 'node:assert/strict';
import { rm } from 'node:fs/promises';
import test from 'node:test';
import { strToU8, unzipSync, zipSync } from 'fflate';
import { Config, resolveConfig } from '../dist/config.js';
import { DocumentService } from '../dist/document-service.js';
import { chartReading, chartMatrix } from '../dist/office/chart-reading.js';
import { formatOoxmlChartSummary, ooxmlChartData, ooxmlChartTitle } from '../dist/office/ooxml-charts.js';
import { ooxmlDiagramOutline } from '../dist/office/ooxml-diagrams.js';
import { renderConnectionsMermaid, renderDiagramMermaid } from '../dist/mermaid-projection.js';
import { readXmlTree, XmlBudget } from '../dist/word/word-xml.js';
import { fixtureWorkbook } from '../scripts/fixture-workbook.mjs';
import { memorySource } from './core-facts-fixtures.js';
import { docx } from './word-docx-fixture.js';
import { workspaceTemporary } from './workspace-temporary.js';

const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const CX = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';

const PNG_1X1 = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC', 'base64');

async function parseXml(xml) {
  const failures = {
    corrupt: m => { throw new Error(m); },
    tooLarge: m => { throw new Error(m); },
  };
  return readXmlTree((async function* () { yield Buffer.from(xml, 'utf8'); })(), new XmlBudget(failures, 50_000, 64, 1_000_000));
}

const WATERFALL_CHARTEX_XML = `<cx:chartSpace xmlns:cx="${CX}" xmlns:a="${A}">
  <cx:chartData>
    <cx:data id="0">
      <cx:strDim type="cat"><cx:lvl ptCount="3"><cx:pt idx="0">Start</cx:pt><cx:pt idx="1">Growth</cx:pt><cx:pt idx="2">End</cx:pt></cx:lvl></cx:strDim>
      <cx:numDim type="val"><cx:lvl ptCount="3" formatCode="0.0%"><cx:pt idx="0">0.125</cx:pt><cx:pt idx="1">0.05</cx:pt><cx:pt idx="2">0.175</cx:pt></cx:lvl></cx:numDim>
    </cx:data>
  </cx:chartData>
  <cx:chart>
    <cx:title><cx:tx><cx:txData><cx:v>Margin Bridge</cx:v></cx:txData></cx:tx></cx:title>
    <cx:plotArea>
      <cx:plotAreaRegion>
        <cx:series layoutId="waterfall"><cx:tx><cx:txData><cx:v>Margin</cx:v></cx:txData></cx:tx><cx:dataId val="0"/></cx:series>
      </cx:plotAreaRegion>
      <cx:axis id="1"><cx:valScaling/><cx:title><cx:tx><cx:txData><cx:v>Rate</cx:v></cx:txData></cx:tx></cx:title><cx:units unit="millions"/></cx:axis>
    </cx:plotArea>
  </cx:chart>
</cx:chartSpace>`;

const COMBO_CHART_XML = `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}">
  <c:chart>
    <c:title><c:tx><c:rich><a:p><a:r><a:t>Revenue vs Margin</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea>
      <c:barChart>
        <c:barDir val="col"/>
        <c:grouping val="stacked"/>
        <c:ser>
          <c:tx><c:v>Revenue</c:v></c:tx>
          <c:cat><c:numRef><c:numCache><c:formatCode>yyyy-mm-dd</c:formatCode><c:ptCount val="2"/>
            <c:pt idx="0"><c:v>45292</c:v></c:pt><c:pt idx="1"><c:v>45323</c:v></c:pt>
          </c:numCache></c:numRef></c:cat>
          <c:val><c:numRef><c:numCache><c:ptCount val="2"/>
            <c:pt idx="0"><c:v>120</c:v></c:pt><c:pt idx="1"><c:v>150</c:v></c:pt>
          </c:numCache></c:numRef></c:val>
        </c:ser>
      </c:barChart>
      <c:lineChart>
        <c:ser>
          <c:tx><c:v>Growth</c:v></c:tx>
          <c:cat><c:numRef><c:numCache><c:formatCode>yyyy-mm-dd</c:formatCode><c:ptCount val="2"/>
            <c:pt idx="0"><c:v>45323</c:v></c:pt><c:pt idx="1"><c:v>45352</c:v></c:pt>
          </c:numCache></c:numRef></c:cat>
          <c:val><c:numRef><c:numCache><c:formatCode>0.0%</c:formatCode><c:ptCount val="2"/>
            <c:pt idx="0"><c:v>0.25</c:v></c:pt><c:pt idx="1"><c:v>0.125</c:v></c:pt>
          </c:numCache></c:numRef></c:val>
        </c:ser>
      </c:lineChart>
      <c:valAx><c:axPos val="l"/><c:title><c:tx><c:rich><a:p><a:r><a:t>Amount</a:t></a:r></a:p></c:rich></c:tx></c:title><c:dispUnits><c:builtInUnit val="billions"/></c:dispUnits></c:valAx>
      <c:valAx><c:axPos val="r"/><c:title><c:tx><c:rich><a:p><a:r><a:t>YoY</a:t></a:r></a:p></c:rich></c:tx></c:title></c:valAx>
    </c:plotArea>
  </c:chart>
</c:chartSpace>`;

const PROCESS_DIAGRAM_XML = `<dgm:dataModel xmlns:dgm="${DGM}" xmlns:a="${A}">
  <dgm:ptLst>
    <dgm:pt modelId="doc" type="doc"><dgm:prSet loTypeId="urn:microsoft.com/office/officeart/2005/8/layout/BasicProcess"/></dgm:pt>
    <dgm:pt modelId="n1" type="node"><dgm:t><a:p><a:r><a:t>Submit</a:t></a:r></a:p></dgm:t></dgm:pt>
    <dgm:pt modelId="t1" type="sibTrans"><dgm:t><a:p><a:r><a:t>Approved</a:t></a:r></a:p></dgm:t></dgm:pt>
    <dgm:pt modelId="n2" type="node"><dgm:t><a:p><a:r><a:t>Publish</a:t></a:r></a:p></dgm:t></dgm:pt>
  </dgm:ptLst>
  <dgm:cxnLst>
    <dgm:cxn type="parOf" srcId="doc" destId="n1" srcOrd="0"/>
    <dgm:cxn type="parOf" srcId="doc" destId="n2" srcOrd="1" sibTransId="t1"/>
  </dgm:cxnLst>
</dgm:dataModel>`;

test('ooxmlChartData parses chartEx waterfall, combo charts with union categories, axis units, dates, percentages, and honors maxChartCells', async () => {
  const waterfallRoot = await parseXml(WATERFALL_CHARTEX_XML);
  assert.equal(ooxmlChartTitle(waterfallRoot), 'Margin Bridge');
  const wf = ooxmlChartData(waterfallRoot);
  assert.ok(wf);
  assert.deepEqual(wf.chartTypes, ['waterfall']);
  assert.deepEqual(wf.columns, ['', 'Margin']);
  assert.deepEqual(wf.rows, [['Start', '12.5%'], ['Growth', '5%'], ['End', '17.5%']]);
  assert.match(formatOoxmlChartSummary(wf), /waterfall; Y: Rate \(millions\)/);
  // Respects user-configured maxChartCells limit
  assert.equal(ooxmlChartData(waterfallRoot, { maxChartCells: 4 }), undefined);

  const comboRoot = await parseXml(COMBO_CHART_XML);
  const combo = ooxmlChartData(comboRoot);
  assert.ok(combo);
  assert.deepEqual(combo.chartTypes, ['column', 'line']);
  assert.equal(combo.grouping, 'stacked');
  assert.deepEqual(combo.columns, ['', 'Revenue', 'Growth']);
  assert.deepEqual(combo.rows, [
    ['2024-01-01', '120', ''],
    ['2024-02-01', '150', '25%'],
    ['2024-03-01', '', '12.5%'],
  ]);
  assert.equal(formatOoxmlChartSummary(combo), 'column+line; left: Amount (billions); right: YoY');
});

test('ooxmlDiagramOutline extracts layoutKind and sibTrans, and Mermaid projection honors configurable limits', async () => {
  const root = await parseXml(PROCESS_DIAGRAM_XML);
  const diagram = ooxmlDiagramOutline(root);
  assert.equal(diagram.layoutKind, 'process');
  assert.equal(diagram.points.length, 2);
  assert.equal(diagram.points[1].sibTransition, 'Approved');

  const mermaid = renderDiagramMermaid(diagram, { mermaidMaxNodes: 10, mermaidMaxEdges: 10, mermaidMaxNodeChars: 64 });
  assert.ok(mermaid);
  assert.equal(mermaid[0], '```mermaid');
  assert.equal(mermaid[1], 'flowchart LR');
  assert.equal(mermaid[2], '  n1["Submit"] -->|"Approved"| n2["Publish"]');
  assert.equal(mermaid[3], '```');

  // Disabling via mermaidMaxNodes=0 falls back cleanly to undefined (text outline)
  assert.equal(renderDiagramMermaid(diagram, { mermaidMaxNodes: 0, mermaidMaxEdges: 10, mermaidMaxNodeChars: 64 }), undefined);
  // Exceeding mermaidMaxNodes falls back cleanly
  assert.equal(renderDiagramMermaid(diagram, { mermaidMaxNodes: 1, mermaidMaxEdges: 10, mermaidMaxNodeChars: 64 }), undefined);

  const connMermaid = renderConnectionsMermaid([
    { fromId: '1', toId: '2', fromText: 'Client', toText: 'API', relation: '->' },
    { fromId: '3', toId: '2', fromText: 'DB', toText: 'API', relation: '<-' },
  ], { mermaidMaxNodes: 10, mermaidMaxEdges: 10, mermaidMaxNodeChars: 64 });
  assert.deepEqual(connMermaid, [
    '```mermaid',
    'flowchart LR',
    '  n1["Client"] --> n2["API"]',
    '  n2 --> n3["DB"]',
    '```',
  ]);
  assert.equal(renderConnectionsMermaid([
    { fromId: '1', toId: '2', fromText: 'Client', toText: 'API', relation: '->' },
  ], { mermaidMaxNodes: 10, mermaidMaxEdges: 0, mermaidMaxNodeChars: 64 }), undefined);
});

test('Word projects chartEx with drawing image route, process SmartArt as Mermaid, SDT controls and legacy form fields', async t => {
  const workspace = await workspaceTemporary('docio-word-rich-');
  const service = new DocumentService({}, { workspace });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });

  const bodyXml =
    `<w:p><w:r><w:t>Approved: </w:t></w:r>`
    + `<w:sdt><w:sdtPr><w:alias w:val="ApproveBox"/><w14:checkbox><w14:checked w14:val="1"/></w14:checkbox></w:sdtPr>`
    + `<w:sdtContent><w:r><w:t>☒</w:t></w:r></w:sdtContent></w:sdt>`
    + `<w:r><w:t> Rejected: </w:t></w:r>`
    + `<w:sdt><w:sdtPr><w14:checkbox><w14:checked w14:val="0"/></w14:checkbox></w:sdtPr>`
    + `<w:sdtContent><w:r><w:t>☐</w:t></w:r></w:sdtContent></w:sdt></w:p>`
    + `<w:p><w:r><w:t>Date: </w:t></w:r>`
    + `<w:sdt><w:sdtPr><w:date w:fullDate="2026-05-15T00:00:00Z"/></w:sdtPr><w:sdtContent/></w:sdt></w:p>`
    + `<w:p><w:r><w:t>Legacy: </w:t></w:r>`
    + `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Check1"/><w:checkBox><w:checked/></w:checkBox></w:ffData></w:fldChar></w:r>`
    + `<w:r><w:instrText> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`
    + `<w:r><w:t> Option: </w:t></w:r>`
    + `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Drop1"/><w:ddList><w:result w:val="1"/><w:listEntry w:val="Low"/><w:listEntry w:val="High"/></w:ddList></w:ffData></w:fldChar></w:r>`
    + `<w:r><w:instrText> FORMDROPDOWN </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`
    + `<w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="${CX}"><cx:chart r:id="rChart1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
    + `<w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="${DGM}"><dgm:relIds r:dm="rDiag1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

  const base = docx(bodyXml);
  const files = unzipSync(base);
  const docXml = Buffer.from(files['word/document.xml']).toString('utf8');
  const needed = [
    ['w14', W14], ['wp', WP], ['a', A], ['cx', CX], ['dgm', DGM], ['r', R],
  ].filter(([prefix]) => !docXml.includes(`xmlns:${prefix}=`)).map(([p, uri]) => `xmlns:${p}="${uri}"`).join(' ');
  files['word/document.xml'] = strToU8(docXml.replace(/<([a-z]+:document)\s/, `<$1 ${needed} `));
  files['word/_rels/document.xml.rels'] = strToU8(
    `<Relationships xmlns="${PKG}">
      <Relationship Id="rChart1" Type="${R}/chartEx" Target="charts/chartEx1.xml"/>
      <Relationship Id="rDiag1" Type="${R}/diagramData" Target="diagrams/data1.xml"/>
    </Relationships>`,
  );
  files['word/charts/chartEx1.xml'] = strToU8(WATERFALL_CHARTEX_XML);
  files['word/diagrams/data1.xml'] = strToU8(PROCESS_DIAGRAM_XML);

  const source = memorySource('form-and-charts.docx', Buffer.from(zipSync(files)));
  const reading = await service.readResource({ source, format: 'docx', limit: 200 });
  const text = reading.lines.map(l => l.text).join('\n');

  assert.match(text, /Approved: \[x\] Rejected: \[ \]/u);
  assert.match(text, /Date: 2026-05-15/u);
  assert.match(text, /Legacy: \[x\] Option: High/u);
  assert.match(text, /\[chart: Margin Bridge; waterfall; Y: Rate \(millions\); cached values; drawings\/1\]/u);
  assert.match(text, /\| Start \| 12\.5% \|/u);
  const exportData = await service.exportResource({ source, format: 'docx', exportFormat: 'csv',
    resourceUri: reading.root + '/drawings/1/reading.txt' });
  assert.match(exportData.mainFiles[0].data.toString(), /Start,12\.5%\r\nGrowth,5%\r\nEnd,17\.5%\r\n/u);
  assert.match(text, /\[diagram \(process\) · layout order\]/u);
  assert.match(text, /```mermaid\nflowchart LR\n  n1\["Submit"\] -->\|"Approved"\| n2\["Publish"\]\n```/u);
});

test('Excel projects chartEx, SmartArt Mermaid, richData cell images, and direct lossless figure routes without OfficeKit', async t => {
  const workspace = await workspaceTemporary('docio-xlsx-rich-');
  const service = new DocumentService({}, { workspace });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });

  const baseBook = fixtureWorkbook([
    { name: 'Dashboard', rows: [{ cells: ['Badge', 100] }] },
  ]);
  const files = unzipSync(baseBook);
  const sheetKey = Object.keys(files).find(k => /^xl\/worksheets\/sheet\d+\.xml$/i.test(k));
  assert.ok(sheetKey);
  const sheetXml = Buffer.from(files[sheetKey]).toString('utf8');
  files[sheetKey] = strToU8(
    sheetXml
      .replace('<worksheet ', `<worksheet xmlns:r="${R}" `)
      .replace('</sheetData>', `<row r="2"><c r="A2" t="e" vm="1"><v>#VALUE!</v></c></row></sheetData>`)
      .replace('</worksheet>', `<drawing r:id="rDrw1"/></worksheet>`),
  );
  const sheetRelKey = sheetKey.replace('xl/worksheets/', 'xl/worksheets/_rels/') + '.rels';
  files[sheetRelKey] = strToU8(
    `<Relationships xmlns="${PKG}"><Relationship Id="rDrw1" Type="${R}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
  );
  files['xl/drawings/drawing1.xml'] = strToU8(
    `<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:r="${R}" xmlns:cx="${CX}" xmlns:dgm="${DGM}">
      <xdr:twoCellAnchor>
        <xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
        <xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
        <xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Bridge"/></xdr:nvGraphicFramePr>
          <a:graphic><a:graphicData uri="${CX}"><cx:chart r:id="rC1"/></a:graphicData></a:graphic></xdr:graphicFrame>
      </xdr:twoCellAnchor>
      <xdr:twoCellAnchor>
        <xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
        <xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>15</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
        <xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="Flow"/></xdr:nvGraphicFramePr>
          <a:graphic><a:graphicData uri="${DGM}"><dgm:relIds r:dm="rD1"/></a:graphicData></a:graphic></xdr:graphicFrame>
      </xdr:twoCellAnchor>
      <xdr:oneCellAnchor>
        <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
        <xdr:pic><xdr:nvPicPr><xdr:cNvPr id="4" name="Logo" descr="Corp Logo"/></xdr:nvPicPr>
          <xdr:blipFill><a:blip r:embed="rImg1"/></xdr:blipFill></xdr:pic>
      </xdr:oneCellAnchor>
    </xdr:wsDr>`,
  );
  files['xl/drawings/_rels/drawing1.xml.rels'] = strToU8(
    `<Relationships xmlns="${PKG}">
      <Relationship Id="rC1" Type="${R}/chartEx" Target="../charts/chartEx1.xml"/>
      <Relationship Id="rD1" Type="${R}/diagramData" Target="../diagrams/data1.xml"/>
      <Relationship Id="rImg1" Type="${R}/image" Target="../media/logo.png"/>
    </Relationships>`,
  );
  files['xl/charts/chartEx1.xml'] = strToU8(WATERFALL_CHARTEX_XML);
  files['xl/diagrams/data1.xml'] = strToU8(PROCESS_DIAGRAM_XML);
  files['xl/media/badge.png'] = PNG_1X1;
  files['xl/media/logo.png'] = PNG_1X1;

  // Excel 365 richData cell image metadata
  files['xl/metadata.xml'] = strToU8(
    `<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
      <valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata>
    </metadata>`,
  );
  files['xl/richData/rdRichValueStructure.xml'] = strToU8(
    `<rvStructures xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata">
      <s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="AltText" t="s"/></s>
    </rvStructures>`,
  );
  files['xl/richData/rdRichValue.xml'] = strToU8(
    `<rvData xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata">
      <rv s="0"><v>0</v><v>Company Badge</v></rv>
    </rvData>`,
  );
  files['xl/richData/rdRichValueRel.xml'] = strToU8(
    `<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" xmlns:r="${R}">
      <rel r:id="rRich1"/>
    </richValueRels>`,
  );
  files['xl/richData/_rels/rdRichValueRel.xml.rels'] = strToU8(
    `<Relationships xmlns="${PKG}"><Relationship Id="rRich1" Type="${R}/image" Target="../media/badge.png"/></Relationships>`,
  );

  const source = memorySource('dashboard.xlsx', Buffer.from(zipSync(files)));
  const reading = await service.readResource({ source, format: 'xlsx', limit: 200 });
  const text = reading.lines.map(l => l.text).join('\n');

  assert.match(text, /\[Chart 1 C2:F8 "Margin Bridge"; waterfall; Y: Rate \(millions\); cached values\]/u);
  assert.match(text, /\| Start \| 12\.5% \|/u);
  const exportData = await service.exportResource({ source, format: 'xlsx', exportFormat: 'csv',
    resourceUri: reading.root + '/sheets/1/charts/1/reading.txt' });
  assert.match(exportData.mainFiles[0].data.toString(), /Start,12\.5%\r\nGrowth,5%\r\nEnd,17\.5%\r\n/u);
  assert.match(text, /\[Diagram 1 C11:F15 \(process\) · layout order\]/u);
  assert.match(text, /```mermaid\nflowchart LR\n  n1\["Submit"\] -->\|"Approved"\| n2\["Publish"\]\n```/u);
  assert.match(text, /A2=\[image sheets\/1\/figures\/1 · alt "Company Badge"\]/u);
  assert.match(text, /\[image sheets\/1\/figures\/2 · A9 · alt "Corp Logo"\]/u);
  for (const format of ['markdown', 'html']) {
    const output = async route => {
      const result = await service.exportResource({ source, format: 'xlsx', exportFormat: format, include_assets: true,
        resourceUri: reading.root + '/' + route + '/reading.txt' });
      return result.mainFiles[0].data.toString('utf8');
    };
    const full = await output('sheets/1');
    assert.match(full, /Corp Logo/);
    assert.match(full, /Company Badge/);
    assert.equal((full.match(/assets\/image-\d+\.png/gu) ?? []).length, 2, full);
    assert.doesNotMatch(full, /#VALUE!|empty sheet|xl\/media/);
    const selected = await output('sheets/1/ranges/A2:A2');
    assert.match(selected, /Company Badge/);
    assert.doesNotMatch(selected, /Corp Logo|Margin Bridge|Publish/);
    assert.doesNotMatch(await output('sheets/1/ranges/B1:B1'), /Corp Logo|Company Badge|assets\//);
  }

  // Direct lossless render of cell image and floating image WITHOUT OfficeKit!
  const badgeImg = await service.renderResource({
    source, format: 'xlsx',
    resourceUri: `${reading.root}/sheets/1/figures/1/image.png`,
  });
  assert.equal(badgeImg.width, 1);
  assert.deepEqual(badgeImg.image, PNG_1X1);

  const logoImg = await service.renderResource({
    source, format: 'xlsx',
    resourceUri: `${reading.root}/sheets/1/figures/2/image.png`,
  });
  assert.equal(logoImg.width, 1);
  assert.deepEqual(logoImg.image, PNG_1X1);
});

test('axis identity survives reordering, missing data and repeated categories keep their original indices', async () => {
  const cat = labels => `<c:cat><c:strLit>${labels.map((v,i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:strLit></c:cat>`;
  const axis = (id, pos) => `<c:valAx><c:axId val="${id}"/><c:crossAx val="1"/><c:axPos val="${pos}"/>
    ${pos === 'r' ? '<c:numFmt formatCode="0%"/>' : ''}</c:valAx>`;
  const combo = async (a,b) => ooxmlChartData(await parseXml(`<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea>
    <c:barChart><c:barDir val="col"/><c:ser><c:tx><c:v>Amount</c:v></c:tx>${cat(['A','A','B','C'])}
      <c:val><c:numRef><c:f>Sales!B1:B4</c:f><c:numCache><c:ptCount val="4"/><c:pt idx="0"><c:v>0</c:v></c:pt>
      <c:pt idx="1"><c:v>99</c:v></c:pt><c:pt idx="3"><c:v/></c:pt></c:numCache></c:numRef></c:val>
      <c:trendline><c:trendlineType val="linear"/><c:dispEq/><c:dispRSqr val="1"/></c:trendline>
      </c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>
    <c:lineChart><c:ser><c:tx><c:v>Rate</c:v></c:tx>${cat(['A','B'])}
      <c:val><c:numLit><c:pt idx="0"><c:v>0.1</c:v></c:pt><c:pt idx="1"><c:v>0.3</c:v></c:pt></c:numLit></c:val>
      <c:errBars><c:errDir val="y"/><c:errBarType val="both"/><c:errValType val="fixedVal"/><c:val val="0.02"/></c:errBars>
      </c:ser><c:axId val="1"/><c:axId val="3"/></c:lineChart>
    <c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx>${a}${b}</c:plotArea><c:dispBlanksAs val="gap"/>
    </c:chart></c:chartSpace>`), { resolveFormula: () => ({ values: ['0','109','',''] }) });
  const left = axis(2,'l'), right = axis(3,'r');
  const original = await combo(left,right);
  const { summary, details, rows } = chartMatrix(original);
  assert.deepEqual(details, chartReading(await combo(right,left)).details);
  assert.deepEqual(original.rows, [['A','0','0.1'],['A','99',''],['B','','0.3'],['C','','']]);
  assert.deepEqual(rows, [['A','0','10%'],['A','99',''],['B','','30%'],['C','','']]);
  assert.match(summary, /gaps for blanks/);
  assert.match(details[0], /Amount .*left axis.*linear trend \(equation \+ R² shown\).*cache\/cell mismatch A \(point 2\) \(99 vs 109\).*1 missing \(B\).*1 empty \(C\)/);
  assert.match(details[1], /Rate .*right axis \(%\).*Y error ±2 pp/);
  assert.doesNotMatch(details.join(' '), /#\d|axis unresolved|showVal/);
  assert.deepEqual(original.analysis.series[0].dimensions[1].points, [[0,'0'],[1,'99'],[3,'']]);
  const invalid = chartMatrix(await combo(left,left));
  assert.match(invalid.details[0], /axis unresolved/);
  assert.match(invalid.details[1], /axis unresolved/);
  assert.equal(invalid.rows[0][2], '0.1');
});

test('timing preserves concurrent child nodes, triggers and references without inventing click steps', async () => {
  const { slideTiming } = await import('../dist/pptx/pptx-timing.js');
  const { timingLines } = await import('../dist/pptx/pptx-timing-reading.js');
  const root = await parseXml(`<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
    <p:transition advTm="750"><p:fade/></p:transition><p:timing><p:tnLst><p:seq concurrent="1"><p:cTn id="3">
      <p:childTnLst><p:par><p:cTn id="4" nodeType="clickEffect"><p:stCondLst>
        <p:cond delay="indefinite" evt="onClick"><p:tgtEl><p:spTgt spid="5"/></p:tgtEl></p:cond>
      </p:stCondLst><p:childTnLst><p:animEffect filter="fade" transition="in"><p:cBhvr>
        <p:cTn id="5" dur="500"/><p:tgtEl><p:spTgt spid="12"/></p:tgtEl></p:cBhvr></p:animEffect>
        <p:set><p:cBhvr><p:cTn id="5" dur="1"/><p:tgtEl><p:spTgt spid="13"/></p:tgtEl></p:cBhvr></p:set>
      </p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:seq></p:tnLst></p:timing></p:sld>`);
  const result = slideTiming(root, [{ shapeId: 12, children: [], shapeName: 'Caption' }]);
  assert.equal(result.effects, 2);
  assert.deepEqual(result.nodes.map(n => n.parent), [undefined, 1, 2, 2]);
  const lines = [...timingLines(result)].join('\n');
  assert.match(lines, /Transition · fade · advance after 750 ms/);
  assert.match(lines, /on click unresolved object/);
  assert.match(lines, /"Caption" · fade in \(500 ms\)/);
  assert.match(lines, /unresolved object · set property \(1 ms\)/);
  assert.doesNotMatch(lines, /shape #|id=|#\d/);
});

test('source inventory counts unclaimed and unavailable relationships separately from slide shape occurrences', async () => {
  const { slideInventory, presentationCoverage } = await import('../dist/office/object-coverage.js');
  const element = await parseXml(`<x xmlns:r="${R}"><y r:embed="rel" r:link="external"/><z r:id="unknown"/></x>`);
  const shapes = [[-20,0,20,40],[0,0,100,100],[103,0,110,8],null].map((box, i) =>
    ({ element, isGroup: false, shapeId: i === 1 ? 0 : 7, box, hidden: i === 3 || undefined, children: [] }));
  const rels = [
    { id:'rel', type:R+'/image', part:'media/a.png' },
    { id:'external', type:R+'/image', external:true, target:'private remote URL' },
    { id:'bad', type:R+'/chart', part:'charts/bad.xml' },
    { id:'unused', type:R+'/audio', part:'media/t.wav' },
  ];
  const inventory = slideInventory(shapes, { width:100,height:100 }, rels, part => part.startsWith('media/'));
  assert.deepEqual(inventory.shapes.map(item => item.order), [1,2,3,4]);
  assert.doesNotMatch(JSON.stringify(inventory), /private remote URL/);
  const summary = presentationCoverage([{ inventory }], 4);
  assert.deepEqual(summary.containers, { total:4, checked:1, unexpanded:3 });
  assert.equal(summary.instances, 4);
  assert.equal(summary.hidden, 1);
  assert.deepEqual(summary.viewport, { inside:1, outside:1, partial:1, unknown:1 });
  assert.deepEqual(summary.relationships, { referenced:1, external:1, 'missing-part':1, unclaimed:1, 'missing-relationship':1 });
});
