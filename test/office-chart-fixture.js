import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { makePptx, makeXlsx } from './host-document-fixture.js';
import { docx, R, A, relationships } from './word-docx-fixture.js';

const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const chartType = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const data = '<c:chartSpace xmlns:c="' + C + '" xmlns:a="' + A + '"><c:chart>'
  + '<c:title><c:tx><c:rich><a:p><a:r><a:t>Quarterly sales</a:t></a:r></a:p></c:rich></c:tx></c:title>'
  + '<c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Units</c:v></c:tx>'
  + '<c:cat><c:strRef><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>Q1, east</c:v></c:pt>'
  + '<c:pt idx="1"><c:v>Q2 "west"</c:v></c:pt><c:pt idx="2"><c:v>Q3 | 北</c:v></c:pt></c:strCache></c:strRef></c:cat>'
  + '<c:val><c:numRef><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt>'
  + '<c:pt idx="2"><c:v>101</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea>'
  + '</c:chart></c:chartSpace>';
const graphic = '<a:graphic xmlns:a="' + A + '"><a:graphicData uri="' + C + '">'
  + '<c:chart xmlns:c="' + C + '" xmlns:r="' + R.slice(0, -1) + '" r:id="chart"/></a:graphicData></a:graphic>';

function addChart(files, folder, drawing = '') {
  const types = '[Content_Types].xml';
  const part = folder + '/charts/chart1.xml';
  files[part] = strToU8(data);
  files[types] = strToU8(strFromU8(files[types]).replace('</Types>',
    '<Override PartName="/' + part + '" ContentType="' + chartType + '"/>' + drawing + '</Types>'));
  return Buffer.from(zipSync(files));
}

export function chartFiles() {
  const word = docx('<w:p><w:r><w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
    + '<wp:inline><wp:extent cx="3600000" cy="2100000"/><wp:docPr id="1" name="Chart 1"/>'
    + graphic + '</wp:inline></w:drawing></w:r></w:p>', {
    rels: [['chart', R + 'chart', 'charts/chart1.xml']],
    extra: { 'word/charts/chart1.xml': data }, contentTypes: { 'word/charts/chart1.xml': chartType },
  });
  const chartRel = strToU8(relationships([['chart', R + 'chart', '../charts/chart1.xml']]));
  const deck = unzipSync(makePptx([{ text: 'Chart review' }]));
  const slide = 'ppt/slides/slide1.xml';
  deck[slide] = strToU8(strFromU8(deck[slide]).replace('</p:spTree>', '<p:graphicFrame>'
    + '<p:nvGraphicFramePr><p:cNvPr id="2" name="Chart 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
    + '<p:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="3000000"/></p:xfrm>' + graphic + '</p:graphicFrame></p:spTree>'));
  deck['ppt/slides/_rels/slide1.xml.rels'] = chartRel;
  const book = unzipSync(makeXlsx());
  const sheet = 'xl/worksheets/sheet1.xml';
  book[sheet] = strToU8(strFromU8(book[sheet]).replace('</worksheet>', '<drawing xmlns:r="' + R.slice(0, -1) + '" r:id="drawing"/></worksheet>'));
  book['xl/worksheets/_rels/sheet1.xml.rels'] = strToU8(relationships([['drawing', R + 'drawing', '../drawings/drawing1.xml']]));
  book['xl/drawings/drawing1.xml'] = strToU8('<xdr:wsDr xmlns:xdr="' + XDR + '" xmlns:a="' + A + '"><xdr:twoCellAnchor>'
    + '<xdr:from><xdr:col>3</xdr:col><xdr:row>0</xdr:row></xdr:from><xdr:to><xdr:col>6</xdr:col><xdr:row>5</xdr:row></xdr:to>'
    + '<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
    + '<xdr:xfrm/>' + graphic + '</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>');
  book['xl/drawings/_rels/drawing1.xml.rels'] = chartRel;
  return { docx: word, pptx: addChart(deck, 'ppt'), xlsx: addChart(book, 'xl',
    '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>') };
}
