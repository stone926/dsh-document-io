import { A, C, MC, P, R } from '../dist/pptx/pptx-xml.js';
import { embeddedStream } from './embedded-equation-fixture.js';
import { relationships, zip } from './word-docx-fixture.js';

const MAIN = 'deck/source.xml';
export const SLIDE = 'deck/slides/first.xml';
const NS = `xmlns:p="${P}" xmlns:r="${R}" xmlns:a="${A}" xmlns:mc="${MC}" xmlns:v="urn:schemas-microsoft-com:vml"`;
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAMAAAACCAIAAAASFvFNAAAACXBIWXMAAAPoAAAD6AG1e1JrAAAAEklEQVQImWP4z8AAQVDqPwMDAEHSBfsYFwTiAAAAAElFTkSuQmCC', 'base64');
const preview = '<p:pic><p:nvPicPr><p:cNvPr id="99" name="Saved preview"/></p:nvPicPr><p:blipFill><a:blip r:embed="image"/></p:blipFill></p:pic>';
const pos = id => `<a:off x="100" y="${id * 300}"/><a:ext cx="1000" cy="200"/>`;
export const frame = (id, data) => `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Embedded object"/></p:nvGraphicFramePr>
  <p:xfrm>${pos(id)}</p:xfrm><a:graphic><a:graphicData>${data}</a:graphicData></a:graphic></p:graphicFrame>`;
export const object = (rid, prog, { saved = false, icon = false, link = false } = {}) =>
  `<p:oleObj r:id="${rid}" progId="${prog}"${icon ? ' showAsIcon="1"' : ''}>${link ? '<p:link/>' : '<p:embed/>'}${saved ? preview : ''}</p:oleObj>`;
export const oleRelation = (id, target = `../embeddings/${id}.bin`) => [id, `${R}/oleObject`, target];
const title = '<p:sp><p:nvSpPr><p:cNvPr id="1" name="Text"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
  + `<p:spPr><a:xfrm>${pos(1)}</a:xfrm></p:spPr><p:txBody><a:p><a:r><a:t>Before</a:t></a:r></a:p></p:txBody></p:sp>`;

export function olePresentation(slide, relations, embeddings) {
  return oleDeck([{ content: slide, relations }], embeddings);
}

export function oleDeck(slides, embeddings) {
  const parts = Object.create(null), slideIds = [], slideRelations = [];
  for (const [index, slide] of slides.entries()) {
    const name = index === 0 ? 'first' : `slide${index + 1}`;
    const id = `s${index + 1}`;
    slideIds.push(`<p:sldId id="${256 + index}" r:id="${id}"/>`);
    slideRelations.push([id, `${R}/slide`, `slides/${name}.xml`]);
    parts[`deck/slides/${name}.xml`] = slide.raw
      ?? `<p:sld ${NS}><p:cSld><p:spTree>${slide.content}${title}</p:spTree></p:cSld></p:sld>`;
    parts[`deck/slides/_rels/${name}.xml.rels`] = relationships([...slide.relations, ['image', `${R}/image`, '../media/saved.png']]);
  }
  return zip({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Override PartName="/${MAIN}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>`,
    '_rels/.rels': relationships([['main', `${R}/officeDocument`, MAIN]]),
    [MAIN]: `<p:presentation ${NS}><p:sldIdLst>${slideIds.join('')}</p:sldIdLst></p:presentation>`,
    'deck/_rels/source.xml.rels': relationships(slideRelations),
    ...parts,
    'deck/media/saved.png': PNG,
    ...Object.fromEntries(Object.entries(embeddings).map(([id, data]) => [`deck/embeddings/${id}.bin`, data])),
  });
}

function uint(value) {
  const bytes = Buffer.alloc(4);
  bytes.writeUInt32LE(value);
  return bytes;
}

export function namedOlePackage(payload, originalFilename, { unicode = true, ansiPath = 'C:\\source files\\legacy-name.docx',
  label = 'Custom caption', tempPath = 'C:\\temp\\saved.tmp', sizeDelta = 0 } = {}) {
  const ansi = value => Buffer.concat([Buffer.from(value, 'latin1'), Buffer.alloc(1)]);
  const ansiTemp = ansi(tempPath);
  const wide = value => Buffer.concat([uint(value.length), Buffer.from(value, 'utf16le')]);
  const names = unicode ? Buffer.concat([wide(tempPath), wide(label), wide(`C:\\source files\\${originalFilename}`)]) : Buffer.alloc(2);
  const native = Buffer.concat([Buffer.from([2, 0]), ansi(label), ansi(ansiPath), Buffer.from([0, 0, 3, 0]),
    uint(ansiTemp.length), ansiTemp, uint(payload.length), payload, names]);
  return embeddedStream('\x01Ole10Native', Buffer.concat([uint(native.length + sizeDelta), native]));
}

export function ooxml(part, contentType, xml, extra = {}) {
  return zip({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.${contentType}+xml"/></Types>`,
    '_rels/.rels': relationships([['main', `${R}/officeDocument`, part]]),
    [part]: xml,
    ...extra,
  });
}

export function chartWorkbook({ includeCache = true, chartRelationship = 'chart' } = {}) {
  const S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
  const title = 'Quarterly revenue';
  const sheet = 'Revenue Chart';
  const values = includeCache ? '<c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>5</c:v></c:pt><c:pt idx="1"><c:v>8</c:v></c:pt></c:numLit>' : '';
  const chart = `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart>
    <c:title><c:tx><c:rich><a:p><a:r><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea><c:barChart><c:ser><c:tx><c:v>Revenue</c:v></c:tx>
    <c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt></c:strLit></c:cat>
    <c:val>${values}</c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
  const bytes = ooxml('xl/workbook.xml', 'spreadsheetml.sheet.main',
    `<workbook xmlns="${S}" xmlns:r="${R}"><sheets><sheet name="${sheet}" sheetId="1" r:id="sheet"/></sheets></workbook>`, {
      'xl/_rels/workbook.xml.rels': relationships([['sheet', `${R}/chartsheet`, 'chartsheets/sheet1.xml']]),
      'xl/chartsheets/sheet1.xml': `<chartsheet xmlns="${S}" xmlns:r="${R}"><drawing r:id="draw"/></chartsheet>`,
      'xl/chartsheets/_rels/sheet1.xml.rels': relationships([['draw', `${R}/drawing`, '../drawings/drawing1.xml']]),
      'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:c="${C}" xmlns:r="${R}">
        <xdr:absoluteAnchor><xdr:graphicFrame><a:graphic><a:graphicData uri="${C}"><c:chart r:id="source"/></a:graphicData>
        </a:graphic></xdr:graphicFrame></xdr:absoluteAnchor></xdr:wsDr>`,
      'xl/drawings/_rels/drawing1.xml.rels': relationships([['source', `${R}/${chartRelationship}`, '../charts/chart1.xml']]),
      'xl/charts/chart1.xml': chart,
    });
  return { bytes, chart: Buffer.from(chart), sheet, title };
}
