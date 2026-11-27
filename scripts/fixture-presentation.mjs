import { officePackage, officeRelationships, relationships, xmlText } from './fixture-ooxml.mjs';

const presentation = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const partType = 'application/vnd.openxmlformats-officedocument.presentationml';
const namespaces = `xmlns:p="${presentation}" xmlns:a="${drawing}" xmlns:r="${officeRelationships}"`;
const treeBase = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
  + '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
const colorScheme = { dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6', accent1: '4472C4', accent2: 'ED7D31',
  accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47', hlink: '0563C1', folHlink: '954F72' };
const overrideMap = '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>';
const themeFill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';

function theme() {
  const colors = Object.entries(colorScheme).map(([name, color]) => `<a:${name}><a:srgbClr val="${color}"/></a:${name}>`).join('');
  const font = '<a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/>';
  return `<a:theme xmlns:a="${drawing}" name="Integration fixture"><a:themeElements>`
    + `<a:clrScheme name="Fixture colors">${colors}</a:clrScheme>`
    + `<a:fontScheme name="Arial"><a:majorFont>${font}</a:majorFont><a:minorFont>${font}</a:minorFont></a:fontScheme>`
    + `<a:fmtScheme name="Fixture formats"><a:fillStyleLst>${themeFill.repeat(3)}</a:fillStyleLst>`
    + `<a:lnStyleLst>${[9525, 25400, 38100].map(width => `<a:ln w="${width}">${themeFill}</a:ln>`).join('')}</a:lnStyleLst>`
    + `<a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst>`
    + `<a:bgFillStyleLst>${themeFill.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
}

function textPlaceholder(id, role, text, y, height, size) {
  const bullet = role === 'body' ? '<a:pPr marL="250000" indent="-175000"><a:buChar char="•"/></a:pPr>' : '';
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${role}"/><p:cNvSpPr/><p:nvPr><p:ph type="${role}" idx="${id - 2}"/></p:nvPr></p:nvSpPr>`
    + `<p:spPr><a:xfrm><a:off x="900000" y="${y}"/><a:ext cx="10000000" cy="${height}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>`
    + `<p:txBody><a:bodyPr/><a:lstStyle/><a:p>${bullet}<a:r><a:rPr lang="en-US" sz="${size}"><a:latin typeface="Arial"/></a:rPr>`
    + `<a:t>${xmlText(text)}</a:t></a:r></a:p></p:txBody></p:sp>`;
}

function slideTree(title, body) {
  return `${treeBase}${textPlaceholder(2, 'title', title, 800000, 1000000, 4000)}${textPlaceholder(3, 'body', body, 2300000, 700000, 2400)}`;
}

export function fixturePresentation(slides) {
  const main = 'ppt/presentation.xml';
  const master = 'slideMasters/slideMaster1.xml', layout = 'slideLayouts/slideLayout1.xml', themePart = 'theme/theme1.xml';
  const slideIds = slides.map((_, index) => `<p:sldId id="${index + 256}" r:id="rId${index + 2}"/>`).join('');
  const slideRelationships = slides.map((_, index) => [`rId${index + 2}`, 'slide', `slides/slide${index + 1}.xml`]);
  const parts = {
    [main]: `<p:presentation ${namespaces}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>`
      + `<p:sldIdLst>${slideIds}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000" type="screen16x9"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
    'ppt/_rels/presentation.xml.rels': relationships([['rId1', 'slideMaster', master], ...slideRelationships]),
    [`ppt/${master}`]: `<p:sldMaster ${namespaces}><p:cSld><p:spTree>${treeBase}</p:spTree></p:cSld>`
      + '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3"'
      + ' accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
      + '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>',
    'ppt/slideMasters/_rels/slideMaster1.xml.rels': relationships([['rId1', 'slideLayout', `../${layout}`], ['rId2', 'theme', `../${themePart}`]]),
    [`ppt/${layout}`]: `<p:sldLayout ${namespaces} type="obj" preserve="1"><p:cSld name="Title and content"><p:spTree>${slideTree('', '')}</p:spTree></p:cSld>${overrideMap}</p:sldLayout>`,
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels': relationships([['rId1', 'slideMaster', `../${master}`]]),
    [`ppt/${themePart}`]: theme(),
  };
  const types = { [main]: `${partType}.presentation.main+xml`, [`ppt/${master}`]: `${partType}.slideMaster+xml`,
    [`ppt/${layout}`]: `${partType}.slideLayout+xml`, [`ppt/${themePart}`]: 'application/vnd.openxmlformats-officedocument.theme+xml' };
  slides.forEach(({ title, body, hidden }, index) => {
    const name = `slide${index + 1}.xml`, part = `ppt/slides/${name}`;
    parts[part] = `<p:sld ${namespaces}${hidden ? ' show="0"' : ''}><p:cSld><p:spTree>${slideTree(title, body)}</p:spTree></p:cSld>${overrideMap}</p:sld>`;
    parts[`ppt/slides/_rels/${name}.rels`] = relationships([['rId1', 'slideLayout', `../${layout}`]]);
    types[part] = `${partType}.slide+xml`;
  });
  return officePackage(main, parts, types);
}
