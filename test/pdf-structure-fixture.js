import { PDFDocument, PDFString, PDFName, PDFHexString } from '@cantoo/pdf-lib';

export async function pdfWithStructure({ cycle = false, compressed = true, uriBytes } = {}) {
  const pdf = await PDFDocument.create();
  const c = pdf.context;
  const text = s => PDFHexString.fromText(s);
  const register = object => c.register(c.obj(object));
  const a = pdf.addPage(), b = pdf.addPage(), d = pdf.addPage();
  a.drawText('Tuesday body. See agenda.', { x: 40, y: 700 });
  b.drawText('Second page', { x: 40, y: 700 });
  d.drawText('Third page', { x: 40, y: 700 });
  pdf.catalog.set(PDFName.of('Names'), c.obj({ Dests: { Kids: [register({ Names: [PDFString.of('agenda'), { D: [b.ref, 'XYZ', null, null, null] }] })] } }));
  pdf.catalog.set(PDFName.of('Dests'), c.obj({ legacy: [d.ref, 'Fit'] }));
  const parent = c.obj({ Title: text('会议日程'), Dest: [a.ref, 'Fit'] });
  const first = c.register(parent);
  const last = register({ Title: text('Conclusion'), Dest: 'legacy', ...(cycle && { Next: first }) });
  const child = register({ Title: text('讨论'), A: { S: 'GoTo', D: PDFString.of('agenda') } });
  parent.set(PDFName.of('First'), child);
  parent.set(PDFName.of('Next'), last);
  pdf.catalog.set(PDFName.of('Outlines'), c.obj({ First: first, Last: last }));
  const Rect = [24, 50, 260, 100];
  const note = register({ Subtype: 'Highlight', Rect, T: text('小宋'), Contents: text('Tuesday deadline'), M: PDFString.of('D:20260602') });
  const reply = register({ Subtype: 'Text', Rect, IRT: note, T: text('Kim'), Contents: text('Confirm time') });
  const uri = register({ Subtype: 'Link', Rect, A: { S: 'URI', URI: uriBytes ? PDFHexString.of(uriBytes.toString('hex')) : PDFString.of('https://example.org/Tuesday') } });
  const jump = register({ Subtype: 'Link', Rect, Dest: PDFString.of('agenda') });
  const script = register({ Subtype: 'Link', Rect, A: { S: 'JavaScript', JS: PDFString.of('no-script') } });
  const checkbox = register({ Subtype: 'Widget', Rect, FT: 'Btn', T: text('Complete'), V: 'Yes' });
  const empty = register({ Subtype: 'Widget', Rect, FT: 'Btn', T: text('Other'), V: 'Off' });
  const name = c.obj({ FT: 'Tx', T: text('Party'), V: text('张三') });
  const nameRef = c.register(name);
  const widget = register({ Subtype: 'Widget', Rect, Parent: nameRef, T: text('Name') });
  name.set(PDFName.of('Kids'), c.obj([widget]));
  const password = register({ FT: 'Tx', Ff: 8192, T: text('Password'), V: text('secret-value') });
  const choice = register({ FT: 'Ch', T: text('Options'), V: [text('A'), text('B')] });
  a.node.set(PDFName.of('Annots'), c.obj([note, reply, uri, jump, script]));
  b.node.set(PDFName.of('Annots'), c.obj([checkbox, empty, widget]));
  pdf.catalog.set(PDFName.of('AcroForm'), c.obj({ Fields: [nameRef, checkbox, empty, choice, password] }));
  return Buffer.from(await pdf.save({ useObjectStreams: compressed, updateFieldAppearances: false }));
}

export async function pdfWithAssets() {
  const pdf = await PDFDocument.create();
  const page = pdf.addPage([300, 300]);
  const { default: sharp } = await import('sharp');
  const image = await pdf.embedPng(await sharp({ create: { width: 31, height: 23, channels: 3, background: '#b5235a' } }).png().toBuffer());
  page.drawImage(image, { x: 25, y: 30, width: 180, height: 120 });
  page.drawText('parent', { x: 30, y: 240 });
  const c = pdf.context;
  const child = await pdfWithStructure();
  const file = c.register(c.flateStream(child, { Type: 'EmbeddedFile' }));
  const spec = c.register(c.obj({ Type: 'Filespec', F: PDFString.of('english.pdf'), UF: PDFHexString.fromText('议程.pdf'), EF: { F: file } }));
  const note = c.register(c.obj({ Type: 'Annot', Subtype: 'FileAttachment', Rect: [10, 10, 30, 30], FS: spec }));
  page.node.set(PDFName.of('Annots'), c.obj([note]));
  const { docx } = await import('./word-docx-fixture.js');
  const memo = docx('<w:p><w:r><w:t>Document inside a PDF</w:t></w:r></w:p>');
  await pdf.attach(memo, 'memo.docx');
  await pdf.attach(Buffer.from('hello'), '../unsupported.bin');
  await pdf.attach(Buffer.from('<?xml version="1.0" encoding="UTF-8"?>\r\n<invoice>票据001</invoice>'), 'invoice.xml');
  await pdf.attach(Buffer.from([0xc0, 0x80]), 'invalid.txt');
  return Buffer.from(await pdf.save());
}
