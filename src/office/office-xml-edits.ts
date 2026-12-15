import { workbookFailures, xlsxCorrupt, xlsxTooLarge } from '../xlsx/xlsx-budget.js';
import type { WorkbookBudget } from '../xlsx/xlsx-budget.js';
import { xmlEncoding } from '../xml-feed.js';
import { parseXlsxXml } from '../xlsx/xlsx-xml.js';
import type { XlsxXmlTag } from '../xlsx/xlsx-xml.js';
import type { XlsxZip } from '../xlsx/xlsx-zip.js';

export interface XmlToken { start: number; end: number; tag: XlsxXmlTag }

const escape: Record<string, string> = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', '\r': '&#13;', '\n': '&#10;', '\t': '&#9;' };

export function officeOpenTag(tag: XlsxXmlTag, changes: Record<string, string | null>) {
  const attributes = new Map(Object.values(tag.attributes).map(({ name, value }) => [name, value]));
  for (const [name, value] of Object.entries(changes)) {
    if (value === null) attributes.delete(name);
    else attributes.set(name, value);
  }
  const fields = [...attributes].map(([key, value]) => ` ${key}="${value.replace(/[&<>"\r\n\t]/g, char => escape[char]!)}"`).join('');
  return `<${tag.name}${fields}${tag.isSelfClosing ? '/>' : '>'}`;
}

export async function editOfficeXml(archive: XlsxZip, part: string, budget: WorkbookBudget,
  visit: (event: 'open' | 'close', token: XmlToken, replace: (start: number, end: number, text: string) => void) => void,
  signal?: AbortSignal): Promise<Buffer | undefined> {
  const bytes = archive.readSync(part, budget.remaining('xmlBytes'));
  const encoding = xmlEncoding(bytes.subarray(0, 4), workbookFailures);
  let xml: string;
  try { xml = new TextDecoder(encoding, { fatal: true }).decode(bytes); }
  catch { return xlsxCorrupt('Office package contains invalid XML character encoding.'); }
  const edits: { start: number; end: number; text: string }[] = [];
  const replace = (start: number, end: number, text: string) => {
    if (start < 0 || end < start || end > xml.length) xlsxCorrupt('Office XML edit has invalid source coordinates.');
    if (edits.length >= budget.maxObjects) xlsxTooLarge('Office XML edits exceed their object budget. Choose a smaller range.');
    edits.push({ start, end, text });
  };
  const notify = (event: 'open' | 'close', tag: XlsxXmlTag, end: number) => {
    const start = xml.lastIndexOf('<', end - 1);
    if (start < 0 || xml[end - 1] !== '>') return xlsxCorrupt('Office XML tag has invalid source coordinates.');
    visit(event, { start, end, tag }, replace);
  };
  const chunks = async function* () {
    for (let offset = 0; offset < bytes.length; offset += 65536) yield bytes.subarray(offset, offset + 65536);
  };
  await parseXlsxXml(chunks(), budget, { open: (tag, end) => notify('open', tag, end), close: (tag, end) => notify('close', tag, end) }, signal);
  if (!edits.length) return undefined;
  edits.sort((a, b) => a.start - b.start || a.end - b.end);
  const segments: string[] = [];
  let offset = 0;
  for (const { start, end, text } of edits) {
    if (start < offset) xlsxCorrupt('Office XML edits overlap.');
    segments.push(xml.slice(offset, start), text);
    offset = end;
  }
  segments.push(xml.slice(offset));
  const content = segments.join('');
  const bom = encoding === 'utf-8' ? bytes.subarray(0, 3).equals(Buffer.from([0xef, 0xbb, 0xbf]))
    : bytes[0] === 0xff && bytes[1] === 0xfe || bytes[0] === 0xfe && bytes[1] === 0xff;
  const output = Buffer.from((bom ? '\ufeff' : '') + content, encoding === 'utf-8' ? 'utf8' : 'utf16le');
  return encoding === 'utf-16be' ? output.swap16() : output;
}
