import { EMBEDDED_OFFICE_DIRECTORY } from '../office/embedded-office-artifacts.js';

export interface PdfTextAttachment {
  ordinal: number;
  bytes: number;
  sha256: string;
}

export const textAttachmentName = (name: string) => /\.(?:xml|json|txt|csv|tsv)$/iu.test(name);
export const textAttachmentFile = (item: PdfTextAttachment) => EMBEDDED_OFFICE_DIRECTORY + '/' + item.sha256 + '.txt';

// Attachments are inert source text. Honor an explicit Unicode BOM and leave
// other encodings with an ambiguous or contradictory declaration unmounted.
export function attachmentText(name: string, data: Buffer): string | undefined {
  const encoding = data[0] === 0xff && data[1] === 0xfe ? 'utf-16le'
    : data[0] === 0xfe && data[1] === 0xff ? 'utf-16be' : 'utf-8';
  let text: string;
  try { text = new TextDecoder(encoding, { fatal: true }).decode(data); }
  catch { return; }
  if (!text || /[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f-\u009f]/u.test(text)) return;
  if (/\.xml$/iu.test(name)) {
    const declared = /^\s*<\?xml\b[^?]*?\bencoding\s*=\s*["']([^"']+)["']/iu.exec(text)?.[1]?.toLowerCase();
    if (declared && declared !== encoding && !(declared === 'utf-16' && encoding.startsWith('utf-16'))) return;
  }
  return text.replace(/\r\n?/gu, '\n');
}
