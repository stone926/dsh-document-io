import type { ContentBlock } from '@deepseek-ai/dsh-llm';
import type { ImageAttachmentRef } from '@deepseek-ai/dsh-attachment';
import { AttachmentId } from '@deepseek-ai/dsh-attachment';
import type { ImageReadResult } from '../resource-types.js';
import { escapeLine, quote } from './escape.js';
import { noteText } from './notes.js';
import { parseResourceUri } from '../resource-uri.js';

function docioImageText(value: ImageReadResult): string {
  const label = value.label;
  const parts = [escapeLine(label.format)];
  if (label.unitKind) parts.push(label.unitKind);
  if (label.index !== undefined) parts.push(String(label.index));
  if (label.total !== undefined) parts.push('of', String(label.total));
  if (label.sheet !== undefined) parts.push(quote(label.sheet, 60));
  if (label.range !== undefined) parts.push('range', escapeLine(label.range));
  const evidence = value.source.revisionRoot ? value.source.revisionRoot + parseResourceUri(value.resourceUri).route : value.resourceUri;
  const header = '(' + parts.join(' ') + ', ' + label.evidence + '; ' + escapeLine(evidence) + ')';
  const notes = value.notes.flatMap(note => {
    const text = noteText(note);
    return text ? ['(Note: ' + escapeLine(text) + ')'] : [];
  });
  const envelope = [
    '<path>' + escapeLine(value.source.displayPath, { embedded: true }) + '</path>', '<type>image</type>',
    '<content>', header, ...notes, '</content>',
  ];
  if (envelope.some(line => /[\r\n\u2028\u2029]/u.test(line))) {
    throw new TypeError('Image presentation contains an unescaped line boundary.');
  }
  return envelope.join('\n');
}

export function docioImageContent(value: ImageReadResult): ContentBlock[] {
  const image = value.image;
  return [
    { type: 'text', text: docioImageText(value) },
    {
      type: 'image',
      attachment: {
        attachmentId: AttachmentId(image.attachmentRef),
        mediaType: image.mimeType,
        bytes: image.bytes,
        width: image.width,
        height: image.height,
        ...(image.name ? { name: image.name } : {}),
        ...(image.originalDimensions ? { originalDimensions: image.originalDimensions } : {}),
      },
    },
  ];
}
