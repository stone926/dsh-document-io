import { escapeHtml } from '../resource-projection-utils.js';
import { escapePortableMarkdown, preformattedHtml } from '../portable-text.js';
import { renderPdfInlineStyles, validPdfInlineStyles } from './pdf-native-inline-styles.js';
import { pdfSourceLines } from './pdf-native-source.js';

interface Mapping {
  page: number;
  origin?: string;
  rules?: string[];
  sourceLine?: unknown;
  inlineStyles?: unknown;
}

export function pdfPortableText(format: 'html' | 'markdown', title: string, lines: readonly string[],
  mappings: readonly Mapping[], pages: readonly { page: number; text: string }[]): string {
  const raw = new Map(pages.map(p => [p.page, p.text]));
  let previous: number | undefined, source: string[] = [];
  const output = lines.map((line, index) => {
    const mapping = mappings[index]!;
    const { sourceLine, inlineStyles } = mapping;
    if (mapping.origin === 'source' && typeof sourceLine === 'number' && mapping.rules?.includes('inline-style-annotation')) {
      if (previous !== mapping.page) {
        previous = mapping.page;
        source = pdfSourceLines(raw.get(previous) ?? '');
      }
      // Only regenerate markup from verified offsets on the original line.
      // A split, reordered or transformed line keeps its escaped reading.
      const text = source[sourceLine - 1];
      if (text && validPdfInlineStyles(inlineStyles, text)
        && (format === 'html' || inlineStyles.some(s => s.kind === 'underDot'))
        && renderPdfInlineStyles(text, inlineStyles).text === line) {
        return renderPdfInlineStyles(text, inlineStyles, [], escapeHtml).text;
      }
    }
    return format === 'html' ? escapeHtml(line) : escapePortableMarkdown(line);
  });
  const body = output.join('\n') + (output.length ? '\n' : '');
  return format === 'html' ? preformattedHtml(body, title) : body;
}
