import { createHash } from 'node:crypto';
import { DEFAULT_CONFIG, nonnegativeConfigValue } from './config.js';
import { chooseEmbeddedSemanticName, detectEmbeddedDocumentPayload, isStandaloneBiffChart } from './embedded-document-payload.js';
import type { WordBuildLimits } from './word-graph-build.js';
import type { WordGraphBuilder } from './word-graph-builder.js';
import type { WordPackage } from './word-package.js';
import type { WordEmbeddedDocumentInfo } from './word-types.js';

const NAMED_ENTITIES: Readonly<Record<string, string>> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  nbsp: ' ',
  ndash: '–',
  mdash: '—',
  hellip: '…',
  copy: '©',
  reg: '®',
  trade: '™',
};

function decodeHtmlEntities(input: string): string {
  return input.replace(/&(?:#(\d{1,7})|#x([0-9a-fA-F]{1,6})|([a-zA-Z]{2,12}));/gu, (match, dec, hex, name) => {
    if (dec) {
      const cp = Number.parseInt(dec, 10);
      return cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : match;
    }
    if (hex) {
      const cp = Number.parseInt(hex, 16);
      return cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : match;
    }
    return name ? (NAMED_ENTITIES[name.toLowerCase()] ?? match) : match;
  });
}

export function extractStaticHtmlText(html: string, maxChars: number): string {
  // Strip active/non-content elements and HTML comments completely.
  let cleaned = html
    .replace(/<!--[\s\S]*?-->/gu, '')
    .replace(/<(script|style|noscript|iframe|object|embed|svg|template|head)\b[^>]*>[\s\S]*?<\/\1>/giu, '')
    .replace(/<(script|style|noscript|iframe|object|embed|svg|template)\b[^>]*\/?>/giu, '');

  // Convert structural tags to deterministic plain-text breaks and cell separators.
  cleaned = cleaned
    .replace(/<br\s*\/?>/giu, '\n')
    .replace(/<\/?(?:p|div|section|article|header|footer|aside|main|nav|blockquote|pre|hr|ul|ol|dl|table|thead|tbody|tfoot|tr|h[1-6])\b[^>]*>/giu, '\n')
    .replace(/<li\b[^>]*>/giu, '\n- ')
    .replace(/<\/(?:td|th)\s*>/giu, ' | ')
    .replace(/<[^>]+>/gu, '');

  const decoded = decodeHtmlEntities(cleaned);
  const lines = decoded
    .split(/\r\n?|\n/gu)
    .map(line => line.replace(/[ \t\f\v]+/gu, ' ').replace(/\s*\|\s*$/u, '').trim())
    .filter(Boolean);

  let text = lines.join('\n');
  if (text.length > maxChars) {
    text = text.slice(0, maxChars).trimEnd();
  }
  return text;
}

function classifyAltChunkKind(part: string, contentType: string | undefined): 'html' | 'text' | 'docx' | undefined {
  const ct = (contentType ?? '').toLowerCase();
  const lower = part.toLowerCase();
  if (ct.includes('text/html') || ct.includes('xhtml') || /\.(?:html?|xhtml)$/u.test(lower)) return 'html';
  if (ct.includes('text/plain') || lower.endsWith('.txt')) return 'text';
  if (ct.includes('wordprocessingml.document') || lower.endsWith('.docx')) return 'docx';
  return undefined;
}

export async function materializeWordAltChunks(
  pkg: WordPackage,
  builder: WordGraphBuilder,
  limits: WordBuildLimits,
): Promise<void> {
  const maxBytes = nonnegativeConfigValue(limits.maxAltChunkBytes, DEFAULT_CONFIG.maxAltChunkBytes);
  if (maxBytes === 0) return;

  for (const object of builder.objects) {
    const part = typeof object.attributes.altChunkPart === 'string' ? object.attributes.altChunkPart : undefined;
    if (!part || object.attributes.external === true) continue;
    const partInfo = pkg.partMap.get(part);
    if (!partInfo || partInfo.bytes === 0 || partInfo.bytes > maxBytes) continue;
    const kind = classifyAltChunkKind(part, partInfo.contentType ?? undefined);
    if (!kind) continue;

    let raw: Buffer;
    try {
      raw = pkg.bytesSync(part);
    } catch {
      continue;
    }
    if (!raw.length || raw.length > maxBytes) continue;

    const clearUnsupportedIssue = () => {
      for (let i = builder.issues.length - 1; i >= 0; i--) {
        const issue = builder.issues[i]!;
        if (issue.sourceId === object.sourceId && issue.code === 'ALTCHUNK_UNSUPPORTED') {
          builder.issues.splice(i, 1);
        }
      }
    };

    if (kind === 'text' || kind === 'html') {
      const maxTextChars = Math.min(limits.maxXmlTextChars ?? DEFAULT_CONFIG.maxXmlTextChars, maxBytes);
      const rawStr = raw.toString('utf8');
      const extracted = kind === 'html'
        ? extractStaticHtmlText(rawStr, maxTextChars)
        : rawStr.replace(/\r\n?/gu, '\n').trim().slice(0, maxTextChars);
      if (!extracted) continue;
      builder.usedParts.add(part);
      clearUnsupportedIssue();
      object.attributes.disposition = 'represented';
      object.attributes.altChunkKind = kind;
      object.attributes.altChunkExtractedChars = extracted.length;
      builder.representation(object, extracted);
      continue;
    }

    if (kind === 'docx') {
      try {
        const detected = await detectEmbeddedDocumentPayload(raw, { ...DEFAULT_CONFIG, maxInputBytes: maxBytes });
        if (!detected || isStandaloneBiffChart(detected) || detected.format !== 'docx') continue;
        const sha256 = createHash('sha256').update(detected.data).digest('hex');
        const semanticName = chooseEmbeddedSemanticName({
          format: 'docx',
          digest: sha256,
          originalFilename: detected.originalFilename,
          documentTitle: detected.documentTitle,
        });
        const docInfo: WordEmbeddedDocumentInfo = {
          format: 'docx',
          part,
          sha256,
          bytes: detected.data.length,
          ...(detected.documentTitle ? { documentTitle: detected.documentTitle } : {}),
          semanticName,
        };
        builder.usedParts.add(part);
        clearUnsupportedIssue();
        object.attributes.disposition = 'represented';
        object.attributes.altChunkKind = 'docx';
        object.attributes.embeddedDocument = docInfo;
        builder.representation(object, `[embedded DOCX altChunk: ${semanticName}]`);
      } catch {
        // Leave ALTCHUNK_UNSUPPORTED in place if nested DOCX fails validation.
      }
    }
  }
}
