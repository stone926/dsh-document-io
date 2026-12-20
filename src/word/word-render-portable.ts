import { portableChart } from '../office/chart-reading.js';
import { emphasisCss } from '../text-emphasis.js';
import { lineRange } from '../reading-facts.js';
import type { LineRange } from '../resource-types.js';
import { markdownTableCell, markdownTableRow, markdownTableSeparator } from '../table-semantics.js';
import {
  html, integer, newFlow, resolveLink, resolveSegmentText, resourceLinkUris, resourceMarkerNote,
  type Context, type Segment, type UriResolver, type WordProjectedBlock, type WordProjectedDocument,
  type WordProjectedTable,
} from './word-projection-core.js';
import { scriptSegments } from './word-inline-styles.js';
import { projectWordBlocks, projectWordTable } from './word-projection-model.js';
import { renderWordTableFlow } from './word-render-text.js';
import type { WordObject } from './word-types.js';

const markdownText = (text: string) => text.replace(/([\\`*\[\]<>|])/g, '\\$1');

function safeMarkdownListMarker(marker: string): string {
  const escaped = markdownText(marker);
  if (/^(?:[#+\->]|={3,}|_{3,})/u.test(escaped)) return `\\${escaped}`;
  return escaped;
}

const HIGHLIGHT_CSS: Readonly<Record<string, string>> = {
  yellow: '#ffff00',
  green: '#00ff00',
  cyan: '#00ffff',
  magenta: '#ff00ff',
  blue: '#0000ff',
  red: '#ff0000',
  darkBlue: '#000080',
  darkCyan: '#008080',
  darkGreen: '#008000',
  darkMagenta: '#800080',
  darkRed: '#800000',
  darkYellow: '#808000',
  darkGray: '#808080',
  lightGray: '#c0c0c0',
  black: '#000000',
  white: '#ffffff',
};

function decorationHtml(tag: NonNullable<Segment['decorationTag']>) {
  const element = tag.kind === 'underline' ? 'u'
    : tag.kind === 'strike' ? 's'
    : tag.kind === 'highlight' ? 'mark'
    : tag.kind === 'bold' ? 'strong'
    : tag.kind === 'italic' ? 'em'
    : 'span';
  if (tag.closing) return `</${element}>`;
  if (tag.kind === 'bold' || tag.kind === 'italic') return `<${element}>`;
  const styles: string[] = tag.preserveWhitespace ? ['white-space:pre-wrap'] : [];
  if (tag.kind === 'color') {
    styles.push(`color:${tag.style}`);
    return `<span data-color="${html(tag.style)}" style="${html(styles.join(';'))}">`;
  }
  if (tag.kind === 'highlight') {
    const bg = HIGHLIGHT_CSS[tag.style];
    if (bg) styles.push(`background-color:${bg}`);
    return `<mark data-highlight="${html(tag.style)}"${styles.length ? ` style="${html(styles.join(';'))}"` : ''}>`;
  }
  if (tag.kind === 'emphasis') {
    styles.push(...emphasisCss(tag.style, tag.language));
    return `<span data-emphasis="${html(tag.style)}"${tag.language ? ` lang="${html(tag.language)}"` : ''}${styles.length ? ` style="${html(styles.join(';'))}"` : ''}>`;
  }
  const style = tag.style === 'double' ? 'double' : /wave|wavy/i.test(tag.style) ? 'wavy' : /dot/i.test(tag.style) ? 'dotted' : /dash/i.test(tag.style) ? 'dashed' : 'solid';
  if (tag.style !== 'single') styles.push(`text-decoration-style:${style}`);
  return `<${element}${tag.style !== 'single' ? ` data-style="${html(tag.style)}"` : ''}${styles.length ? ` style="${styles.join(';')}"` : ''}>`;
}

function portableSegment(segment: Segment, rebuiltListOwner?: string) {
  return segment.structural !== 'heading' && (segment.structural !== 'list' || segment.ids.at(-1) !== rebuiltListOwner);
}

function resolvedReferencePairs(ctx: Context, uri?: UriResolver): { href: string; label: string }[] {
  const pairs: { href: string; label: string }[] = [];
  const seen = new Set<string>();
  for (const reference of ctx.refs.values()) {
    if (reference.status !== 'available') continue;
    const route = ctx.refRoutes.get(reference.uri);
    const href = route && uri ? uri(route) : reference.uri;
    if (seen.has(href)) continue;
    seen.add(href);
    pairs.push({ href, label: reference.label ?? 'Source' });
  }
  return pairs;
}

function generatedHtml(input: Segment[], ctx: Context, uri?: UriResolver, rebuiltListOwner?: string, normalized = false): string {
  const items = normalized ? input : scriptSegments(input);
  return items.filter(segment => portableSegment(segment, rebuiltListOwner)).map(segment => {
    if (segment.tableBlock) {
      const nested = segment.tableBlock.table ?? projectWordTable(ctx.objects.get(segment.tableBlock.sourceId)!, ctx, new Set(segment.tableBlock.ancestors));
      return renderWordHtmlTable(nested, ctx, uri);
    }
    if (segment.chart) return [...portableChart(segment.chart, 'html')].join('');
    if (segment.diagram === 'mermaid') {
      const code = segment.text.trim().split('\n').slice(1, -1).join('\n');
      return `<pre><code class="language-mermaid">${html(code)}</code></pre>`;
    }
    if (segment.resourceLink) {
      const link = resolveLink(segment.resourceLink, uri);
      const bind = ctx.htmlReferences;
      if (link.kind === 'preview') {
        const preview = `<img src="${html(link.uri)}" alt="${html(link.saved ?? link.title)}">`;
        if (link.saved) {
          const text = link.title === link.saved ? '' : ' ' + html(link.title);
          const linked = `<a href="${html(link.data)}">${preview}${text}</a>`;
          return bind?.(linked, [link.uri, link.data]) ?? linked;
        }
        const label = link.diagnostic ? 'Unresolved content' : 'Source details';
        const data = `<a href="${html(link.data)}">${label}</a>`;
        return (bind?.(preview, [link.uri]) ?? preview) + (bind?.(data, [link.data]) ?? data);
      }
      const title = link.kind === 'story' ? '' : ` title="${html(link.title)}"`;
      const markup = `<a href="${html(link.uri)}"${title}>${html(segment.text)}</a>`;
      return bind?.(markup, resourceLinkUris(segment.resourceLink, uri)) ?? markup;
    }
    if (segment.decorationTag) return decorationHtml(segment.decorationTag);
    if (segment.scriptGroup) {
      return `<${segment.scriptGroup === 'super' ? 'sup' : 'sub'}>${segment.scriptParts ? generatedHtml(segment.scriptParts, ctx, uri, undefined, true) : html(segment.text.slice(2, -1))}</${segment.scriptGroup === 'super' ? 'sup' : 'sub'}>`;
    }
    const rawText = resolveSegmentText(segment, ctx, uri);
    if (!segment.generated) {
      const body = html(rawText).replace(/\n/g, '<br>');
      return segment.externalHref ? `<a href="${html(segment.externalHref)}">${body}</a>` : body;
    }
    let text = html(rawText);
    for (const { href } of resolvedReferencePairs(ctx, uri)) {
      const escaped = html(href);
      if (!text.includes(escaped)) continue;
      const markup = `<a href="${escaped}">${escaped}</a>`;
      text = text.split(escaped).join(ctx.htmlReferences?.(markup, [href]) ?? markup);
    }
    return text.replace(/\n/g, '<br>');
  }).join('');
}

function renderWordHtmlTable(table: WordProjectedTable, ctx: Context, uri?: UriResolver): string {
  if (table.unsupportedChild || table.ambiguousMerge) {
    const flow = newFlow();
    const bind = ctx.htmlReferences;
    if (bind) flow.referenceLines = new Map();
    renderWordTableFlow(table, ctx, flow, uri);
    const ids = new Set(flow.spans.map(span => span.sourceId));
    const resources = [...ctx.resourceMarkers.values()].filter(segment => segment.ids.some(id => ids.has(id)));
    const lines = bind ? flow.lines.map((line, index) => bind(html(line), flow.referenceLines!.get(index + 1) ?? [])).join('\n')
      : html(flow.lines.join('\n'));
    return `<pre>${lines}</pre>` + (resources.length
      ? `<aside>${resources.map(segment => generatedHtml([segment], ctx, uri, undefined, true)).join('<br>')}</aside>` : '');
  }
  const rows = new Map<unknown, string[]>();
  const nextStack = new Set(table.stack);
  for (const cell of table.cells) {
    const attr = cell.object.attributes;
    if (!rows.has(attr.row)) rows.set(attr.row, []);
    if (cell.continuation) continue;
    const cellBlocks = cell.blocks ??= projectWordBlocks(cell.object.childIds, ctx, nextStack);
    const content = renderWordHtmlBlocks(cellBlocks, ctx, uri);
    rows.get(attr.row)!.push(`<td rowspan="${Number(attr.rowSpan ?? 1)}" colspan="${Number(attr.columnSpan ?? attr.colSpan ?? 1)}">${content}</td>`);
  }
  return `<table>${[...rows.values()].map(cells => `<tr>${cells.join('')}</tr>`).join('')}</table>`;
}

function renderTaggedHtml(tag: string, parts: Segment[], ctx: Context, uri?: UriResolver): string {
  let result = '', inline: Segment[] = [];
  const flush = () => {
    const content = generatedHtml(inline, ctx, uri);
    if (content.trim()) result += `<${tag}>${content}</${tag}>`;
    inline = [];
  };
  for (const part of parts) {
    if (part.tableBlock || part.chart || part.diagram) {
      flush();
      const body = generatedHtml([part], ctx, uri);
      result += part.diagram === 'text' ? `<p>${body.replace(/^(?:<br>)+|(?:<br>)+$/gu, '')}</p>` : body;
    }
    else inline.push(part);
  }
  flush();
  return result;
}

export function renderWordHtmlBlocks(blocks: readonly WordProjectedBlock[], ctx: Context, uri?: UriResolver): string {
  let result = '';
  let list: { key: string; tag: string } | undefined;
  const close = () => { if (list) { result += `</${list.tag}>`; list = undefined; } };
  for (const block of blocks) {
    if (block.kind === 'list-item') {
      const tag = block.ordered ? 'ol' : 'ul';
      if (list?.key !== block.listKey) {
        close();
        list = { key: block.listKey, tag };
        result += `<${tag}${tag === 'ol' && block.start !== undefined ? ` start="${block.start}"` : ''} data-level="${block.level}">`;
      }
      const markerText = block.marker.kind === 'resolved' ? block.marker.text : '';
      const suppressMarker = block.marker.kind === 'resolved' || block.marker.kind === 'unresolved' || block.marker.kind === 'empty';
      result += `<li data-source-marker="${html(markerText)}"${suppressMarker ? ' style="list-style-type:none"' : ''}>${markerText ? `<span class="source-list-marker">${html(markerText)}</span> ` : ''}${generatedHtml(block.parts, ctx, uri, block.object.sourceId)}</li>`;
      continue;
    }
    close();
    if (block.kind === 'heading') {
      result += renderTaggedHtml(`h${block.level}`, block.parts, ctx, uri);
    } else if (block.kind === 'paragraph') {
      result += renderTaggedHtml('p', block.parts, ctx, uri);
    } else if (block.kind === 'table') {
      result += renderWordHtmlTable(block.table, ctx, uri);
    } else if (block.kind === 'field-scope') {
      result += block.paragraphs.map(parts => `<p>${generatedHtml(parts, ctx, uri)}</p>`).join('');
    } else {
      result += generatedHtml(block.parts, ctx, uri);
    }
  }
  close();
  return result;
}

export function renderWordHtml(doc: WordProjectedDocument, ctx: Context, uri?: UriResolver): string {
  let markup = renderWordHtmlBlocks(doc.blocks, ctx, uri);
  const notes = doc.occurrences.filter(({ segment }) => resourceMarkerNote(segment));
  if (notes.length) {
    markup += '<aside><h2>Object notes</h2><ul>'
      + notes.map(({ segment }) => `<li>${html(segment.text)}: ${html(resourceMarkerNote(segment)!)}</li>`).join('')
      + '</ul></aside>';
  }
  return markup;
}

export function htmlWithReferences(object: WordObject, ctx: Context) {
  const targets: (readonly string[])[] = [];
  const htmlReferences = (markup: string, uris: readonly string[]) => {
    if (!markup || !uris.length) return markup;
    const index = targets.push(uris) - 1;
    return `<@${index}>${markup}</@${index}>`;
  };
  const annotatedCtx: Context = { ...ctx, htmlReferences, portable: true };
  const blocks = projectWordBlocks([object.sourceId], annotatedCtx);
  const annotated = renderWordHtmlBlocks(blocks, annotatedCtx);
  const printed = new Map<string, LineRange[]>();
  const starts: number[] = [];
  let line = 1;
  let previousWasCr = false;
  const markup = annotated.replace(/<(\/?)@(\d+)>|\r|\n|[^<\r\n]+|</g, (text, end, index) => {
    if (index !== undefined) {
      const id = Number(index);
      if (end) {
        const range = lineRange(starts[id]!, line);
        for (const targetUri of targets[id]!) {
          const ranges = printed.get(targetUri);
          if (ranges) ranges.push(range);
          else printed.set(targetUri, [range]);
        }
      } else {
        starts[id] = line;
      }
      return '';
    }
    if (text === '\r' || text === '\n' && !previousWasCr) line++;
    previousWasCr = text === '\r';
    return text;
  });
  return { markup, printed };
}

function generatedMarkdown(input: Segment[], ctx: Context, uri?: UriResolver, rebuiltListOwner?: string, normalized = false): string {
  const items = normalized ? input : scriptSegments(input);
  return items.filter(segment => portableSegment(segment, rebuiltListOwner)).map(segment => {
    if (segment.tableBlock) {
      const nested = segment.tableBlock.table ?? projectWordTable(ctx.objects.get(segment.tableBlock.sourceId)!, ctx, new Set(segment.tableBlock.ancestors));
      return `\n\n${renderWordMarkdownTable(nested, ctx, uri)}\n\n`;
    }
    if (segment.resourceLink) {
      const link = resolveLink(segment.resourceLink, uri);
      if (link.kind === 'story') return `[${markdownText(segment.text)}](${link.uri})`;
      if (link.kind === 'preview' && link.saved) {
        const image = `![${markdownText(link.saved)}](${link.uri})`;
        return link.title === link.saved ? `[${image}](${link.data})` : `${image} [${markdownText(link.title)}](${link.data})`;
      }
      return link.kind === 'preview' ? `![${markdownText(link.title)}](${link.uri}) [${link.diagnostic ? 'Unresolved content' : 'Source details'}](${link.data})`
        : `[${markdownText(segment.text)}](${link.uri})`;
    }
    if (segment.decorationTag) return decorationHtml(segment.decorationTag);
    if (segment.scriptGroup) {
      return segment.scriptParts ? `${segment.scriptGroup === 'super' ? '^' : '_'}{${generatedMarkdown(segment.scriptParts, ctx, uri, undefined, true)}}` : segment.text;
    }
    if (segment.chart) return '\n\n' + [...portableChart(segment.chart, 'markdown')].join('\n') + '\n';
    if (segment.math || segment.diagram === 'mermaid') return segment.text;
    if (segment.structural === 'list') return segment.text.replace(/[\x21-\x2f\x3a-\x40\x5b-\x60\x7b-\x7e]/g, '\\$&');
    const rawText = resolveSegmentText(segment, ctx, uri);
    if (!segment.generated) {
      const escaped = markdownText(rawText);
      const href = segment.externalHref?.replace(/[\s\p{Cc}<>()\\]/gu, character => encodeURIComponent(character)
        .replace(/[()]/gu, paren => paren === '(' ? '%28' : '%29'));
      return href ? `[${escaped}](${href})` : escaped;
    }
    let value = markdownText(rawText);
    for (const { href, label } of resolvedReferencePairs(ctx, uri)) {
      value = value.split(markdownText(href)).join(`[${markdownText(label)}](${href})`);
    }
    return value;
  }).join('');
}

function renderWordMarkdownTable(table: WordProjectedTable, ctx: Context, uri?: UriResolver): string {
  if (table.unsupportedChild || !table.validGrid || !integer(table.columns) || table.columns > 256 || table.hasMerges || table.hasNestedTable) {
    return renderWordHtmlTable(table, ctx, uri);
  }
  const rows = new Map<number, Map<number, string>>();
  for (const cell of table.cells) {
    if (!integer(cell.row) || !integer(cell.col)) return renderWordHtmlTable(table, ctx, uri);
    if (!rows.has(cell.row)) rows.set(cell.row, new Map());
    rows.get(cell.row)!.set(cell.col, generatedMarkdown(cell.parts, ctx, uri, undefined, true).replace(/\n/g, '<br>'));
  }
  const lines: string[] = [];
  for (const values of rows.values()) {
    lines.push(markdownTableRow(Array.from({ length: table.columns }, (_, index) => markdownTableCell(values.get(index + 1) ?? '', true))));
    if (lines.length === 1) lines.push(markdownTableSeparator(table.columns));
  }
  return lines.join('\n');
}

function renderListItemMarkdown(block: Extract<WordProjectedBlock, { kind: 'list-item' }>, ctx: Context, uri?: UriResolver): string {
  const value = generatedMarkdown(block.parts, ctx, uri, block.object.sourceId);
  if (block.marker.kind === 'empty') return value.trim() ? value : '';
  if (block.marker.kind === 'fallback-bullet') {
    if (!value.trim()) return '';
    const prefix = `${'  '.repeat(block.level)}- `;
    return `${prefix}${value.replace(/\n(?=.)/g, `\n${' '.repeat(prefix.length)}`)}`;
  }
  if (block.marker.kind === 'unresolved') {
    const indent = '  '.repeat(Math.min(block.level, 1));
    const body = value.replace(/\n(?=.)/g, `\n${' '.repeat(indent.length)}`);
    return `${indent}${body}`;
  }
  const markerText = block.marker.text;
  if (!value.trim() && !markerText) return '';
  if (block.numFmt === 'bullet') {
    const prefix = `${'  '.repeat(block.level)}- `;
    return `${prefix}${value.replace(/\n(?=.)/g, `\n${' '.repeat(prefix.length)}`)}`;
  }
  if (/^\d+[.)]$/u.test(markerText)) {
    const prefix = `${'  '.repeat(block.level)}${parseInt(markerText, 10)}${markerText.slice(-1)} `;
    return `${prefix}${value.replace(/\n(?=.)/g, `\n${' '.repeat(prefix.length)}`)}`;
  }
  const indent = '  '.repeat(Math.min(block.level, 1));
  const safeMarker = safeMarkdownListMarker(markerText);
  if (!value.trim()) return `${indent}${safeMarker}`;
  const prefix = `${indent}${safeMarker} `;
  return `${prefix}${value.replace(/\n(?=.)/g, `\n${' '.repeat(indent.length)}`)}`;
}

export function renderWordMarkdownBlocks(blocks: readonly WordProjectedBlock[], ctx: Context, uri?: UriResolver): string {
  const out: string[] = [];
  for (const block of blocks) {
    if (block.kind === 'heading') {
      if (!block.parts.some(part => part.tableBlock || part.chart || part.diagram)) {
        const value = generatedMarkdown(block.parts, ctx, uri);
        if (value.trim()) out.push(`${'#'.repeat(block.level)} ${value.replace(/^\s*\n/, '')}`);
      } else {
        const pieces: string[] = [], inline: Segment[] = [];
        const flush = () => {
          const content = generatedMarkdown(inline, ctx, uri).trim();
          if (content) pieces.push(`${'#'.repeat(block.level)} ${content.replace(/\n/g, '<br>')}`);
          inline.length = 0;
        };
        for (const part of block.parts) {
          if (part.tableBlock || part.chart || part.diagram) { flush(); pieces.push(generatedMarkdown([part], ctx, uri).trim()); }
          else inline.push(part);
        }
        flush();
        if (pieces.length) out.push(pieces.join('\n\n'));
      }
    } else if (block.kind === 'list-item') {
      const rendered = renderListItemMarkdown(block, ctx, uri);
      if (rendered) out.push(rendered);
    } else if (block.kind === 'table') {
      const rendered = renderWordMarkdownTable(block.table, ctx, uri);
      if (rendered) out.push(rendered);
    } else if (block.kind === 'field-scope') {
      const rendered = block.paragraphs.map(parts => generatedMarkdown(parts, ctx, uri)).join('\n\n');
      if (rendered) out.push(rendered);
    } else {
      const rendered = generatedMarkdown(block.parts, ctx, uri);
      if (rendered.trim()) out.push(rendered);
    }
  }
  return out.join('\n\n');
}

export function renderWordMarkdown(doc: WordProjectedDocument, ctx: Context, uri?: UriResolver): string {
  let markdown = renderWordMarkdownBlocks(doc.blocks, ctx, uri) + '\n';
  const notes = doc.occurrences.filter(({ segment }) => resourceMarkerNote(segment));
  if (notes.length) {
    markdown += '\nObject notes:\n' + notes.map(({ segment }) => `- ${markdownText(segment.text)}: ${markdownText(resourceMarkerNote(segment)!)}`).join('\n') + '\n';
  }
  return markdown;
}
