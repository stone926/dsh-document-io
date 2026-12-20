import { CONTINUATION_PREFIX as PORTABLE_CONTINUATION_PREFIX } from './inline-markup.js';
import type { ResourceState, TextResource, ResourceReference, ExtractedStructure } from './resource-types.js';
import type { WorkbookIR, TableIR } from './grid-types.js';
import { parseResourceUri } from './resource-registry.js';
import { alignedColumnRow } from './pptx/pptx-aligned-columns.js';
import { isPresentation } from './document-formats.js';
import { slideDetails } from './pptx/pptx-portable-details.js';
import { INLINE_PICTURE_MAPPING } from './pptx/pptx-picture-gaps.js';
import { tableOutlines } from './office/outline-reading.js';
import { tableFormulaCases } from './office/formula-cases.js';
import { portableChart, tableChartMatrix } from './office/chart-reading.js';
import { exportWorkbookPortable } from './grid.js';
import { readEbookRaw } from './ebook/ebook-evidence.js';
import { escapeHtml } from './resource-projection-utils.js';
import type { DocumentResources } from './document-resources.js';
import { tableHtml, canRenderTableAsMarkdown, escapeHtmlText, escapePortableMarkdown, isMarkdownFenceClose, matchMarkdownFenceOpen, tableMarkdown } from './portable-text.js';
import { scriptHtml } from './office/office-scripts.js';
import { INK_SUFFIX } from './office/ink.js';
import { CAPTION_SUFFIX, PREVIEW_SUFFIX } from './office/object-caption.js';
import { displayRoute } from './resource-uri.js';
import { REPEATED_FIGURE_MAPPING } from './pptx/pptx-repeated-figures.js';

class PortableTables {
  private readonly byRoute: Map<string, PortableImageAsset>;
  private readonly placed = new Set<PortableImageAsset>();

  constructor(readonly format: 'markdown' | 'html', private readonly images: readonly PortableImageAsset[]) {
    this.byRoute = new Map(images.map(image => [image.route, image]));
  }

  remaining() { return this.images.filter(image => !this.placed.has(image)); }

  render(table: TableIR) {
    const chart = tableChartMatrix(table);
    if (chart) return [...portableChart(chart, this.format)].join('\n');
    const cases = !tableOutlines(table).length && tableFormulaCases(table);
    if (cases) return this.format === 'html' ? '<pre>' + escapeHtml(cases.lines.join('\n')) + '</pre>'
      : cases.lines.map(escapePortableMarkdown).join('  \n');
    const pipe = this.format === 'markdown' && canRenderTableAsMarkdown(table);
    const cellImage = (route: string) => {
      const image = this.byRoute.get(route);
      if (!image) return;
      this.placed.add(image);
      return pipe ? imageMarkdown(image).replaceAll('|', '\\|')
        : `<img src="${escapeHtml(image.name)}" alt="${escapeHtml(image.label)}">`;
    };
    const body = pipe ? tableMarkdown(table, cellImage) : tableHtml(table, undefined, undefined, cellImage);
    const source = table.cellImageRoute && this.byRoute.get(table.cellImageRoute);
    if (!source) return body;
    this.placed.add(source);
    return body + (this.format === 'html' ? '\n' + imageFigureHtml(source) : '\n\n' + imageMarkdown(source));
  }
}

export interface PortableImageAsset {
  route: string;
  name: string;
  label: string;
  lines?: ResourceReference['lines'];
}

function imageFigureHtml(image: PortableImageAsset): string {
  return `<figure><img src="${escapeHtml(image.name)}" alt="${escapeHtml(image.label)}"><figcaption>${escapeHtml(image.label)}</figcaption></figure>`;
}

function imageMarkdown(image: PortableImageAsset): string {
  const label = image.label.replace(/[\\`\[\]*_]/gu, token => '\\' + token);
  return `![${label}](${image.name})`;
}

function imageMarkerPattern(image: PortableImageAsset): RegExp {
  const addresses = new Set([image.route, displayRoute(image.route, 'read_image')]);
  const figureRoute = Array.from(addresses, route => route.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|');
  const figureNumber = /^figures\/(\d+)\//u.exec(image.route)?.[1];
  const slideFigureNumber = /^slides\/\d+\/figures\/(\d+)\//u.exec(image.route)?.[1];
  const suffix = `(?:${INK_SUFFIX})?(?:${PREVIEW_SUFFIX})?(?:${CAPTION_SUFFIX})?`;
  const patterns = [`\\[(?:figure|3D model preview|equation preview) (?:${figureRoute})${suffix}\\]`];
  if (figureNumber) patterns.push(`\\[(?:inline )?image ${figureNumber}(?:\\s+"[^"]*")?\\]`);
  if (slideFigureNumber) patterns.push(`\\[(?:figure|3D model preview|equation preview) ${slideFigureNumber}${suffix}\\]`);
  return new RegExp(`(?<!\\\\)(?:${patterns.join('|')})`, 'u');
}

interface PortableReplacement {
  endLine: number;
  markup: string;
}


function alignedTableBlocks(resource: TextResource, replacements: Map<number, PortableReplacement>, markdown: boolean) {
  const blocks = resource.blocks ?? [];
  for (let i = 0; i < blocks.length; i++) {
    const head = blocks[i]!;
    if (!head.alignedColumns?.heading) continue;
    const rows = [head.alignedColumns];
    let end = head.endLine;
    while (i + 1 < blocks.length) {
      const next = blocks[i + 1]!;
      if (!next.alignedColumns || next.alignedColumns.heading || next.startLine !== end + 1) break;
      rows.push(next.alignedColumns);
      end = next.endLine;
      i++;
    }
    if (rows.length < 2) continue;
    if (markdown) {
      replacements.set(head.startLine, { endLine: end, markup: rows.map(row => escapePortableMarkdown(alignedColumnRow(row))).join('\n') });
      continue;
    }
    const grid = tableHtml({ num_rows: rows.length, num_cols: rows[0]!.cells.length,
      table_cells: rows.flatMap((row, r) => row.cells.map((text, c) => ({
        text, start_row_offset_idx: r, start_col_offset_idx: c, row_span: 1, col_span: 1,
        ...(row.heading && { headerScope: 'col' as const }),
      }))) });
    // Literal tag-like source text was escaped before the slide serializer
    // inserted the bare baseline tags. Attributes always stay escaped.
    const markup = scriptHtml(grid);
    replacements.set(head.startLine, { endLine: end, markup });
  }
}

type PortableEntry =
  | { kind: 'markup'; markup: string }
  | { kind: 'fence'; info: string; openLine: string; closeLine: string; lines: string[] }
  | { kind: 'line'; text: string; images: PortableImageAsset[] };

function collapsePortableEntries(
  lines: readonly string[],
  byLine: ReadonlyMap<number, PortableImageAsset[]>,
  replacements: ReadonlyMap<number, PortableReplacement>,
  repeated: ReadonlySet<number>,
): PortableEntry[] {
  const entries: PortableEntry[] = [];
  let scannedThrough = -1;
  for (let index = 0; index < lines.length; index++) {
    const lineNo = index + 1;
    const replacement = replacements.get(lineNo);
    if (replacement) {
      if (replacement.markup) entries.push({ kind: 'markup', markup: replacement.markup });
      index = replacement.endLine - 1;
      continue;
    }
    const line = lines[index]!;
    const atLine = byLine.get(lineNo) ?? [];
    if (index > scannedThrough && !atLine.length) {
      const opened = matchMarkdownFenceOpen(line);
      if (opened) {
        let end = index + 1;
        while (end < lines.length && !replacements.has(end + 1) && !(byLine.get(end + 1)?.length) && !isMarkdownFenceClose(lines[end]!, opened)) {
          end++;
        }
        scannedThrough = end - 1;
        if (end < lines.length && !replacements.has(end + 1) && !byLine.has(end + 1) && isMarkdownFenceClose(lines[end]!, opened)) {
          entries.push({
            kind: 'fence',
            info: opened.info,
            openLine: line,
            closeLine: lines[end]!,
            lines: lines.slice(index + 1, end),
          });
          index = end;
          continue;
        }
      }
    }
    if (repeated.has(lineNo) && atLine.length) {
      for (const image of atLine) entries.push({ kind: 'line', text: `[figure ${image.route}]`, images: [image] });
      continue;
    }
    const previous = entries.at(-1);
    if (line.startsWith(PORTABLE_CONTINUATION_PREFIX) && previous?.kind === 'line') {
      previous.text += line.slice(PORTABLE_CONTINUATION_PREFIX.length);
      if (atLine.length) previous.images.push(...atLine);
    } else {
      entries.push({ kind: 'line', text: line, images: [...atLine] });
    }
  }
  return entries;
}

interface PortableLayout {
  kind: 'text' | 'slides' | 'diagram';
  images?: readonly PortableImageAsset[];
  replacements?: ReadonlyMap<number, PortableReplacement>;
  repeated?: ReadonlySet<number>;
  inlinePictures?: ReadonlySet<number>;
}

function renderPortableLines(
  lines: readonly string[], format: 'html' | 'markdown',
  { kind, images = [], replacements = new Map(), repeated = new Set(), inlinePictures }: PortableLayout,
): string {
  const byLine = new Map<number, PortableImageAsset[]>();
  const placed = new Set<PortableImageAsset>();
  for (const image of images) {
    const start = image.lines?.[0]?.start;
    if (start !== undefined && start >= 1 && start <= lines.length) {
      const list = byLine.get(start) ?? [];
      list.push(image);
      byLine.set(start, list);
    }
  }
  const entries = collapsePortableEntries(lines, byLine, replacements, repeated);
  if (format === 'html') {
    const parts: string[] = [];
    let pending: string[] = [];
    const flush = () => {
      if (!pending.length) return;
      const escaped = escapeHtml(pending.join('\n'));
      parts.push(`<pre>${kind === 'text' ? escaped : scriptHtml(escaped)}</pre>`);
      pending = [];
    };
    for (const entry of entries) {
      if (entry.kind === 'markup') {
        flush();
        parts.push(entry.markup);
        continue;
      }
      if (entry.kind === 'fence') {
        flush();
        const lang = /^[A-Za-z0-9_-]+$/u.test(entry.info) ? ` class="language-${entry.info}"` : '';
        parts.push(`<pre><code${lang}>${escapeHtml(entry.lines.join('\n'))}</code></pre>`);
        continue;
      }
      if (!entry.images.length) {
        pending.push(entry.text);
        continue;
      }
      const figures: string[] = [];
      let remaining = entry.text;
      for (const image of entry.images) {
        const pattern = imageMarkerPattern(image);
        const match = pattern.exec(remaining);
        if (match) {
          if (entry.images.length === 1 && inlinePictures?.has(image.lines?.[0]?.start ?? 0)) {
            const left = escapeHtmlText(remaining.slice(0, match.index));
            const right = escapeHtmlText(remaining.slice(match.index + match[0].length));
            const tag = `<img src="${escapeHtml(image.name)}" alt="${escapeHtml(image.label)}" style="height:1.2em;vertical-align:middle">`;
            figures.push('<p>' + left + tag + right + '</p>');
            remaining = '';
            placed.add(image);
            continue;
          }
          remaining = remaining.replace(pattern, '');
          remaining = /^ {2,}-\s*$/u.test(remaining) ? '' : remaining.trim();
          figures.push(imageFigureHtml(image));
          placed.add(image);
        }
      }
      if (remaining) pending.push(remaining);
      if (figures.length) {
        flush();
        parts.push(...figures);
      }
    }
    flush();
    for (const image of images) if (!placed.has(image)) parts.push(imageFigureHtml(image));
    return parts.join('\n');
  }
  const outLines: string[] = [];
  for (const entry of entries) {
    if (entry.kind === 'markup') {
      outLines.push('', entry.markup, '');
      continue;
    }
    if (entry.kind === 'fence') {
      outLines.push(entry.openLine);
      for (const line of entry.lines) outLines.push(line);
      outLines.push(entry.closeLine);
      continue;
    }
    let line = entry.text;
    const trailing: string[] = [];
    if (entry.images.length) {
      for (const image of entry.images) {
        const pattern = imageMarkerPattern(image);
        if (pattern.test(line)) {
          line = line.replace(pattern, () => imageMarkdown(image));
          placed.add(image);
        } else {
          trailing.push(imageMarkdown(image));
          placed.add(image);
        }
      }
    }
    outLines.push(escapePortableMarkdown(line) + (kind === 'diagram' ? '  ' : ''));
    for (const item of trailing) outLines.push('', item, '');
  }
  const trailingImages = images.filter(image => !placed.has(image)).map(image => `\n\n${imageMarkdown(image)}\n`).join('');
  return `${outLines.join('\n')}\n${trailingImages}`;
}

export async function portableResource(
  owner: Pick<DocumentResources, 'config' | 'registry'>,
  state: ResourceState,
  resource: TextResource,
  format: string,
  images: readonly PortableImageAsset[] = [],
  signal?: AbortSignal,
) {
  const raw = resource.raw as ExtractedStructure | undefined;
  const targetFormat = format === 'markdown' ? 'markdown' : 'html';
  const renderer = new PortableTables(targetFormat, images);
  if (raw?.data?.table_cells) {
    const body = renderer.render(raw as TableIR);
    const tail = renderer.remaining().map(image => targetFormat === 'html' ? `\n${imageFigureHtml(image)}` : `\n\n${imageMarkdown(image)}\n`).join('');
    return body + tail;
  }
  if (raw?.sheets) {
    return exportWorkbookPortable(raw as WorkbookIR, {
      maxCellCharacters: owner.config.readMaxLineLength, selection: (raw as WorkbookIR).selection, maxRangeCells: owner.config.maxRangeCells,
      maxExportBytes: owner.config.maxArtifactBytes,
      imageAssets: new Map(images.map(image => [image.route, image.name])),
    }, targetFormat);
  }
  const replacements = new Map<number, PortableReplacement>();
  const slides = isPresentation(state.format);
  if (slides) {
    for (const { block, field, rows } of slideDetails(state, resource)) {
      const markup = field === 'covered' ? '' : field === 'timing'
        ? '<details><summary>Animation</summary><pre>' + escapeHtmlText(rows.join('\n')) + '</pre></details>'
        : renderPortableLines(rows, targetFormat, { kind: 'diagram' }).trimEnd();
      replacements.set(block.startLine, { endLine: block.endLine, markup });
    }
  }
  alignedTableBlocks(resource, replacements, targetFormat === 'markdown');
  const included = new Set<string>(), self = new Map<number, string>();
  const tableBlocks = new Map((resource.blocks ?? []).filter(block => block.mapping?.startsWith('source-table-'))
    .map(block => [block.startLine, block]));
  for (const reference of resource.references ?? []) {
    if (reference.kind !== 'grid' || !reference.uri) continue;
    const block = tableBlocks.get(reference.lines?.[0]?.start ?? 0);
    if (!block || replacements.has(block.startLine)) continue;
    const route = parseResourceUri(reference.uri).route;
    const table = state.resources[route];
    if (!table || table.type === 'image') continue;
    const evidence = state.resources['meta/' + route.replace(/\/reading\.txt$/, '/record.json')];
    const tableRaw = (table.raw ?? (evidence?.type !== 'image' && evidence?.ebookEvidence
      ? await readEbookRaw(owner.registry, state, evidence.ebookEvidence, signal) : undefined)) as TableIR | undefined;
    if (!tableRaw?.data?.table_cells) continue;
    // An enclosing HTML table already renders its descendants in their
    // source cells. Keep a separately selected child independently readable.
    if (tableRaw.self_ref) self.set(block.startLine, tableRaw.self_ref);
    for (const nested of (tableRaw as TableIR & { nestedTableData?: TableIR[] }).nestedTableData ?? []) {
      if (nested.self_ref) included.add(nested.self_ref);
    }
    const marker = resource.lines[block.startLine - 1]!;
    const context = !tableRaw.cellImageRoute && /structure unverified|view="image"|read_image|visual only|image cells?|overlay/u.test(marker)
      ? marker.replace(/^\[table [^;]+; /u, '[table ') : undefined;
    const body = renderer.render(tableRaw);
    const markup = targetFormat === 'html'
      ? `<section>${context ? `<p>${escapeHtml(context)}</p>` : ''}${body}</section>`
      : `${context ? `${escapePortableMarkdown(context)}\n\n` : ''}${body}`;
    replacements.set(block.startLine, { endLine: block.endLine, markup });
  }
  for (const [line, id] of self) if (included.has(id)) replacements.get(line)!.markup = '';
  const repeated = new Set((resource.blocks ?? []).filter(block => block.mapping === REPEATED_FIGURE_MAPPING).map(block => block.startLine));
  const inlinePictures = slides ? new Set((resource.blocks ?? []).filter(block => block.mapping === INLINE_PICTURE_MAPPING)
    .map(block => block.startLine)) : undefined;
  return renderPortableLines(resource.lines, targetFormat, {
    kind: slides ? 'slides' : 'text', images: renderer.remaining(), replacements, repeated, inlinePictures,
  });
}
