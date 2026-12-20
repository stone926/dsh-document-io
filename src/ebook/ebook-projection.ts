import { ebookImageAvailable, ebookImageOccurrence } from './ebook-figure-marks.js';
import type { EbookDocument } from './ebook-parser.js';
import type { EbookImageAsset } from './ebook-images.js';
import { ebookWarningHasKnownLoss } from './ebook-warning-policy.js';
import type { LineBlock } from '../grid-types.js';
import type { ReadingLandmark } from '../resource-types.js';
import type { AlertParams, AlertUnit, LineRange, PreparedPicture, PublishedResource, ResourceAlert, ResourceReference, TextResource, TextUnits, UnitSpan } from '../resource-types.js';
import { lineRange, shiftRanges, singleUnit } from '../reading-facts.js';
import { mediaPath } from '../image/media-containers.js';
import { displayRoute, IMAGE_RESOURCE_LEAF } from '../resource-uri.js';

export function ebookSectionUnit(raw: EbookDocument, order: number | undefined): AlertUnit | undefined {
  const section = order === undefined ? undefined : raw.sections[order - 1];
  return section && !section.supplemental ? { kind: 'section', index: section.order } : undefined;
}

function ebookUnitTotal(raw: EbookDocument): number {
  return raw.sections.filter(section => !section.supplemental).length;
}

type Section = EbookDocument['sections'][number];

function omittedElementParams(sections: readonly Section[]): AlertParams | undefined {
  const elements = [...new Set(sections.flatMap(section => Object.keys(section.omittedElements ?? {})))].sort();
  if (!elements.length) {
    return undefined;
  }
  return { elements: elements.join(','), scriptOnly: elements.every(element => element === 'script') };
}

function activeContentParams(alert: ResourceAlert, sections: readonly Section[]): AlertParams | undefined {
  return alert.code === 'EBOOK_ACTIVE_CONTENT_OMITTED' ? omittedElementParams(sections) : undefined;
}

function sectionSource(section: Section): string {
  return `sections/${section.order}`;
}

const CONTENTS_LINK_SHARE = 0.2;

function inkLength(text: string): number {
  return text.replace(/\s+/gu, '').length;
}

function isContentsSection(section: Section, texts: readonly EbookDocument['texts'][number][]): boolean {
  let linked = 0;
  for (const link of section.links) {
    if (link.target?.kind === 'internal') linked += inkLength(link.text);
  }
  if (!linked) {
    return false;
  }
  let total = 0;
  for (const text of texts) total += inkLength(text.text);
  return linked >= total * CONTENTS_LINK_SHARE;
}

function addLandmark(
  locations: Map<number, Map<string, ReadingLandmark>>,
  section: number,
  line: number,
  label: string,
  sectionLength: number,
): void {
  if (line < 1 || line > sectionLength) {
    return;
  }
  const title = label.trim();
  const landmarks = locations.get(section) ?? new Map<string, ReadingLandmark>();
  landmarks.set(JSON.stringify([line, title]), { line, label: title });
  locations.set(section, landmarks);
}

function sectionAlert(alert: ResourceAlert, section: Section, lines?: LineRange): ResourceAlert {
  const params = activeContentParams(alert, [section]);
  const scriptOnly = alert.code === 'EBOOK_ACTIVE_CONTENT_OMITTED' && params?.scriptOnly === true;
  const unit: AlertUnit = { kind: 'section', index: section.order };
  return {
    ...alert,
    ...(scriptOnly ? { severity: 'info', impact: 'none' as const } : {}),
    ...(section.supplemental ? {} : { unit }),
    source: sectionSource(section),
    ...(lines ? { lines: [lines] } : {}),
    ...(params ? { params } : {}),
  };
}

function documentAlert(alert: ResourceAlert, raw: EbookDocument): ResourceAlert {
  const params = activeContentParams(alert, raw.sections);
  const scriptOnly = alert.code === 'EBOOK_ACTIVE_CONTENT_OMITTED' && params?.scriptOnly === true;
  return {
    ...alert,
    ...(scriptOnly ? { severity: 'info', impact: 'none' as const } : {}),
    ...(params ? { params } : {}),
  };
}

function raisingSections(raw: EbookDocument, code: string): Section[] {
  const raised = raw.sections.filter(section => section.issueCodes?.includes(code));
  return [...raised.filter(section => !section.supplemental), ...raised.filter(section => section.supplemental)];
}

function sectionAlertExtents(blocks: readonly LineBlock[]): Map<number, LineRange> {
  const extents = new Map<number, LineRange>();
  for (const block of blocks) {
    for (const { section } of block.locations ?? []) {
      if (section === undefined || block.endLine < block.startLine) continue;
      const extent = extents.get(section);
      if (extent) extent.end = Math.max(extent.end, block.endLine);
      else extents.set(section, lineRange(block.startLine, block.endLine));
    }
  }
  return extents;
}

export function ebookSectionAlerts(
  raw: EbookDocument,
  alerts: readonly ResourceAlert[],
  blocks: readonly LineBlock[] = [],
): ResourceAlert[] {
  const result: ResourceAlert[] = [];
  const extents = sectionAlertExtents(blocks);
  for (const alert of alerts) {
    const sections = raisingSections(raw, alert.code);
    if (!sections.length) {
      result.push(documentAlert(alert, raw));
      continue;
    }
    const scriptOnlySections = sections.filter(section => activeContentParams(alert, [section])?.scriptOnly === true);
    if (scriptOnlySections.length > 1) {
      result.push({
        ...alert,
        severity: 'info',
        impact: 'none',
        count: scriptOnlySections.length,
        message: `Script elements omitted in ${scriptOnlySections.length} sections.`,
        params: { elements: 'script', scriptOnly: true },
      });
    }
    const aggregated = scriptOnlySections.length > 1 ? new Set(scriptOnlySections) : undefined;
    for (const section of sections) {
      if (aggregated?.has(section)) continue;
      const lines = section.supplemental ? extents.get(section.order) : undefined;
      result.push(sectionAlert(alert, section, lines));
    }
  }
  return result;
}

export function ebookSectionLeafAlerts(
  raw: EbookDocument,
  alerts: readonly ResourceAlert[],
) {
  const byOrder = new Map(raw.sections.map(section => [section.order, section]));
  const defaults = alerts.map(alert => {
    const first = raisingSections(raw, alert.code)[0];
    return first ? sectionAlert(alert, first) : documentAlert(alert, raw);
  });
  return (order: number, lineCount: number) => {
    const own = byOrder.get(order);
    return alerts.map((alert, i) => own?.issueCodes?.includes(alert.code)
      ? sectionAlert(alert, own, own.supplemental && lineCount ? lineRange(1, lineCount) : undefined)
      : defaults[i]!);
  };
}

function disjointSpans(spans: readonly UnitSpan[]): UnitSpan[] {
  const result: UnitSpan[] = [];
  let nextLine = 1;
  for (const span of spans) {
    const startLine = Math.max(span.startLine, nextLine);
    if (startLine <= span.endLine) {
      result.push({ ...span, startLine });
      nextLine = span.endLine + 1;
    }
  }
  return result;
}

function sectionUnits(raw: EbookDocument, extents: Map<number, { start: number; end: number }>): TextUnits {
  const spans: UnitSpan[] = [];
  for (const section of raw.sections) {
    const extent = extents.get(section.order);
    if (section.supplemental || !extent || extent.end < extent.start) {
      continue;
    }
    spans.push({ unit: section.order, startLine: extent.start, endLine: extent.end, label: section.title });
  }
  spans.sort((a, b) => a.startLine - b.startLine);
  return { kind: 'section', total: ebookUnitTotal(raw), spans: disjointSpans(spans) };
}

const sectionLabel = (section: EbookDocument['sections'][number]) => section.supplemental ? `linked resource ${section.order}` : `section ${section.spineOrdinal ?? section.order}`;

interface TablePicturePosition {
  grid: TextResource;
  data?: TextResource;
  lines: LineRange;
  inline: boolean;
}

function tablePicturePositions(resources: [string, PublishedResource][]) {
  const positions = new Map<number, TablePicturePosition>();
  const leaves = new Map(resources);
  for (const [route, grid] of resources) {
    if (grid.type !== 'text' || grid.representation !== 'table-cell-records') continue;
    const data = leaves.get('meta/' + route.replace(/reading\.txt$/u, 'record.json'));
    for (const block of grid.blocks ?? []) {
      for (const { occurrence, inline } of block.tablePictures ?? []) {
        positions.set(occurrence, { grid, lines: lineRange(block.startLine, block.endLine), inline,
          ...(data?.type === 'text' ? { data } : {}) });
      }
    }
  }
  return positions;
}

export function projectEbookResources(raw: EbookDocument, view: TextResource, prepared: PreparedPicture[], uri: (route: string) => string, existingResources: [string, PublishedResource][] = [], format?: string): [string, PublishedResource][] {
  const resources: [string, PublishedResource][] = [], blocks = view.blocks ?? [];
  const byBlock = new Map(blocks.map(block => [block.blockId, block]));
  const pictures = new Map(prepared.map(picture => [picture.pictureIndex, picture]));
  const references = new Map<string, ResourceReference>();
  const placed = new Map<number, { asset: PublishedResource; reference: ResourceReference }>();
  const tablePositions = tablePicturePositions(existingResources);
  const tableEvidence = new Map<TextResource, { occurrence: number; resourceUri: string | null }[]>();
  const sectionLines = new Map<number, Map<ResourceReference, LineRange[]>>();
  const remember = (reference: ResourceReference, block: LineBlock, range = lineRange(block.startLine, block.endLine)) => {
    const previous = reference.lines?.at(-1);
    if (previous?.start === range.start && previous.end === range.end) return;
    (reference.lines ??= []).push(range);
    for (const number of new Set(block.locations?.map(location => location.section).filter((section): section is number => section !== undefined))) {
      let values = sectionLines.get(number); if (!values) { values = new Map(); sectionLines.set(number, values); }
      const lines = values.get(reference); if (lines) lines.push(range); else values.set(reference, [range]);
    }
  };
  const sharedImageResources = new Map<string, PublishedResource>();
  const mediaRoutes = new Map(raw.media?.map((item, i) => [mediaPath(item, i + 1), item]));
  const isFigure = (picture: Record<string, unknown>) => ebookImageOccurrence(picture) && !picture.symbolOf && !!picture.resourceUri;
  for (const [index, picture] of raw.pictures.entries()) {
    const item = pictures.get(index), asset = picture.asset as EbookImageAsset | undefined;
    let reference: ResourceReference;
    const figureDir = `figures/${index + 1}`;
    const mediaRoute = typeof picture.mediaRoute === 'string' ? picture.mediaRoute : undefined;
    const original = mediaRoute && mediaRoutes.get(mediaRoute);
    const available = ebookImageAvailable(item);
    if (mediaRoute && original && original.kind === picture.kind) {
      const address = uri(mediaRoute);
      reference = references.get(address) ?? { label: original.kind + ' file', kind: 'media',
        uri: address, status: 'available', reason: null, inline: true };
      picture.resourceUri = address;
    } else if (item && available) {
      const route = `${figureDir}/${IMAGE_RESOURCE_LEAF}`;
      const address = uri(route);
      const imageKey = JSON.stringify([
        item.ebookSource ?? [item.artifact, item.imageHash],
        asset?.sourceMimeType ?? null,
        item.width,
        item.height,
        Boolean(asset?.firstFrameOnly),
      ]);
      let imageResource = sharedImageResources.get(imageKey);
      if (!imageResource) {
        imageResource = Object.freeze({
          type: 'image',
          ...(item.artifact ? { artifact: item.artifact, imageHash: item.imageHash } : { ebookSource: item.ebookSource }),
          evidenceKind: 'embedded-asset', selection: `embedded image (${asset?.sourceMimeType ?? 'image'})`,
          metadata: {
            width: item.width, height: item.height, renderer: 'ebook-embedded-image', pageKind: 'embedded-asset',
            warnings: asset?.firstFrameOnly ? ['Animated source: this PNG shows its first frame; the original asset is retained for export.'] : [],
          },
        });
        sharedImageResources.set(imageKey, imageResource);
      }
      const first = typeof picture.symbolOf === 'number' ? placed.get(picture.symbolOf) : undefined;
      if (first && first.asset === imageResource) {
        reference = first.reference;
      } else {
        delete picture.symbolOf;
        resources.push([route, imageResource]);
        reference = {
          label: `Image: ${String(picture.alt || index + 1).slice(0, 100)}`,
          kind: 'image', uri: address, status: 'available', reason: null, inline: true,
        };
        placed.set(index + 1, { asset: imageResource, reference });
      }
      picture.resourceUri = reference.uri;
    } else {
      const media = ['audio', 'video'].includes(String(picture.kind)), label = `${media ? 'Media' : 'Image'} ${index + 1}`;
      const issues = picture.imageIssues as { code: string; message: string }[] | undefined;
      reference = { label, uri: null, kind: media ? 'media' : 'image', status: 'unavailable', inline: true, reason: issues?.map(issue => `${issue.code}: ${issue.message}`).join('; ') || (media ? 'No verified package audio or video matches this occurrence.' : item?.reason || 'Embedded image could not be decoded; see extracted source evidence.') };
    }
    const meta = {
      index: index + 1,
      section: picture.section ?? null,
      source: picture.source ?? null,
      alt: picture.alt ?? null,
      ...(picture.symbolOf && reference.uri ? { route: displayRoute('figures/' + picture.symbolOf + '/image.png', 'read_image') } : {}),
      kind: picture.kind ?? 'img',
      ...(picture.usage ? { usage: picture.usage } : {}),
      evidence: original ? 'media-original' : available ? 'embedded-asset' : 'unavailable',
      ...(original && { route: mediaRoute, bytes: original.bytes, sha256: original.sha256 }),
      ...(available && asset?.sourceMimeType ? { mimeType: asset.sourceMimeType } : {}),
      ...(available && item ? { width: item.width, height: item.height } : {}),
      ...(!available && !original ? { limitation: reference.reason } : {}),
    };
    resources.push([`meta/${figureDir}/record.json`, {
      type: 'text',
      lines: [],
      raw: meta,
      references: [],
      alerts: [],
      selection: `figure ${index + 1} metadata`,
      representation: 'figure-metadata',
      processedUnits: 1,
      totalUnits: 1,
    }]);
    references.set(reference.uri ?? reference.label, reference);
    const block = byBlock.get(picture.blockId as string | undefined);
    const cell = tablePositions.get(index + 1);
    if (!cell) {
      if (block) remember(reference, block);
      continue;
    }
    if (!reference.lines?.length) reference.inline = cell.inline;
    cell.grid.references.push({ ...reference, inline: cell.inline, lines: [cell.lines] });
    if (cell.data) {
      const evidence = tableEvidence.get(cell.data) ?? [];
      evidence.push({ occurrence: index + 1, resourceUri: reference.uri });
      tableEvidence.set(cell.data, evidence);
    }
    if (block && block.startLine + cell.lines.start <= block.endLine) {
      remember(reference, block, lineRange(block.startLine + cell.lines.start,
        Math.min(block.endLine, block.startLine + cell.lines.end)));
    }
  }
  for (const [leaf, pictureResources] of tableEvidence) {
    leaf.raw = { ...(leaf.raw as object), pictureResources };
  }
  const sectionStarts = new Map<number, number>();
  const sectionExtents = new Map<number, { start: number; end: number }>();
  const landmarks = new Map<number, Map<string, ReadingLandmark>>();
  const nonemptySections = new Set<number>();
  const group = <T>(items: T[], numbers: (item: T) => Iterable<number>) => {
    const result = new Map<number, T[]>();
    for (const item of items) for (const number of new Set(numbers(item))) { const values = result.get(number) ?? []; values.push(item); result.set(number, values); }
    return result;
  };
  const blocksBySection = group(blocks, block => (block.locations ?? []).flatMap(location => location.section === undefined ? [] : [location.section]));
  const textsBySection = group(raw.texts, text => text.locations.map(location => location.section));
  const picturesBySection = group(raw.pictures, picture => [Number(picture.section)]);
  const sectionFeatures = new Map<number, string>();
  const tablesByRef = new Map(raw.tables.map(table => [table.self_ref, table]));
  for (const reference of view.references) {
    const table = /\/tables\/(\d+)\//.exec(reference.uri ?? ''), block = table ? byBlock.get(`#/tables/${Number(table[1]) - 1}`) : undefined;
    if (block) { delete reference.lines; remember(reference, block); }
  }
  const totalUnits = ebookUnitTotal(raw);
  for (const section of raw.sections) {
    const selected = blocksBySection.get(section.order) ?? [];
    const start = selected[0]?.startLine ?? 1, end = selected.at(-1)?.endLine ?? 0;
    sectionStarts.set(section.order, start);
    sectionExtents.set(section.order, { start, end });
    if (selected.length) nonemptySections.add(section.order);
    const selectedIds = new Set(selected.map(block => block.blockId));
    const sectionRaw: EbookDocument = { metadata: raw.metadata, sections: [section],
      texts: textsBySection.get(section.order) ?? [],
      pictures: picturesBySection.get(section.order) ?? [], tables: [...selectedIds].flatMap(id => { const table = tablesByRef.get(id); return table ? [table] : []; }),
      ...(raw.linkTargets ? { linkTargets: Object.fromEntries(section.links.flatMap(link =>
        Object.hasOwn(raw.linkTargets!, link.href) ? [[link.href, raw.linkTargets![link.href]!]] : [])) } : {}) };
    const figures = sectionRaw.pictures.filter(isFigure).length;
    const media = sectionRaw.pictures.filter(p => p.mediaRoute).length;
    const tables = sectionRaw.tables.length;
    const features = [media && media + (media === 1 ? ' media occurrence' : ' media occurrences'), figures && `${figures} figure${figures === 1 ? '' : 's'}`,
      tables && `${tables} table${tables === 1 ? '' : 's'}`].filter(Boolean);
    if (features.length) sectionFeatures.set(section.order, ' | ' + features.join(', '));
    const semanticQuality = section.issueCodes?.some(code => ebookWarningHasKnownLoss(code, [section])) ? 'known-loss' : 'not-verified';
    let sectionRubyLines: Record<number, import('../resource-types.js').RubyLineSpan[]> | undefined;
    if (selected.length && view.rubyLines) {
      for (let line = start; line <= end; line += 1) {
        const spans = view.rubyLines[line];
        if (spans?.length) {
          sectionRubyLines ??= {};
          sectionRubyLines[line - start + 1] = spans;
        }
      }
    }
    resources.push([`sections/${section.order}/reading.txt`, { type: 'text', lines: selected.length ? view.lines.slice(start - 1, end) : ['[No static reading blocks. Source in section metadata]'], blocks: selected.map(block => ({ ...block, startLine: block.startLine - start + 1, endLine: block.endLine - start + 1 })), ...(sectionRubyLines ? { rubyLines: sectionRubyLines } : {}), references: [], alerts: view.alerts, raw: sectionRaw, selection: `${sectionLabel(section)}: ${section.title}`, representation: 'ebook-section-reading', processedUnits: 1, totalUnits: 1, semanticQuality,
      ...(selected.length && !section.supplemental ? { units: singleUnit('section', section.order, totalUnits, end - start + 1, section.title) } : {}) }]);
    resources.push([`meta/sections/${section.order}/report.json`, { type: 'text', lines: [], raw: section, references: [], alerts: [], selection: `${sectionLabel(section)} source evidence`, representation: 'ebook-section-source', processedUnits: 1, totalUnits: 1 }]);
  }
  const annotateTarget = (target: import('./ebook-parser.js').EbookTarget | undefined) => {
    if (target?.kind !== 'internal' || target.position?.kind === 'omitted' || !target.section || !sectionStarts.has(target.section)) return;
    const start = sectionStarts.get(target.section)!;
    const block = byBlock.get(target.blockId ?? target.position?.blockId);
    return { resourceUri: uri(`sections/${target.section}/reading.txt`), offset: block ? (target.position?.kind === 'after' ? block.endLine + 1 : block.startLine) - start + 1 : 1 };
  };
  const recordLandmark = (section: number, offset: number, label: string) => {
    const extent = sectionExtents.get(section)!;
    addLandmark(landmarks, section, offset, label, extent.end - extent.start + 1);
  };
  for (const section of raw.sections) {
    const contents = isContentsSection(section, textsBySection.get(section.order) ?? []);
    for (const link of section.links) {
      const reading = annotateTarget(link.target);
      if (!reading) continue;
      Object.assign(link, { reading });
      const block = link.note ? byBlock.get(link.blockId) : undefined;
      if (block) {
        const label = `Note at line ${reading.offset}`;
        const key = JSON.stringify([reading.resourceUri, reading.offset]);
        let reference = references.get(key);
        if (!reference) {
          reference = { label, uri: reading.resourceUri, kind: 'text', status: 'available', reason: null, inline: false };
          references.set(key, reference);
        }
        remember(reference, block);
      }
      if (contents) recordLandmark(link.target!.section!, reading.offset, link.text);
    }
  }
  const supplementalCount = raw.sections.filter(s => s.supplemental).length;
  const spineCount = raw.sections.length - supplementalCount;
  const figureCount = raw.pictures.filter(isFigure).length;
  const tableCount = raw.tables.length;
  const formatName = String(format ?? (raw.metadata as { format?: string } | undefined)?.format ?? 'EBOOK').toUpperCase();
  const indexLines = [
    ['[Summary] ' + formatName, spineCount + ' spine section' + (spineCount === 1 ? '' : 's'),
      supplementalCount && supplementalCount + ' supplemental', view.lines.length + ' root lines',
      figureCount && figureCount + (figureCount === 1 ? ' figure' : ' figures'),
      tableCount && tableCount + (tableCount === 1 ? ' table' : ' tables')].filter(Boolean).join(' · '),
    '[Units]',
  ];
  const indexLinesBySection = new Map<number, LineRange[]>();
  const indexLine = (section: number, text: string) => {
    indexLines.push(text);
    const lines = indexLinesBySection.get(section); if (lines) lines.push(lineRange(indexLines.length)); else indexLinesBySection.set(section, [lineRange(indexLines.length)]);
  };
  const listed = new Set<number>();
  if (raw.navigation?.length) {
    indexLines.push('## Table of Contents');
    for (const item of raw.navigation) {
      const indent = '  '.repeat(Math.min(Math.max(item.depth - 1, 0), 12));
      const reading = annotateTarget(item.target);
      if (reading) {
        const section = item.target!.section!;

        Object.assign(item, { reading });
        recordLandmark(section, reading.offset, item.text);
        const where = reading.offset > 1 ? ' · line ' + reading.offset : '';
        const features = reading.offset === 1 && !listed.has(section) ? sectionFeatures.get(section) ?? '' : '';
        indexLine(section, `${indent}- sections/${section} · ${item.text}${where}${features}`);
        if (reading.offset === 1) listed.add(section);
      } else indexLines.push(`${indent}- ${item.text} [target unavailable]`);
    }
  }
  let sectionsStarted = false;
  for (const section of raw.sections) {
    const extent = sectionExtents.get(section.order);
    const range = extent && extent.end >= extent.start ? ` (root lines ${extent.start}-${extent.end})` : ' (empty)';
    const tags = [
      section.nonlinear ? '[nonlinear]' : '',
      section.hiddenBlocks?.length ? `${section.hiddenBlocks.length} hidden block${section.hiddenBlocks.length === 1 ? '' : 's'}` : '',
    ].filter(Boolean);
    const extra = tags.length ? ` | ${tags.join(', ')}` : '';
    if (listed.has(section.order) && !extra && !section.supplemental) continue;
    if (!sectionsStarted) {
      indexLines.push(raw.navigation?.length ? '## Additional sections' : '## Sections');
      sectionsStarted = true;
    }
    indexLine(section.order, `- sections/${section.order} · ${section.title}${section.supplemental ? ' [linked]' : ''}${range}${sectionFeatures.get(section.order) ?? ''}${extra}`);
  }
  const hiddenBlockTotal = raw.sections.reduce((sum, s) => sum + (s.hiddenBlocks?.length ?? 0), 0);
  const nonlinearSections = raw.sections.filter(s => s.nonlinear);
  const hiddenCount = hiddenBlockTotal + nonlinearSections.length;
  const hiddenParts: string[] = [];
  if (hiddenBlockTotal) hiddenParts.push(`${hiddenBlockTotal} hidden block${hiddenBlockTotal === 1 ? '' : 's'}`);
  if (nonlinearSections.length) hiddenParts.push(`${nonlinearSections.length} nonlinear section${nonlinearSections.length === 1 ? '' : 's'}`);
  const hiddenSummary = hiddenParts.join(', ');
  indexLines.push('[Sub-resources]', '- Issues: issues.txt');
  const indexRefs: ResourceReference[] = [
    { label: 'Ebook issues', kind: 'text', uri: uri('issues.txt'), status: 'available', reason: null, inline: true, lines: [lineRange(indexLines.length)] },
  ];
  if (mediaRoutes.size) {
    const route = mediaRoutes.size === 1 ? mediaRoutes.keys().next().value! : 'media/index.txt';
    indexLines.push('- ' + mediaRoutes.size + ' media original' + (mediaRoutes.size === 1 ? '' : 's') + ' · ' + displayRoute(route));
    indexRefs.push({ label: 'Media', kind: 'text', uri: uri(route), status: 'available', reason: null, inline: true, lines: [lineRange(indexLines.length)] });
  }
  if (hiddenCount > 0) {
    indexLines.push(`- Hidden content (${hiddenSummary}): hidden`);
    indexRefs.push({ label: 'Hidden ebook content', kind: 'text', uri: uri('hidden/reading.txt'), status: 'available', reason: null, inline: true, lines: [lineRange(indexLines.length)] });
  }
  resources.push(['index.txt', {
    type: 'text',
    lines: indexLines,
    references: [
      ...indexRefs,
      ...raw.sections.map(section => ({ label: section.supplemental ? `Linked resource: ${section.title}` : section.title, kind: 'text', uri: uri(`sections/${section.order}/reading.txt`), status: 'available' as const, reason: null, inline: true, lines: indexLinesBySection.get(section.order) ?? [] })),
    ],
    alerts: [],
    raw: raw.navigation ?? [],
    selection: 'ebook navigation',
    representation: 'ebook-navigation',
    processedUnits: raw.sections.length,
    totalUnits: raw.sections.length,
  }]);
  if (hiddenCount > 0) {
    const allBookLines: string[] = [];
    const hiddenBookLines: string[] = [];
    for (const section of raw.sections) {
      const selected = blocksBySection.get(section.order) ?? [];
      const start = selected[0]?.startLine ?? 1, end = selected.at(-1)?.endLine ?? 0;
      const sectionVisibleLines = selected.length ? view.lines.slice(start - 1, end) : [];
      const sectionHiddenLines = (section.hiddenBlocks ?? []).map(item => `[hidden (${item.reason})] ${item.text}`);
      const secAllLines = [
        ...(section.nonlinear ? [`[section ${section.order} "${section.title}" (nonlinear)]`] : []),
        ...sectionVisibleLines,
        ...sectionHiddenLines,
      ];
      const secHiddenOnly = section.nonlinear
        ? [`[section ${section.order} "${section.title}" (nonlinear)]`, ...sectionVisibleLines, ...sectionHiddenLines]
        : sectionHiddenLines;
      resources.push([`all/sections/${section.order}/reading.txt`, {
        type: 'text',
        lines: secAllLines.length ? secAllLines : ['[No static reading blocks. Source in section metadata]'],
        references: [],
        alerts: [],
        selection: `${sectionLabel(section)}: ${section.title} (all)`,
        representation: 'ebook-section-reading',
        processedUnits: 1,
        totalUnits: 1,
      }]);
      resources.push([`hidden/sections/${section.order}/reading.txt`, {
        type: 'text',
        lines: secHiddenOnly.length ? secHiddenOnly : ['(No hidden content in this section)'],
        references: [],
        alerts: [],
        selection: `${sectionLabel(section)}: ${section.title} (hidden)`,
        representation: 'ebook-section-reading',
        processedUnits: 1,
        totalUnits: 1,
      }]);
      allBookLines.push(...secAllLines);
      if (secHiddenOnly.length) {
        if (!section.nonlinear) hiddenBookLines.push(`[section ${section.order} "${section.title}"]`);
        hiddenBookLines.push(...secHiddenOnly);
      }
    }
    resources.push(['all/reading.txt', {
      type: 'text',
      lines: allBookLines.length ? allBookLines : view.lines,
      references: [],
      alerts: [],
      selection: 'ebook reading (all)',
      representation: view.representation,
      processedUnits: raw.sections.length,
      totalUnits: raw.sections.length,
    }]);
    resources.push(['hidden/reading.txt', {
      type: 'text',
      lines: hiddenBookLines.length ? hiddenBookLines : ['(No hidden content in this document)'],
      references: [],
      alerts: [],
      selection: 'ebook hidden content',
      representation: view.representation,
      processedUnits: raw.sections.length,
      totalUnits: raw.sections.length,
    }]);
    if (view.sourceAccounting) {
      view.sourceAccounting.hiddenCount = hiddenCount;
      view.sourceAccounting.hiddenSummary = hiddenSummary;
    }
  }
  view.references.push(...references.values());
  view.units = sectionUnits(raw, sectionExtents);
  if (landmarks.size) {
    const outline: ReadingLandmark[] = [];
    for (const [section, entries] of landmarks) {
      const start = sectionStarts.get(section)!;
      for (const entry of entries.values()) outline.push({ ...entry, line: entry.line + start - 1 });
    }
    view.outlineLandmarks = outline;
  }
  for (const [route, resource] of resources) {
    const match = /^sections\/([1-9]\d*)\/reading\.txt$/u.exec(route);
    if (!match || resource.type !== 'text') continue;
    const number = Number(match[1]), start = sectionStarts.get(number)!;
    const sectionLandmarks = landmarks.get(number);
    if (sectionLandmarks) resource.outlineLandmarks = [...sectionLandmarks.values()];
    const selectedLines = nonemptySections.has(number) ? sectionLines.get(number) ?? new Map<ResourceReference, LineRange[]>() : new Map<ResourceReference, LineRange[]>();
    resource.references = [...selectedLines].map(([reference, lines]) => ({ ...reference, lines: shiftRanges(lines, 1 - start) }));
  }
  return resources;
}
