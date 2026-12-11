import { createHash } from 'node:crypto';
import { SHARP_UNAVAILABLE } from './sharp-runtime.js';
import { integer, WordContext } from './word-context.js';
import { formatOoxmlChartSummary, ooxmlChartData, ooxmlChartTitle, type OoxmlChartData } from './ooxml-charts.js';
import { ooxmlDiagramOutline } from './ooxml-diagrams.js';
import { renderDiagramMermaid } from './mermaid-projection.js';
import { WordDrawings } from './word-drawings.js';
import { WordEmbeddedFonts } from './word-fonts.js';
import { WordGraphBuilder } from './word-graph-builder.js';
import type { Attributes, BuildIssue, BuildRepresentation, Locator, StoryState, WalkContext } from './word-graph-builder.js';
import { planWordImage, wordImageArtifact } from './word-images.js';
import type { WordImageLimits, WordImagePlan } from './word-images.js';
import { materializeEmbeddedObjects, materializeWordEquations } from './word-math-jobs.js';
import { restoreOriginalFields } from './word-original-fields.js';
import type { OriginalDocument } from './word-original-fields.js';
import { bindOriginalWordSymbols } from './word-original-symbols.js';
import type { DocSymbolParagraph } from './doc-binary-symbol-anchors.js';
import { isWord, WordPackage, wordFailures } from './word-package.js';
import type { WordPackageLimits } from './word-package.js';
import { readPlainWordParagraph } from './word-plain-paragraph.js';
import { materializeSymbol, materializeText, reportWordSymbolConflicts, wordSymbolSource } from './word-symbols.js';
import type { Materialized } from './word-symbols.js';
import type { WordGraph, WordIssue, WordObject, WordRepresentation, WordStory } from './word-types.js';
import { attr, lastDescendant } from './word-xml.js';
import type { XmlNode, XmlVisit } from './word-xml.js';
import { DocumentError, MEMORY_EXHAUSTED } from './errors.js';

export type WordBuildLimits = WordPackageLimits & WordImageLimits & {
  maxWordObjects: number;
  maxChartCells?: number;
  maxDiagramNodes?: number;
  maxDiagramConnections?: number;
  maxDiagramDepth?: number;
  mermaidMaxNodes?: number;
  mermaidMaxEdges?: number;
  mermaidMaxNodeChars?: number;
};

export interface WordBuildOptions {
  origin: 'original' | 'normalized';
  limits: WordBuildLimits;
  metafileRenderer: boolean;
  original?: OriginalDocument;
  inspectBodyBlock?: (node: XmlNode) => void;
}

class StoryStream {
  story?: StoryState;
  private root?: XmlNode;
  private ctx?: WalkContext;
  private last?: XmlNode;

  constructor(private readonly builder: WordGraphBuilder,
    private readonly plain?: (node: XmlNode, story: StoryState) => boolean) {}

  begin(node: XmlNode, kind: string, route?: string, attributes?: Attributes): XmlVisit {
    const { story, created } = this.builder.beginStory(node, kind, route, attributes);
    if (!created || !story.walked) return 'skip';
    this.story = story;
    this.root = node;
    this.ctx = this.builder.storyContext(story);
    this.last = undefined;
    return 'stream';
  }

  owns(node: XmlNode): boolean {
    return this.root !== undefined && node.parent === this.root;
  }

  block(node: XmlNode): void {
    if (!this.plain?.(node, this.story!)) this.builder.walk(node, this.story!, null, this.ctx!);
    this.last = node;
  }

  end(node: XmlNode): void {
    if (node !== this.root) return;
    this.builder.endStory(this.story!, this.builder.locator(this.last ? lastDescendant(this.last) : node));
    this.story = this.root = this.ctx = this.last = undefined;
  }
}

function sameRecord(left: Attributes, right: Attributes): boolean {
  return left === right || JSON.stringify(left) === JSON.stringify(right);
}

function contextRelationship(pkg: WordPackage, builder: WordGraphBuilder, name: string, relations = pkg.related(pkg.main, name)) {
  if (relations.length > 1) {
    builder.issue(null, 'CONTEXT_RELATIONSHIP_AMBIGUOUS', `Multiple ${name} relationship definitions; context is unresolved.`, { scope: 'package' });
    return undefined;
  }
  const relation = relations[0];
  if (!relation || relation.external) return undefined;
  builder.usedParts.add(relation.part!);
  return relation;
}

async function contextPart(pkg: WordPackage, builder: WordGraphBuilder, name: string): Promise<XmlNode | undefined> {
  const part = contextRelationship(pkg, builder, name)?.part;
  return part !== undefined && pkg.isXml(part) ? pkg.tree(part) : undefined;
}

async function readBody(pkg: WordPackage, builder: WordGraphBuilder, stream: StoryStream,
  afterChunk?: () => Promise<void> | undefined, inspectBlock?: (node: XmlNode) => void): Promise<void> {
  if (!pkg.isXml(pkg.main)) wordFailures.mismatch('OPC main part is not a supported Word document.');
  builder.enterPart(pkg.main);
  let root: XmlNode | undefined, hasBody = false, rootIsStory = false;
  const strays: Locator[] = [];
  await pkg.stream(pkg.main, {
    open(node) {
      if (!node.parent) {
        if (!isWord(node, 'document')) wordFailures.mismatch('OPC main part is not a supported Word document.');
        root = node;
        rootIsStory = builder.unsupportedMustUnderstand(node);
        return 'stream';
      }
      if (node.parent !== root) return 'keep';
      const body = !hasBody && isWord(node, 'body');
      if (body) hasBody = true;
      if (rootIsStory) return 'skip';
      if (body) return stream.begin(node, 'body', 'body');
      strays.push(builder.locator(node));
      return 'skip';
    },
    element(node) {
      inspectBlock?.(node);
      stream.block(node);
    },
    close(node) {
      if (node !== root) return stream.end(node);
      if (!hasBody) wordFailures.corrupt('Word main document has no body.');
      if (rootIsStory) builder.beginStory(node, 'body', 'body');
    },
  }, afterChunk);
  if (!hasBody) wordFailures.corrupt('Word main document has no body.');
  for (const locator of strays) {
    builder.issue(null, 'DOCUMENT_ROOT_CONTENT_UNSUPPORTED', 'Non-body document root content is retained as unprocessed source evidence.',
      { scope: 'package' }).source = locator;
  }
}

async function readHeadersAndFooters(pkg: WordPackage, builder: WordGraphBuilder, stream: StoryStream,
  afterChunk?: () => Promise<void> | undefined): Promise<void> {
  const usages = new Map<string, Attributes[]>();
  const effective = { header: new Map<unknown, Attributes>(), footer: new Map<unknown, Attributes>() };
  for (const section of (builder.stories[0]?.attributes.sections as Attributes[] | undefined) ?? []) {
    const references = section.references as Attributes[];
    for (const reference of references) {
      if (reference.kind === 'header' || reference.kind === 'footer') effective[reference.kind].set(reference.type, reference);
    }
    for (const kind of ['header', 'footer'] as const) {
      for (const [type, reference] of effective[kind]) {
        if (typeof reference.target !== 'string') continue;
        const key = `${kind}\u0000${reference.target}`;
        let list = usages.get(key);
        if (!list) usages.set(key, list = []);
        list.push({ section: section.index, type, inherited: !references.some(item => sameRecord(item, reference)) });
      }
    }
  }
  for (const kind of ['header', 'footer'] as const) {
    for (const relation of pkg.related(pkg.main, kind)) {
      if (relation.external) {
        builder.issue(null, 'STORY_EXTERNAL', 'External story definition is not fetched.', { scope: 'package' });
        continue;
      }
      const part = relation.part!;
      const unsupported = () => builder.issue(null, 'STORY_XML_UNSUPPORTED', 'Related story has no supported Word root.', { scope: 'package' });
      if (!pkg.isXml(part)) {
        unsupported();
        continue;
      }
      builder.enterPart(part);
      await pkg.stream(part, {
        open(node) {
          if (node.parent) return 'keep';
          if (isWord(node, kind === 'header' ? 'hdr' : 'ftr')) {
            return stream.begin(node, kind, undefined, { relationshipId: relation.id, usages: usages.get(`${kind}\u0000${part}`) ?? [] });
          }
          unsupported();
          return 'skip';
        },
        element(node) { stream.block(node); },
        close(node) { stream.end(node); },
      }, afterChunk);
    }
  }
}

const NOTE_KINDS = ['footnote', 'endnote', 'comment'] as const;
type NoteKind = (typeof NOTE_KINDS)[number];

function noteDefinition(node: XmlNode, kind: NoteKind) {
  const id = attr(node, 'id'), type = attr(node, 'type');
  const separator = kind !== 'comment'
    && (type === 'separator' || type === 'continuationSeparator' || type === 'continuationNotice' || integer(id) < 0);
  return { id, type, separator };
}

async function readNotes(pkg: WordPackage, builder: WordGraphBuilder,
  prepared?: ReadonlyMap<string, XmlNode>): Promise<void> {
  for (const kind of NOTE_KINDS) {
    for (const relation of pkg.related(pkg.main, `${kind}s`)) {
      if (relation.external) {
        builder.issue(null, 'STORY_EXTERNAL', 'External note/comment part is not fetched.', { scope: 'package' });
        continue;
      }
      const part = relation.part!;
      if (!pkg.isXml(part)) continue;
      builder.usedParts.add(part);
      builder.enterPart(part);
      const element = (node: XmlNode) => {
        if (!isWord(node, kind)) {
          builder.issue(null, 'STORY_CONTAINER_UNSUPPORTED', 'Unknown note/comment container child is retained by the part inventory.', { scope: 'package' });
          return;
        }
        const { id, type, separator } = noteDefinition(node, kind);
        builder.story(node, kind, id === undefined ? undefined : `${kind}s/${id}`, { noteId: id ?? null, noteType: type ?? null,
          author: attr(node, 'author') ?? null, date: attr(node, 'date') ?? null, excludedFromDefault: separator });
      };
      const saved = prepared?.get(part);
      if (saved) for (const child of saved.children) element(child);
      else await pkg.stream(part, { open: node => node.parent ? 'keep' : 'stream', element });
    }
  }
}

function noteKey(kind: unknown, id: unknown): string {
  return `${String(kind)}\u0000${id === null || id === undefined ? '' : `=${String(id)}`}`;
}

function resolveNotes(builder: WordGraphBuilder): void {
  const stories = new Map<string, string>();
  for (const story of builder.stories) {
    const name = noteKey(story.kind, story.attributes.noteId);
    if (!stories.has(name)) stories.set(name, story.id);
  }
  for (const note of builder.notes) {
    const target = stories.get(noteKey(note.attributes.noteKind, note.attributes.noteId));
    if (target !== undefined) note.attributes.storyRef = target;
    else builder.issue(note, 'NOTE_REFERENCE_UNRESOLVED', 'Note/comment anchor has no matching story definition.');
  }
}

function classifyParts(pkg: WordPackage, builder: WordGraphBuilder): void {
  for (const part of pkg.parts) {
    const name = part.name.toLowerCase(), type = (part.contentType ?? '').toLowerCase();
    if (builder.usedParts.has(part.name)) part.disposition = part.storyIds.length ? 'story' : 'context-or-asset';
    else if ((part.contentType ?? '').startsWith('image/')) part.disposition = part.referencedBy.length ? 'media-evidence' : 'unreferenced-media';
    else if (['core-properties', 'extended-properties', 'custom-properties', 'fonttable', 'theme'].some(token => type.includes(token))) {
      part.disposition = 'metadata-evidence';
    } else if (type.includes('oleobject') || name.includes('/embeddings/')) part.disposition = 'embedded-evidence';
    else {
      builder.issue(null, 'PACKAGE_PART_UNEXPLAINED', `Package part ${part.name} is inventoried but not semantically interpreted.`, { scope: 'package' }).part = part.name;
    }
    const relations = pkg.relationships.get(part.name);
    part.activeOrExternal = name.includes('activex') || type.includes('oleobject')
      || (relations !== undefined && [...relations.values()].some(relation => relation.external));
  }
}

async function planImages(pkg: WordPackage, builder: WordGraphBuilder, drawings: WordDrawings, options: WordBuildOptions,
  plans = new Map<string, WordImagePlan>()): Promise<void> {
  for (const job of drawings.imageJobs) {
    let plan = plans.get(job.part);
    if (!plan) {
      try { plan = await planWordImage(pkg.bytesSync(job.part), options.limits, options.metafileRenderer, pkg.partMap.get(job.part)?.contentType ?? undefined); }
      catch (error) {
        if (!(error instanceof DocumentError) || error.code === 'FS_ABORTED' || error.reason === MEMORY_EXHAUSTED) throw error;
        plan = { status: 'unavailable', details: { backend: 'word-image-reader', sourceFormat: null, failureStage: 'read',
          failureReason: 'package-part-unreadable', message: error.message } };
      }
      plans.set(job.part, plan);
    }
    const attributes = job.object.attributes;
    const artifact = plan.status === 'ready' ? wordImageArtifact(plan, { part: job.part }, options.limits, job) : undefined;
    if (plan.status === 'ready' && artifact) {
      attributes[job.key] = artifact;
      job.representation.artifact = artifact;
      Object.assign(job.representation.provenance, plan.provenance, job.crop && { crop: job.crop }, job.fillRect && { fillRect: job.fillRect });
      if (plan.provenance.isVector || job.crop || job.fillRect) job.representation.origin = 'deterministic-transform';
      if (job.key === 'image' && !attributes.excludedFromDefault) attributes.disposition = 'represented';
      builder.dropped.add(job.issue);
      continue;
    }
    delete attributes[job.key];
    builder.dropped.add(job.representation);
    if (plan.status === 'too-large') {
      attributes.disposition = attributes.excludedFromDefault ? 'excluded' : 'unresolved';
      Object.assign(job.issue, { code: 'IMAGE_BUDGET_EXCEEDED', message: plan.message });
    } else if (plan.status === 'unavailable') {
      const emptyNormalized = options.origin === 'normalized' && plan.details.sourceBytes === 0;
      job.issue.details = {
        target: job.part,
        sourceMediaType: pkg.partMap.get(job.part)?.contentType ?? null,
        ...plan.details,
        ...(emptyNormalized ? { failureReason: 'normalized-empty-image', origin: 'normalized' } : {}),
      };
      if (emptyNormalized) {
        job.issue.message = 'Converted image media part is 0 bytes (empty after DOC normalization); inspect layout/index.txt or original DOC.';
      } else if (plan.details.failureReason === SHARP_UNAVAILABLE && typeof plan.details.message === 'string') {
        job.issue.message = plan.details.message;
      }
    } else {
      job.issue.message = 'Saved image has an empty source crop after pixel rounding.';
      job.issue.details = { target: job.part, crop: job.crop, fillRect: job.fillRect, failureReason: 'word-image-crop-invalid' };
    }
  }
}

interface OriginalFacts { legacy: Attributes; bindings?: Attributes }

function finishGraph(pkg: Pick<WordPackage, 'main' | 'parts' | 'relationships'>, builder: WordGraphBuilder, extra: Materialized, sourceSha256: string,
  original?: OriginalFacts, includeInventory = true): WordGraph {
  const { dropped } = builder;
  const issues = builder.issues.filter(issue => !dropped.has(issue));
  for (const [index, issue] of issues.entries()) issue.id = `issue-${index + 1}`;
  const representations = builder.representations.filter(representation => !dropped.has(representation));
  for (const [index, representation] of representations.entries()) representation.id = `rep-${index + 1}`;
  for (const issue of extra.issues) issues.push(issue);
  for (const representation of extra.representations) representations.push(representation);
  const issueIds = (list: readonly BuildIssue[]) => {
    const ids: string[] = [];
    for (const issue of list) if (!dropped.has(issue)) ids.push(issue.id);
    return ids;
  };
  for (const representation of representations) {
    if (representation.issueIds) (representation as { issueIds: unknown }).issueIds = issueIds(representation.issueIds);
  }
  const dispositions: Record<string, number> = {};
  let responsibility = 0;
  for (const object of builder.objects) {
    const ids: string[] = [];
    for (const representation of object.representationIds as BuildRepresentation[]) {
      if (!dropped.has(representation)) ids.push(representation.id);
    }
    const built = object as unknown as WordObject;
    built.issueIds = issueIds(object.issueIds);
    built.representationIds = ids;
    if (object.childIds.length === 0) built.childIds = [];
    if ('disposition' in object.attributes) {
      const disposition = String(object.attributes.disposition);
      dispositions[disposition] = (dispositions[disposition] ?? 0) + 1;
      responsibility++;
    }
  }
  const inventory: Attributes | undefined = includeInventory ? {
    parts: pkg.parts, relationships: [...pkg.relationships.values()].flatMap(table => [...table.values()]),
    branches: builder.branches, complete: true,
    ...(builder.metadata.length && { metadata: builder.metadata }),
  } : undefined;
  return {
    schemaVersion: 'word-graph-v1',
    source: { format: 'docx', origin: builder.origin, sha256: sourceSha256, mainPart: pkg.main,
      ...(original && { originalFormat: 'doc', originalSha256: original.legacy.originalSha256 }) },
    stories: builder.stories as unknown as WordStory[],
    objects: builder.objects as unknown as WordObject[],
    representations: representations as unknown as WordRepresentation[],
    issues: issues as unknown as WordIssue[],
    ...(inventory && { inventory }),
    coverage: { status: 'accounted-with-limitations', responsibilityCount: responsibility, dispositions,
      unexplainedPartCount: includeInventory ? pkg.parts.filter(part => part.disposition === 'unexplained').length : 0,
      sourceCoverage: 'accounted', semanticFidelity: 'not-proven' },
    ...(original && { legacy: original.legacy }),
    ...(original?.bindings && { originalFieldBindings: original.bindings }),
  };
}

async function readContext(pkg: WordPackage, builder: WordGraphBuilder): Promise<void> {
  builder.usedParts.add('[Content_Types].xml');
  for (const part of pkg.parts) if (part.name.endsWith('.rels')) builder.usedParts.add(part.name);
  const styles = await contextPart(pkg, builder, 'styles');
  const numbering = await contextPart(pkg, builder, 'numbering');
  let theme: XmlNode | undefined;
  try { theme = await contextPart(pkg, builder, 'theme'); } catch { theme = undefined; }
  contextRelationship(pkg, builder, 'settings');
  const fontTables = pkg.related(pkg.main, 'fontTable');
  const fontTable = contextRelationship(pkg, builder, 'fontTable', fontTables);
  const embedded = fontTable?.part && !fontTable.target.includes('#') && pkg.isXml(fontTable.part)
    ? await WordEmbeddedFonts.read(pkg, fontTable.part, builder.usedParts)
    : fontTables.length ? WordEmbeddedFonts.unavailable(pkg, fontTables.length > 1 ? 'ambiguous-font-table' : 'font-table-unresolved', fontTable?.part) : undefined;
  builder.context = new WordContext(styles, numbering, theme, embedded);
}

function materializeGraphText(builder: WordGraphBuilder, extra: Materialized, original?: OriginalDocument): void {
  const originalSymbols = bindOriginalWordSymbols(builder, original?.legacy.symbolParagraphs as DocSymbolParagraph[] | undefined);
  for (const object of builder.objects) {
    if (object.attributes.excludedFromDefault) continue;
    if (object.kind === 'text') materializeText(extra, object, builder.context.themeFonts, builder.context.embeddedFonts, originalSymbols.get(object));
    else if (object.kind === 'symbol') materializeSymbol(extra, object, builder.context.embeddedFonts);
    else if (object.kind === 'paragraph') {
      const numbering = object.attributes.numbering as { status?: string; provenance?: { symbols?: Attributes[] } } | undefined;
      if (numbering?.status !== 'unresolved' && numbering?.provenance?.symbols) {
        numbering.provenance.symbols = numbering.provenance.symbols.map(mapping => wordSymbolSource(mapping, object));
        reportWordSymbolConflicts(extra, object, numbering.provenance.symbols);
      }
    }
  }
  materializeWordEquations(builder, extra);
}

function formatWordChartText(title: string, data: OoxmlChartData, imageRoute?: string): string {
  const cell = (value: string) => value.replace(/\r\n?|\n/gu, ' ').replaceAll('|', '\\|').trim();
  const summary = formatOoxmlChartSummary(data);
  const parts = [title ? `chart: ${title}` : 'chart'];
  if (summary) parts.push(summary);
  const head = imageRoute ? `[${parts.join('; ')} — inspect ${imageRoute}]` : `[${parts.join('; ')}]`;
  const lines = [
    head,
    `| ${data.columns.map(cell).join(' | ')} |`,
    `| ${data.columns.map(() => '---').join(' | ')} |`,
    ...data.rows.map(row => `| ${row.map(cell).join(' | ')} |`),
  ];
  return lines.join('\n');
}

async function materializeWordChartsAndDiagrams(
  pkg: WordPackage,
  builder: WordGraphBuilder,
  drawings: WordDrawings,
  limits: WordBuildLimits,
): Promise<void> {
  for (const job of drawings.chartJobs) {
    try {
      const root = await pkg.tree(job.part);
      const title = ooxmlChartTitle(root);
      const data = ooxmlChartData(root, { maxChartCells: limits.maxChartCells });
      if (data) {
        job.object.attributes.chart = {
          ...(title ? { title } : {}),
          columns: data.columns,
          rows: data.rows,
          chartTypes: data.chartTypes,
          ...(data.grouping ? { grouping: data.grouping } : {}),
          ...(data.axes?.length ? { axes: data.axes } : {}),
        };
        job.object.attributes.disposition = 'represented';
        const imageRoute = job.object.attributes.drawingLocator ? `${job.object.route}/image.png` : undefined;
        builder.representation(job.object, formatWordChartText(title, data, imageRoute));
        continue;
      }
      if (title) job.object.attributes.chart = { title };
    } catch {
    }
    builder.issue(job.object, 'DRAWING_CONTENT_UNSUPPORTED',
      'Embedded chart has no readable cached series data; inspect the rendered drawing or page image.');
  }
  for (const job of drawings.diagramJobs) {
    try {
      const root = await pkg.tree(job.part);
      const outline = ooxmlDiagramOutline(root, undefined, {
        maxNodes: limits.maxDiagramNodes,
        maxConnections: limits.maxDiagramConnections,
        maxDepth: limits.maxDiagramDepth,
      });
      if (outline.points.length) {
        job.object.attributes.diagram = {
          points: outline.points,
          truncated: outline.truncated,
          ...(outline.layoutKind ? { layoutKind: outline.layoutKind } : {}),
        };
        job.object.attributes.disposition = 'represented';
        const imageRoute = job.object.attributes.drawingLocator ? `${job.object.route}/image.png` : undefined;
        const mermaidLines = renderDiagramMermaid(outline, limits);
        const layoutTag = outline.layoutKind ? ` (${outline.layoutKind})` : '';
        const head = mermaidLines
          ? `[diagram${layoutTag}${imageRoute ? ` — inspect ${imageRoute}` : ''}]`
          : `[diagram${layoutTag}: text only${imageRoute ? ` — inspect ${imageRoute}` : ''}]`;
        const bodyLines = mermaidLines
          ?? outline.points.map(point => `${'  '.repeat(Math.max(0, point.depth - 1))}- ${point.sibTransition ? `[${point.sibTransition}] ` : ''}${point.text}`);
        builder.representation(job.object, [head, ...bodyLines].join('\n'));
        continue;
      }
    } catch {
    }
    builder.issue(job.object, 'DRAWING_CONTENT_UNSUPPORTED',
      'Embedded SmartArt diagram has no readable text outline; inspect the rendered drawing or page image.');
  }
}

async function materializeReading(pkg: WordPackage, builder: WordGraphBuilder, drawings: WordDrawings, extra: Materialized,
  sourceSha256: string, limits: WordBuildLimits, original?: OriginalDocument): Promise<void> {
  materializeGraphText(builder, extra, original);
  if (drawings.chartJobs.length || drawings.diagramJobs.length) await materializeWordChartsAndDiagrams(pkg, builder, drawings, limits);
  if (drawings.embeddedJobs.length) await materializeEmbeddedObjects(builder, drawings.embeddedJobs, pkg, sourceSha256);
}

const BODY_BATCH_OBJECTS = 8192;
const BODY_BATCH_LIMIT = 4 * BODY_BATCH_OBJECTS;
const BODY_BATCH_FALLBACK = Symbol('Word reading needs the persistent graph');
const BODY_NOTE_BYTES = 128 * 1024;

async function prepareBatchNotes(pkg: WordPackage) {
  const parts = new Map<string, XmlNode>(), targets = new Set<string>();
  let bytes = 0;
  for (const kind of NOTE_KINDS) {
    for (const relation of pkg.related(pkg.main, `${kind}s`)) {
      const part = relation.part;
      if (!part || !pkg.isXml(part)) continue;
      let root = parts.get(part);
      if (!root) {
        bytes += pkg.partMap.get(part)!.bytes;
        if (bytes > BODY_NOTE_BYTES) return undefined;
        root = await pkg.tree(part);
        parts.set(part, root);
      }
      for (const node of root.children) {
        if (!isWord(node, kind)) continue;
        const { id, separator } = noteDefinition(node, kind);
        if (!separator && (node.children.length || node.text.trim())) return undefined;
        targets.add(noteKey(kind, id));
      }
    }
  }
  return { parts, targets };
}

export interface PlainWordBodyBatch {
  lines: ReadonlyMap<number, readonly string[]>;
  paragraphs: number;
  texts: number;
  hasText: boolean;
}

export async function readWordBodyBatches(pkg: WordPackage, options: Omit<WordBuildOptions, 'origin' | 'original'> & { origin: 'original' },
  sourceSha256: string, lineWidth: number,
  project: (graph: WordGraph, plain: PlainWordBodyBatch) => void): Promise<number | undefined> {
  const drawings = new WordDrawings(), plans = new Map<string, WordImagePlan>();
  const builder = new WordGraphBuilder(pkg, options.origin, options.limits.maxWordObjects, drawings, false);
  const plain = new Map<number, string[]>();
  let paragraphs = 0, texts = 0, hasText = false;
  const stream = new StoryStream(builder, (node, story) => {
    if (story.value.kind !== 'body' || story.fields.length) return false;
    const read = readPlainWordParagraph(node, builder, lineWidth);
    if (!read) return false;
    builder.recordPlainParagraph(story, read.texts);
    paragraphs++;
    texts += read.texts;
    hasText ||= read.hasText;
    if (read.line) {
      const boundary = story.value.rootIds.length;
      const lines = plain.get(boundary);
      if (lines) lines.push(read.line);
      else plain.set(boundary, [read.line]);
    }
    return true;
  });
  await readContext(pkg, builder);
  const preparedNotes = await prepareBatchNotes(pkg);
  if (!preparedNotes) return undefined;
  const { parts: noteParts, targets: noteTargets } = preparedNotes;
  async function flush() {
    if (builder.notes.some(note => noteTargets.has(noteKey(note.attributes.noteKind, note.attributes.noteId)))) {
      throw BODY_BATCH_FALLBACK;
    }
    resolveNotes(builder);
    await planImages(pkg, builder, drawings, options, plans);
    const extra: Materialized = { issues: [], representations: [] };
    await materializeReading(pkg, builder, drawings, extra, sourceSha256, options.limits);
    project(finishGraph(pkg, builder, extra, sourceSha256, undefined, false), { lines: plain, paragraphs, texts, hasText });
    builder.drainReadingBatch(stream.story);
    drawings.imageJobs.length = drawings.embeddedJobs.length = drawings.chartJobs.length = drawings.diagramJobs.length = 0;
    plain.clear();
    paragraphs = texts = 0;
    hasText = false;
  }
  function afterChunk() {
    if (builder.objects.length > BODY_BATCH_LIMIT) throw BODY_BATCH_FALLBACK;
    if (!stream.story?.fields.length && builder.objects.length + paragraphs + texts >= BODY_BATCH_OBJECTS) return flush();
    return undefined;
  }
  try {
    await readBody(pkg, builder, stream, afterChunk);
    await flush();
    await readHeadersAndFooters(pkg, builder, stream, afterChunk);
    await readNotes(pkg, builder, noteParts);
    classifyParts(pkg, builder);
    await flush();
    return pkg.parts.filter(part => part.disposition === 'unexplained').length;
  } catch (error) {
    if (error !== BODY_BATCH_FALLBACK) throw error;
    return undefined;
  }
}

export function buildWordTableFragment(table: XmlNode, part: string, maxObjects: number, sourceSha256: string): WordGraph {
  const partRecord = { name: part, bytes: 0, contentType: null, referencedBy: [], parseStatus: 'safe-xml' as const,
    disposition: 'body', storyIds: [] };
  const source: Pick<WordPackage, 'main' | 'parts' | 'partMap' | 'relationships'> = {
    main: part, parts: [partRecord], partMap: new Map([[part, partRecord]]), relationships: new Map(),
  };
  const builder = new WordGraphBuilder(source, 'original', maxObjects, new WordDrawings());
  builder.enterPart(part);
  const stream = new StoryStream(builder);
  if (stream.begin(table, 'body', 'body') === 'stream') {
    stream.block(table);
    stream.end(table);
  }
  const extra: Materialized = { issues: [], representations: [] };
  materializeGraphText(builder, extra);
  return finishGraph(source, builder, extra, sourceSha256, undefined, false);
}

export async function buildWordGraph(bytes: Buffer, options: WordBuildOptions, signal?: AbortSignal): Promise<WordGraph> {
  const pkg = await WordPackage.open(bytes, options.limits, signal);
  const sourceSha256 = createHash('sha256').update(bytes).digest('hex');
  const drawings = new WordDrawings();
  const builder = new WordGraphBuilder(pkg, options.origin, options.limits.maxWordObjects, drawings);
  await readContext(pkg, builder);
  const stream = new StoryStream(builder);
  await readBody(pkg, builder, stream, undefined, options.inspectBodyBlock);
  await readHeadersAndFooters(pkg, builder, stream);
  await readNotes(pkg, builder);
  resolveNotes(builder);
  classifyParts(pkg, builder);
  await planImages(pkg, builder, drawings, options);
  const extra: Materialized = { issues: [], representations: [] };
  let original: OriginalFacts | undefined;
  if (options.original) {
    original = { legacy: options.original.legacy };
    if (options.original.preparation) {
      const { report, bound } = await restoreOriginalFields(pkg, builder, options.original, sourceSha256, options.limits, extra);
      original.bindings = report;
      for (let at = builder.equationJobs.length - 1; at >= 0; at--) if (bound.has(builder.equationJobs[at]!.object)) builder.equationJobs.splice(at, 1);
    }
  }
  await materializeReading(pkg, builder, drawings, extra, sourceSha256, options.limits, options.original);
  return finishGraph(pkg, builder, extra, sourceSha256, original);
}
