import { inkEvidence } from '../office/ink.js';
import { diagramPointText } from '../office/ooxml-diagrams.js';
import { wordObjectPath } from '../word/word-routes.js';
import { wordObjectImageRoute } from './word-image-routes.js';
import type { MediaPart } from '../image/media-containers.js';
import { wordPackageMedia } from '../office/ooxml-media.js';
import { createHash } from 'node:crypto';
import { SHARP_UNAVAILABLE } from '../image/sharp-runtime.js';
import { integer, WordContext } from './word-context.js';
import { chartDetailLines } from '../office/chart-analysis.js';
import { formatOoxmlChartSummary, ooxmlChartData, ooxmlChartTitle, collectOoxmlChartFormulas, type OoxmlChartData } from '../office/ooxml-charts.js';
import { resolveEmbeddedChartWorkbookFormula } from '../office/ooxml-chart-fallback.js';
import { enrichOoxmlDiagramWithDrawing, ooxmlDiagramDataModelDrawingRelId, ooxmlDiagramOutline } from '../office/ooxml-diagrams.js';
import { renderDiagramMermaid } from '../mermaid-projection.js';
import { materializeWordAltChunks } from './word-altchunk.js';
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
import type { DocSymbolParagraph } from '../doc/doc-binary-symbol-anchors.js';
import { isWord, WordPackage, wordFailures } from './word-package.js';
import type { WordPackageLimits } from './word-package.js';
import { readPlainWordParagraph } from './word-plain-paragraph.js';
import { materializeSymbol, materializeText, reportWordSymbolConflicts, wordSymbolSource } from './word-symbols.js';
import type { Materialized } from './word-symbols.js';
import type { WordGraph, WordIssue, WordObject, WordRepresentation, WordStory } from './word-types.js';
import { attr, lastDescendant } from './word-xml.js';
import type { XmlNode, XmlVisit } from './word-xml.js';
import { DocumentError, MEMORY_EXHAUSTED } from '../errors.js';

export type WordBuildLimits = WordPackageLimits & WordImageLimits & {
  maxWordObjects?: number;
  maxChartCells?: number;
  maxChartFallbackBytes?: number;
  maxDiagramNodes?: number;
  maxDiagramConnections?: number;
  maxDiagramDepth?: number;
  mermaidMaxNodes?: number;
  mermaidMaxEdges?: number;
  mermaidMaxNodeChars?: number;
  maxAltChunkBytes?: number;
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

function collectCommentParaIds(node: XmlNode): string[] {
  const ids: string[] = [];
  const stack: XmlNode[] = [node];
  while (stack.length) {
    const cur = stack.pop()!;
    if (isWord(cur, 'p')) {
      for (let i = 0; i < cur.attrs.length; i += 2) {
        const name = cur.attrs[i]!;
        if (name === 'paraId' || name.endsWith(':paraId')) {
          const val = cur.attrs[i + 1]?.trim();
          if (val) ids.push(val);
        }
      }
    }
    for (let i = cur.children.length - 1; i >= 0; i--) stack.push(cur.children[i]!);
  }
  return ids;
}

interface CommentExtendedRecord {
  paraId: string;
  paraIdParent?: string;
  done: boolean;
}

async function readCommentsExtended(pkg: WordPackage, builder: WordGraphBuilder): Promise<CommentExtendedRecord[]> {
  const parts = new Set<string>();
  for (const relation of pkg.related(pkg.main, 'commentsExtended')) {
    if (!relation.external && relation.part && pkg.isXml(relation.part)) parts.add(relation.part);
  }
  for (const [name] of pkg.partMap) {
    if (name.toLowerCase().endsWith('/commentsextended.xml') && pkg.isXml(name)) parts.add(name);
  }
  const records: CommentExtendedRecord[] = [];
  for (const part of parts) {
    builder.usedParts.add(part);
    try {
      const root = await pkg.tree(part);
      for (const childNode of root.children) {
        if (childNode.local !== 'commentEx') continue;
        let paraId: string | undefined;
        let paraIdParent: string | undefined;
        let done = false;
        for (let i = 0; i < childNode.attrs.length; i += 2) {
          const key = childNode.attrs[i]!;
          const local = key.includes(':') ? key.slice(key.indexOf(':') + 1) : key;
          const val = childNode.attrs[i + 1]?.trim();
          if (local === 'paraId' && val) paraId = val;
          else if (local === 'paraIdParent' && val) paraIdParent = val;
          else if (local === 'done') done = val === '1' || val === 'true';
        }
        if (paraId) records.push({ paraId, ...(paraIdParent ? { paraIdParent } : {}), done });
      }
    } catch {
      // Best-effort metadata read for commentsExtended.xml
    }
  }
  return records;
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
        const paraIds = kind === 'comment' ? collectCommentParaIds(node) : [];
        builder.story(node, kind, id === undefined ? undefined : `${kind}s/${id}`, { noteId: id ?? null, noteType: type ?? null,
          author: attr(node, 'author') ?? null, date: attr(node, 'date') ?? null, excludedFromDefault: separator,
          ...(paraIds.length ? { paraIds } : {}) });
      };
      const saved = prepared?.get(part);
      if (saved) for (const child of saved.children) element(child);
      else await pkg.stream(part, { open: node => node.parent ? 'keep' : 'stream', element });
    }
  }
  const extended = await readCommentsExtended(pkg, builder);
  if (extended.length) {
    const commentByParaId = new Map<string, (typeof builder.stories)[number]>();
    for (const story of builder.stories) {
      if (story.kind !== 'comment') continue;
      const ids = story.attributes.paraIds;
      if (Array.isArray(ids)) {
        for (const pid of ids) {
          if (typeof pid === 'string') commentByParaId.set(pid.toUpperCase(), story);
        }
      }
    }
    for (const rec of extended) {
      const target = commentByParaId.get(rec.paraId.toUpperCase());
      if (!target) continue;
      target.attributes.resolved = rec.done;
      if (rec.paraIdParent) {
        const parent = commentByParaId.get(rec.paraIdParent.toUpperCase());
        if (parent && parent !== target) {
          target.attributes.parentCommentId = parent.attributes.noteId ?? null;
          target.attributes.parentCommentRoute = parent.route;
          const replies = (parent.attributes.replyRoutes ??= []) as string[];
          if (!replies.includes(target.route)) replies.push(target.route);
        }
      }
    }
  }
}

function resolveTextboxChains(builder: WordGraphBuilder): void {
  const byChain = new Map<string, (typeof builder.stories)[number][]>();
  for (const story of builder.stories) {
    if (story.kind !== 'textbox') continue;
    const chainId = story.attributes.textboxChainId;
    if (typeof chainId !== 'string' || !chainId) continue;
    const list = byChain.get(chainId) ?? [];
    list.push(story);
    byChain.set(chainId, list);
  }
  for (const [, chain] of byChain) {
    if (chain.length < 2) continue;
    chain.sort((a, b) => Number(a.attributes.textboxChainSeq ?? 0) - Number(b.attributes.textboxChainSeq ?? 0));
    const headRoute = chain[0]!.route;
    for (let i = 0; i < chain.length; i++) {
      const story = chain[i]!;
      story.attributes.chainLength = chain.length;
      story.attributes.chainIndex = i + 1;
      story.attributes.chainHeadRoute = headRoute;
      if (i > 0) story.attributes.prevTextboxRoute = chain[i - 1]!.route;
      if (i + 1 < chain.length) story.attributes.nextTextboxRoute = chain[i + 1]!.route;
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
    else if (/^(?:image|audio|video)\//u.test(type)) part.disposition = part.referencedBy.length ? 'media-evidence' : 'unreferenced-media';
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
  original?: OriginalFacts, includeInventory = true, media?: MediaPart[]): WordGraph {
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
    source: { format: 'docx', origin: builder.origin, sha256: sourceSha256, mainPart: pkg.main,
      ...(original && { originalFormat: 'doc', originalSha256: original.legacy.originalSha256 }) },
    stories: builder.stories as unknown as WordStory[],
    objects: builder.objects as unknown as WordObject[],
    representations: representations as unknown as WordRepresentation[],
    issues: issues as unknown as WordIssue[],
    ...(inventory && { inventory }),
    ...(media?.length && { media }),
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

function formatWordChartText(title: string, data: OoxmlChartData, route: string): string {
  const cell = (value: string) => value.replace(/\r\n?|\n/gu, ' ').replaceAll('|', '\\|').trim();
  const summary = formatOoxmlChartSummary(data);
  const parts = [title ? `chart: ${title}` : 'chart'];
  if (summary) parts.push(summary);
  parts.push(wordObjectPath(route));
  const head = '[' + parts.join('; ') + ']';
  const lines = [
    head,
    ...chartDetailLines(data),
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
  const readWordChartEmbeddedWorkbook = async (chartPart: string): Promise<{ part: string; bytes: Buffer } | undefined> => {
    const rels = pkg.relationships.get(chartPart);
    if (!rels) return undefined;
    for (const rel of rels.values()) {
      if (rel.external || !rel.part) continue;
      const part = rel.part;
      const isWorkbook = rel.type.endsWith('/package') || rel.type.endsWith('/oleObject') || /\.xlsx?$/iu.test(part);
      if (!isWorkbook || !pkg.partMap.has(part)) continue;
      const info = pkg.partMap.get(part)!;
      const maxBytes = limits.maxChartFallbackBytes ?? 8 * 1024 * 1024;
      if (info.bytes === 0 || info.bytes > maxBytes) return { part, bytes: Buffer.alloc(0) };
      return { part, bytes: pkg.bytesSync(part) };
    }
    return undefined;
  };

  for (const job of drawings.chartJobs) {
    try {
      const root = await pkg.tree(job.part);
      const fallback = await resolveEmbeddedChartWorkbookFormula(
        root,
        job.part,
        readWordChartEmbeddedWorkbook,
        {
          maxNestingDepth: limits.maxNestingDepth,
          maxArchiveEntries: limits.maxArchiveEntries,
          maxUncompressedBytes: limits.maxUncompressedBytes,
          maxArtifactBytes: limits.maxArtifactBytes,
        },
      );
      const title = ooxmlChartTitle(root, undefined, fallback.resolveFormula);
      const data = ooxmlChartData(root, {
        maxChartCells: limits.maxChartCells,
        resolveFormula: fallback.resolveFormula,
      });
      if (data) {
        job.object.attributes.chart = {
          ...(title ? { title } : {}),
          columns: data.columns,
          rows: data.rows,
          chartTypes: data.chartTypes,
          analysis: data.analysis,
          formulas: data.formulas,
          ...(data.grouping ? { grouping: data.grouping } : {}),
          ...(data.axes?.length ? { axes: data.axes } : {}),
          ...(data.valueSource ? { valueSource: data.valueSource } : {}),
          ...(fallback.sourceWorkbookPart ? { sourceWorkbookPart: fallback.sourceWorkbookPart } : {}),
        };
        job.object.attributes.disposition = 'represented';
        builder.representation(job.object, formatWordChartText(title, data, job.object.route));
        continue;
      }
      const formulas = collectOoxmlChartFormulas(root);
      if (title || formulas.length || fallback.sourceWorkbookPart) {
        job.object.attributes.chart = {
          ...(title ? { title } : {}),
          ...(formulas.length ? { formulas } : {}),
          ...(fallback.sourceWorkbookPart ? { sourceWorkbookPart: fallback.sourceWorkbookPart } : {}),
        };
      }
    } catch {
    }
    builder.issue(job.object, 'DRAWING_CONTENT_UNSUPPORTED',
      'Embedded chart has no readable cached series data; inspect the rendered drawing or page image.');
  }
  for (const job of drawings.diagramJobs) {
    try {
      const root = await pkg.tree(job.part);
      const diagramOpts = {
        maxNodes: limits.maxDiagramNodes,
        maxConnections: limits.maxDiagramConnections,
        maxDepth: limits.maxDiagramDepth,
      };
      let outline = ooxmlDiagramOutline(root, undefined, diagramOpts);
      const drawingRelId = ooxmlDiagramDataModelDrawingRelId(root);
      let drawingPart: string | undefined;
      const dataRels = pkg.relationships.get(job.part);
      const mainRels = pkg.relationships.get(pkg.main);
      if (drawingRelId) {
        drawingPart = dataRels?.get(drawingRelId)?.part ?? mainRels?.get(drawingRelId)?.part ?? undefined;
      }
      if (!drawingPart && dataRels) {
        for (const rel of dataRels.values()) {
          if (!rel.external && rel.part && rel.type.endsWith('/diagramDrawing')) { drawingPart = rel.part; break; }
        }
      }
      if (!drawingPart && mainRels) {
        for (const rel of mainRels.values()) {
          if (!rel.external && rel.part && rel.type.endsWith('/diagramDrawing')) { drawingPart = rel.part; break; }
        }
      }
      if (drawingPart && pkg.partMap.has(drawingPart)) {
        try {
          builder.usedParts.add(drawingPart);
          const drawingRoot = await pkg.tree(drawingPart);
          outline = enrichOoxmlDiagramWithDrawing(outline, drawingRoot, undefined, diagramOpts) ?? outline;
        } catch {
          // ignore malformed companion drawing*.xml
        }
      }
      if (outline.points.length) {
        job.object.attributes.diagram = {
          points: outline.points,
          truncated: outline.truncated,
          ...(outline.layoutKind ? { layoutKind: outline.layoutKind } : {}),
          ...(outline.source ? { source: outline.source } : {}),
          ...(outline.embeddedImageCount ? { embeddedImageCount: outline.embeddedImageCount } : {}),
        };
        job.object.attributes.disposition = 'represented';
        const imageRoute = job.object.attributes.drawingLocator ? wordObjectImageRoute(job.object) : undefined;
        const mermaidLines = outline.source !== 'drawing-fallback' ? renderDiagramMermaid(outline, limits) : undefined;
        const layoutTag = outline.layoutKind ? ` (${outline.layoutKind})` : '';
        const imageNote = outline.embeddedImageCount ? `; ${outline.embeddedImageCount} embedded image${outline.embeddedImageCount === 1 ? '' : 's'}` : '';
        const sourceNote = outline.source === 'drawing-fallback' ? '; from drawing fallback' : '';
        const head = mermaidLines
          ? `[diagram${layoutTag} · layout order${imageNote}${imageRoute ? ` — inspect ${imageRoute}` : ''}]`
          : `[diagram${layoutTag}: text only${imageNote}${sourceNote}${imageRoute ? ` — inspect ${imageRoute}` : ''}]`;
        const bodyLines = mermaidLines
          ?? outline.points.map(point => `${'  '.repeat(Math.max(0, point.depth - 1))}- ${diagramPointText(point)}`);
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
  const knownInk = new Map<string, ReturnType<typeof inkEvidence>>();
  for (const { object, part, relationshipId, transform } of drawings.inkJobs) {
    if (!pkg.partMap.has(part) || !pkg.isXml(part)) continue;
    if (!knownInk.has(part)) {
      try { knownInk.set(part, inkEvidence(await pkg.tree(part))); }
      catch (error) {
        if (!(error instanceof Error && 'code' in error && error.code === 'DOCUMENT_CORRUPT')) throw error;
        knownInk.set(part, undefined);
      }
    }
    const evidence = knownInk.get(part);
    if (!evidence) continue;
    builder.usedParts.add(part);
    object.attributes.ink = { ...evidence, part, relationshipId, transform, previewPart: object.attributes.target };
  }
  if (drawings.chartJobs.length || drawings.diagramJobs.length) await materializeWordChartsAndDiagrams(pkg, builder, drawings, limits);
  if (drawings.embeddedJobs.length) await materializeEmbeddedObjects(builder, drawings.embeddedJobs, pkg, sourceSha256);
  await materializeWordAltChunks(pkg, builder, limits);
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
  const builder = new WordGraphBuilder(pkg, options.origin, options.limits.maxWordObjects ?? Number.MAX_SAFE_INTEGER, drawings, false);
  const media = wordPackageMedia(pkg);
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
    project(finishGraph(pkg, builder, extra, sourceSha256, undefined, false, media), { lines: plain, paragraphs, texts, hasText });
    builder.drainReadingBatch(stream.story);
    drawings.inkJobs.length = drawings.imageJobs.length = drawings.embeddedJobs.length = drawings.chartJobs.length = drawings.diagramJobs.length = 0;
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
  const builder = new WordGraphBuilder(pkg, options.origin, options.limits.maxWordObjects ?? Number.MAX_SAFE_INTEGER, drawings);
  await readContext(pkg, builder);
  const stream = new StoryStream(builder);
  await readBody(pkg, builder, stream, undefined, options.inspectBodyBlock);
  await readHeadersAndFooters(pkg, builder, stream);
  await readNotes(pkg, builder);
  resolveNotes(builder);
  resolveTextboxChains(builder);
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
  return finishGraph(pkg, builder, extra, sourceSha256, original, true, options.origin === 'original' ? wordPackageMedia(pkg) : undefined);
}
