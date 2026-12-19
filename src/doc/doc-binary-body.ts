import { wordGroup } from '../word/word-routes.js';
import { createHash } from 'node:crypto';
import { DocArtifactBudgetError } from './doc-binary-artifacts.js';
import type { OriginalDocInventory } from './doc-binary-inventory.js';
import { type OriginalDocSource } from './doc-binary-source.js';
import { DocumentError } from '../errors.js';
import type { WordGraph, WordObject, WordRepresentation, WordStory } from '../word/word-types.js';

export interface StreamRange { pieceIndex: number; offset: number; byteLength: number }

export class BinaryBody {
  private readonly counts = new Map<string, number>();
  private diagnosticBytes = 0;
  story: WordStory = { id: 'binary-body', kind: 'body', route: 'body', rootIds: [], attributes: { origin: 'original-binary' } };
  readonly graph: WordGraph;

  constructor(readonly source: OriginalDocSource, legacy: OriginalDocInventory, private readonly maxObjects: number,
    private readonly maxArtifactBytes: number) {
    const { sha256 } = source;
    const parts = legacy.streams.map(stream => ({ name: stream.path, bytes: stream.bytes, parseStatus: 'inventoried',
      disposition: 'binary-evidence', referencedBy: [], storyIds: [] }));
    this.graph = { source: { format: 'doc', originalFormat: 'doc', origin: 'original-binary',
      sha256, originalSha256: sha256, mainPart: 'WordDocument' }, stories: [this.story], objects: [], representations: [], issues: [],
      inventory: { parts, relationships: [], branches: [], complete: true }, coverage: {}, legacy };
  }

  startStory(story: WordStory) {
    this.story = story;
    this.graph.stories.push(story);
    this.counts.clear();
  }

  issue(code: string, message: string, object?: WordObject, details: Record<string, unknown> = {}, knownLoss = true): void {
    this.diagnosticBytes += Buffer.byteLength(code) + Buffer.byteLength(message);
    if (this.diagnosticBytes > this.maxArtifactBytes) {
      throw new DocArtifactBudgetError('Word diagnostics exceed the graph artifact budget.');
    }
    const id = `binary-issue-${this.graph.issues.length + 1}`;
    this.graph.issues.push({ id, code, severity: 'warning', message, scope: object ? 'object' : 'package', knownLoss, details,
      ...(object && { sourceId: object.sourceId, source: object.locator }) });
    object?.issueIds.push(id);
  }

  object(kind: string, text: string | undefined, ranges: StreamRange[], cpStart: number, cpEnd: number,
    parent?: WordObject, { excluded = false, partial = false, generated = false, symbols = [] as Record<string, unknown>[] } = {}): WordObject {
    if (this.graph.objects.length >= this.maxObjects) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Binary Word graph exceeds its object budget.');
    const { sha256 } = this.source;
    const ordinal = (this.counts.get(kind) ?? 0) + 1;
    this.counts.set(kind, ordinal);
    const route = kind === 'cell' && parent ? `${parent.route}/cells/${parent.childIds.length + 1}`
      : `${this.story.route}/${wordGroup(kind)}/${ordinal}`;
    const locator = generated ? { kind: 'generated-diagnostic', origin: 'original-binary', sourceSha256: sha256 }
      : { kind: 'doc-binary', origin: 'original-binary', stream: 'WordDocument', cpStart, cpEnd, ranges, precision: 'stream-byte-range' };
    const sourceId = 'bin-src-' + createHash('sha256').update([sha256, route, cpStart, cpEnd].join('\0')).digest('hex').slice(0, 24);
    const attributes = { disposition: excluded ? 'excluded' : partial || generated ? 'unresolved' : 'represented',
      ...(generated && { generatedDiagnostic: true }), ...(excluded && { excludedFromDefault: true, fieldInstruction: true }),
      ...(text !== undefined && { text }) };
    const item: WordObject = { sourceId, kind, storyId: this.story.id, parentId: parent?.sourceId ?? null, route,
      locator, childIds: [], representationIds: [], issueIds: [], attributes };
    this.graph.objects.push(item);
    (parent?.childIds ?? this.story.rootIds).push(sourceId);
    if (text !== undefined) {
      this.reading(item, 'text', text, partial || generated, { backend: 'ms-doc-live-text-pieces', activation: 'none', fields: 'saved-results-only',
        ...(symbols.length && { symbols }) });
    }
    return item;
  }

  reading(object: WordObject, kind: string, text: string, partial: boolean, provenance: Record<string, unknown>): void {
    const id = `binary-rep-${this.graph.representations.length + 1}`, { sourceId } = object;
    const representation: WordRepresentation = { id, sourceId, ownerId: sourceId, kind, role: 'reading', text,
      status: 'ready', execution: 'ready', admission: 'accepted', correctness: 'not-independently-verified',
      sourceCoverage: partial ? 'partial' : 'accounted', provenance };
    object.representationIds.push(id);
    this.graph.representations.push(representation);
  }

  finish(): WordGraph {
    const dispositions: Record<string, number> = {};
    for (const item of this.graph.objects) {
      const key = String(item.attributes.disposition);
      dispositions[key] = (dispositions[key] ?? 0) + 1;
    }
    const partial = Boolean(dispositions.unresolved || this.graph.issues.some(issue => issue.knownLoss));
    this.graph.coverage = { status: 'native-binary-reading', sourceCoverage: partial ? 'partial' : 'accounted',
      semanticFidelity: 'not-proven', responsibilityCount: this.graph.objects.length, dispositions };
    return this.graph;
  }
}
