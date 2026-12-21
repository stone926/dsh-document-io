import { TABLE_COORDINATE_LEGEND } from '../table-semantics.js';
import { CACHED_LEGEND, RECALCULATED_LEGEND } from '../formula-legend.js';
import type { Context } from '@deepseek-ai/cordis';
import type { ContentBlock } from '@deepseek-ai/dsh-llm';
import type { ToolCallParent, ToolExecutionToken } from '@deepseek-ai/dsh-tools';
import { isImageResourceRoute, parseResourceUri, splitRouteBases } from '../resource-uri.js';
import { deliveredView, deliveredRoute } from '../presentation/view-address.js';
import { SOURCE_CHANGE_NOTE } from '../presentation/header.js';
import { deliveredNoticeKeys, noticeKey } from '../presentation/disclosed.js';
import type { DocumentDisclosureFlags } from '../presentation/window.js';

interface DerivedMessageLike {
  role?: string;
  toolCallId?: string;
  isError?: boolean;
  content?: readonly ContentBlock[];
}

interface SessionLike {
  header?: { id?: string };
  surface?: { contentGeneration?: number };
  deriveMessages?: () => readonly DerivedMessageLike[];
}

interface AgentLike {
  session?: SessionLike;
}

interface SessionEventLike {
  type?: string;
  surfaceOp?: string | { op?: string };
}

interface DynamicEventContext {
  on(event: string, listener: (...args: unknown[]) => unknown): () => void;
}

interface LineSpan {
  start: number;
  end: number;
}

export interface SeenImageRecord {
  attachmentId?: string;
  mount: string;
  version: number;
  route: string;
  dpi?: number;
}

interface SessionFacts {
  lastBody?: { mount: string; version?: number; route: string; line: number };
  headers: Set<string>;
  explores: Set<string>;
  notes: Set<string>;
  notices: Map<string, true>;
  tableLegend: boolean;
  formulaLegend: boolean;
  recalcFormulaLegend: boolean;
  seenVersions: Map<string, Set<number>>;
  versionHistoryHelpShown: boolean;
  seenLineRanges: Map<string, LineSpan[]>;
  seenImages: Map<string, { dpi?: number }>;
}

interface ProjectionCache {
  generation: number;
  scannedCount: number;
  facts: SessionFacts;
}

export interface PendingDelivery {
  agent: unknown;
  mount: string;
  version: number | undefined;
  route: string;
  isDocumentReading: boolean;
  isImage?: boolean;
  deliveredImages?: SeenImageRecord[];
  disclosedHeader?: boolean;
  headerText?: string;
  exploreLine?: string;
  documentNotes?: string[];
  hasSourceChanged?: boolean;
  hasVersionHistoryHelp?: boolean;
  lineSpan?: LineSpan;
  view?: boolean;
  receipt?: { hints: Set<string>; rows: Map<string, Set<string>> };
  onDelivered?: () => void;
}

const MAX_TRACKED_SESSIONS = 256;
const MAX_CALL_RECORDS = 512;

const COMPACTION_EVENT_TYPES = new Set([
  'compaction/start',
  'compaction/end',
  'compaction/prune',
  'compaction/summary',
]);

const RESET_AGENT_SOURCES = new Set(['compact', 'clear', 'resume']);

const IMAGE_LOCATION = /^\([^\n]*?(?: at ([1-9]\d*) DPI)?; (root )?(docio:\/\/[^\s)]+)\)$/mu;
const BATCH_IMAGE_ITEM_PATTERN = /; ([^\s)]+)\)$/u;
const UNIT_IMAGE_ROUTE_PATTERN = /^(?:layout\/)?(pages|slides)\/([1-9]\d*)\/image\.png$/u;
function emptyFacts(): SessionFacts {
  return {
    headers: new Set(),
    explores: new Set(),
    notes: new Set(),
    notices: new Map(),
    tableLegend: false,
    formulaLegend: false,
    recalcFormulaLegend: false,
    seenVersions: new Map(),
    versionHistoryHelpShown: false,
    seenLineRanges: new Map(),
    seenImages: new Map(),
  };
}

function extractSession(target: unknown): SessionLike | undefined {
  if (!target || typeof target !== 'object') return undefined;
  const candidate = target as AgentLike & SessionLike;
  if (candidate.session && typeof candidate.session === 'object') return candidate.session;
  return candidate;
}

function sessionIdOf(target: unknown): string | undefined {
  const id = extractSession(target)?.header?.id;
  return typeof id === 'string' && id.length > 0 ? id : undefined;
}

export function hasLiveSessionProjection(target: unknown): boolean {
  return typeof extractSession(target)?.deriveMessages === 'function';
}

function routeDisclosureBasis(route: string): string {
  const { sourceBasis, contentBasis } = splitRouteBases(route);
  if (sourceBasis || contentBasis) return [sourceBasis, contentBasis].filter(Boolean).join('/');
  return '';
}

function isCompactionSessionEvent(event: unknown): boolean {
  if (!event || typeof event !== 'object') return false;
  const record = event as SessionEventLike;
  if (typeof record.type === 'string' && COMPACTION_EVENT_TYPES.has(record.type)) return true;
  if (record.surfaceOp && typeof record.surfaceOp === 'object' && record.surfaceOp.op === 'replace') return true;
  return false;
}

function addSeenVersion(facts: SessionFacts, mount: string, version: number | undefined): void {
  if (version === undefined) return;
  let set = facts.seenVersions.get(mount);
  if (!set) {
    set = new Set();
    facts.seenVersions.set(mount, set);
  }
  set.add(version);
}

function addLineSpan(facts: SessionFacts, mount: string, version: number | undefined, route: string, span: LineSpan): void {
  if (span.start > span.end) return;
  const key = `${mount}\0${version ?? 0}\0${route}`;
  const list = facts.seenLineRanges.get(key) ?? [];
  let first = list.length;
  while (first && list[first - 1]!.end >= span.start - 1) first--;
  let next = first;
  let { start, end } = span;
  while (next < list.length && list[next]!.start <= end + 1) {
    start = Math.min(start, list[next]!.start);
    end = Math.max(end, list[next]!.end);
    next++;
  }
  list.splice(first, next - first, { start, end });
  if (list.length > MAX_CALL_RECORDS) list.splice(0, list.length - MAX_CALL_RECORDS);
  setBounded(facts.seenLineRanges, key, list, MAX_CALL_RECORDS);
}

function addSeenImage(facts: SessionFacts, mount: string, version: number | undefined, route: string, dpi?: number): void {
  if (!route) return;
  const key = `${mount}\0${version ?? 1}\0${route}`;
  const existing = facts.seenImages.get(key);
  if (!existing) {
    setBounded(facts.seenImages, key, dpi !== undefined ? { dpi } : {}, MAX_CALL_RECORDS);
    return;
  }
  if (existing.dpi === undefined || dpi === undefined) {
    existing.dpi = undefined;
  } else if (dpi > existing.dpi) {
    existing.dpi = dpi;
  }
}

// A label without its adjacent attachment is not an image receipt. Validate
// each pair, even when a host kept the number of attachments unchanged.
function absorbImageBlocksFromMessage(facts: SessionFacts, blocks?: readonly ContentBlock[],
  expected?: readonly SeenImageRecord[]): boolean {
  const first = blocks?.[0];
  if (!blocks || first?.type !== 'text' || !first.text.includes('<type>image</type>') || first.text.includes('\n(Overview:')) return false;
  const header = IMAGE_LOCATION.exec(first.text);
  if (!header) return false;
  const dpi = header[1] ? Number(header[1]) : undefined;
  const batch = !!header[2];
  const base = header[3]!;
  let received = false;
  for (let i = 1; i < blocks.length; i++) {
    const block = blocks[i]!, label = blocks[i - 1]!;
    if (block.type !== 'image' || !('attachment' in block) || !block.attachment
      || !block.attachment.attachmentId || !(block.attachment.bytes > 0) || label.type !== 'text') continue;
    const path = batch ? BATCH_IMAGE_ITEM_PATTERN.exec(label.text.trim())?.[1] : i === 1 ? base : undefined;
    if (!path) continue;
    try {
      const uri = path.startsWith('docio://') ? path : base + '/' + path;
      const item = parseResourceUri(uri, { preferImage: true });
      if (!isImageResourceRoute(item.route)) continue;
      const version = item.version ?? 1;
      const record = expected?.find(r => r.mount === item.mount && r.version === version && r.route === item.route
        && (!r.attachmentId || r.attachmentId === block.attachment.attachmentId));
      if (expected && !record) continue;
      const original = block.attachment.originalDimensions;
      const ratio = original && original.width && original.height ? Math.min(1, block.attachment.width / original.width,
        block.attachment.height / original.height) : 1;
      const requested = Math.min(dpi ?? Infinity, record?.dpi ?? Infinity);
      const effective = Number.isFinite(requested) ? Math.floor(requested * ratio) : undefined;
      addSeenVersion(facts, item.mount, version);
      addSeenImage(facts, item.mount, version, item.route, effective);
      received = true;
    } catch { /* Ignore truncated locations and unrelated image tools. */ }
  }
  return received;
}

function contentText(blocks: readonly ContentBlock[] | undefined): string {
  if (!blocks?.length) return '';
  let text = '';
  for (const block of blocks) {
    if (block.type === 'text' && typeof block.text === 'string') {
      text += text ? `\n${block.text}` : block.text;
    }
  }
  return text;
}

function factKey(mount: string, version: number | undefined, route: string): string {
  const basis = routeDisclosureBasis(route);
  return `${mount}\0${version ?? 0}\0${basis}`;
}

function recordReading(facts: SessionFacts, text: string, mount: string, version: number | undefined,
  options: { route?: string; body: boolean; bounds?: LineSpan; receipt?: PendingDelivery['receipt'] }) {
  let route = options.route;
  let contextUntil = 0;
  facts.lastBody = undefined;
  for (const line of text.split('\n')) {
    if (!options.route && line.startsWith('(Source ')) {
      route = deliveredRoute(line);
      contextUntil = 0;
      continue;
    }
    if (line.startsWith('(')) {
      // Replayed context rows have the same printed coordinates as the
      // original header. Only rows following the declared context are new.
      const context = /^\(Context from lines? ([0-9, -]+):\)$/u.exec(line);
      if (context) contextUntil = Number(context[1]!.split(/[, -]/u).at(-1));
      if (options.receipt && !options.receipt.hints.has(line)) continue;
      for (const key of deliveredNoticeKeys(route, line, MAX_CALL_RECORDS)) {
        setBounded(facts.notices, factKey(mount, version, route ?? '') + '\0' + key, true, MAX_CALL_RECORDS);
      }
      continue;
    }
    if (!route || !options.body || /… \(line truncated: \d+ of \d+ chars\)$/u.test(line)) continue;
    if (options.receipt && !options.receipt.rows.get(route)?.has(line)) continue;
    const number = Number(/^([1-9]\d*): /u.exec(line)?.[1]);
    const bounds = options.bounds;
    if (!Number.isSafeInteger(number) || number <= contextUntil || bounds && (number < bounds.start || number > bounds.end)) continue;
    addLineSpan(facts, mount, version, route, { start: number, end: number });
    facts.lastBody = { mount, version, route, line: number };
  }
}

function absorbFromPending(
  facts: SessionFacts,
  text: string,
  pending: PendingDelivery,
  blocks?: readonly ContentBlock[],
): boolean {
  if (!text.includes('<content>')) return false;
  if (pending.headerText && !text.split('\n').includes(pending.headerText)) return false;
  if (pending.hasSourceChanged && !text.includes(SOURCE_CHANGE_NOTE)) {
    return false;
  }
  if (pending.view) {
    const view = deliveredView(text);
    if (view) {
      if (view.mount !== pending.mount || view.version !== pending.version) return false;
      absorbLegends(facts, text, pending.receipt);
      recordReading(facts, text, view.mount, view.version, { body: view.body, route: view.route, receipt: pending.receipt });
    } else {
      // A compact view omits the Base header that deliveredView needs. Its
      // source/route are still known from the pending delivery; gate body rows
      // on the receipt so search/outline contexts are not counted as read text.
      absorbLegends(facts, text, pending.receipt);
      recordReading(facts, text, pending.mount, pending.version, {
        body: pending.isDocumentReading, route: pending.route, receipt: pending.receipt,
      });
    }
  }
  if (pending.isImage && !absorbImageBlocksFromMessage(facts, blocks, pending.deliveredImages)) return false;
  addSeenVersion(facts, pending.mount, pending.version);
  if (pending.hasVersionHistoryHelp && text.includes('/versions')) facts.versionHistoryHelpShown = true;
  if (pending.isImage) return true;
  const key = factKey(pending.mount, pending.version, pending.route);
  if (pending.isDocumentReading) {
    const headerDelivered = Boolean(
      pending.disclosedHeader && (!pending.headerText || text.includes(pending.headerText)),
    );
    if (headerDelivered) facts.headers.add(key);
    if (pending.exploreLine && text.split('\n').includes(pending.exploreLine)) {
      facts.explores.add(key);
    }
    if (pending.documentNotes) {
      const delivered = new Set(text.split('\n'));
      if (pending.documentNotes.every(line => delivered.has(line))) facts.notes.add(key);
    }
  }
  if (!pending.view) {
    absorbLegends(facts, text, pending.receipt);
    recordReading(facts, text, pending.mount, pending.version,
      { route: pending.route, body: !!pending.lineSpan, bounds: pending.lineSpan, receipt: pending.receipt });
  }
  return true;
}

function absorbLegends(facts: SessionFacts, text: string, receipt?: PendingDelivery['receipt']) {
  for (const line of text.split('\n')) {
    if (!line.startsWith('(Note: ') || (receipt && !receipt.hints.has(line))) continue;
    if (line === '(Note: ' + TABLE_COORDINATE_LEGEND + ')') facts.tableLegend = true;
    if (line.includes(CACHED_LEGEND)) facts.formulaLegend = true;
    if (line.includes(RECALCULATED_LEGEND)) facts.recalcFormulaLegend = true;
  }
}

function absorbFromText(facts: SessionFacts, text: string, blocks?: readonly ContentBlock[]): void {
  if (!text.includes('<content>') || !text.includes('docio://')) return;
  if (/^\(List versions .*\/versions/mu.test(text)) facts.versionHistoryHelpShown = true;
  const view = deliveredView(text);
  if (view) {
    absorbLegends(facts, text);
    addSeenVersion(facts, view.mount, view.version);
    recordReading(facts, text, view.mount, view.version, { body: view.body, route: view.route });
    return;
  }
  if (text.includes('<type>image</type>')) absorbImageBlocksFromMessage(facts, blocks);
}

function setBounded<K, V>(map: Map<K, V>, key: K, value: V, limit: number): void {
  if (map.has(key)) map.delete(key);
  map.set(key, value);
  while (map.size > limit) {
    const oldest = map.keys().next().value;
    if (oldest === undefined) break;
    map.delete(oldest);
  }
}

export class SessionDisclosureTracker {
  private readonly byId = new Map<string, SessionFacts>();
  private readonly byObject = new WeakMap<object, SessionFacts>();
  private readonly projections = new WeakMap<object, ProjectionCache>();
  private readonly pendingByToken = new Map<ToolExecutionToken, PendingDelivery>();
  private readonly deliveredByCallId = new Map<string, PendingDelivery>();

  private memoryBucket(target: unknown, create: boolean): SessionFacts | undefined {
    const id = sessionIdOf(target);
    if (id !== undefined) {
      let facts = this.byId.get(id);
      if (!facts && create) {
        facts = emptyFacts();
        setBounded(this.byId, id, facts, MAX_TRACKED_SESSIONS);
      } else if (facts) {
        // Touch for LRU recency
        this.byId.delete(id);
        this.byId.set(id, facts);
      }
      return facts;
    }
    const obj = extractSession(target) ?? (target && typeof target === 'object' ? target : undefined);
    if (!obj) return undefined;
    let facts = this.byObject.get(obj);
    if (!facts && create) {
      facts = emptyFacts();
      this.byObject.set(obj, facts);
    }
    return facts;
  }

  private resolveFacts(agent: unknown, create = false): SessionFacts | undefined {
    if (!agent || typeof agent !== 'object') return undefined;
    const session = extractSession(agent);
    if (session && typeof session.deriveMessages === 'function') {
      const messages = session.deriveMessages();
      const generation = session.surface?.contentGeneration ?? 0;
      let cache = this.projections.get(session);
      if (messages.length === 0 && generation === 0 && !cache) {
        return this.memoryBucket(agent, create);
      }
      if (!cache || cache.generation !== generation || messages.length < cache.scannedCount) {
        cache = { generation, scannedCount: 0, facts: emptyFacts() };
        this.projections.set(session, cache);
      }
      if (cache.scannedCount < messages.length) {
        for (let i = cache.scannedCount; i < messages.length; i += 1) {
          const msg = messages[i];
          if (!msg || msg.role !== 'tool' || msg.isError) continue;
          const text = contentText(msg.content);
          if (!text) continue;
          const recorded = msg.toolCallId ? this.deliveredByCallId.get(msg.toolCallId) : undefined;
          if (recorded) {
            absorbFromPending(cache.facts, text, recorded, msg.content);
          } else {
            absorbFromText(cache.facts, text, msg.content);
          }
        }
        cache.scannedCount = messages.length;
      }
      return cache.facts;
    }
    return this.memoryBucket(agent, create);
  }

  planDisclosure(
    agent: unknown,
    mount: string,
    version: number | undefined,
    route: string,
    options: {
      isDocumentReading: boolean;
      recalculated?: boolean;
      hasFormulaLegend?: boolean;
      forceHeader?: boolean;
      targetDpi?: number;
    },
  ): DocumentDisclosureFlags {
    const facts = this.resolveFacts(agent, false);
    const key = factKey(mount, version, route);
    const header = options.isDocumentReading
      ? (options.forceHeader === true || !facts || !facts.headers.has(key))
      : false;
    const explore = options.isDocumentReading
      ? (options.forceHeader === true || !facts || !facts.explores.has(key))
      : false;
    const notes = options.isDocumentReading
      ? (options.forceHeader === true || !facts || !facts.notes.has(key))
      : false;
    const formulaLegend = options.hasFormulaLegend
      ? (options.recalculated ? !(facts?.recalcFormulaLegend ?? false) : !(facts?.formulaLegend ?? false))
      : true;
    // Copy the visible intervals before a concurrent call can commit new rows.
    const ranges = new Map<string, LineSpan[]>();
    const prefix = mount + '\0' + (version ?? 0) + '\0';
    for (const [key, spans] of facts?.seenLineRanges ?? []) {
      if (key.startsWith(prefix)) ranges.set(key.slice(prefix.length), spans.slice());
    }
    const coveredLines = (leaf: string, start: number, end: number) =>
      ranges.get(leaf)?.some(span => span.start <= start && end <= span.end) ?? false;
    const prior = facts?.lastBody;
    const adjacent = prior?.mount === mount && prior.version === version && prior;
    const notices = facts?.notices.size && !options.forceHeader ? new Set(facts.notices.keys()) : undefined;
    const { visibleImageUnits, visibleImageRoutes } = this.visibleImagesInFacts(facts, mount, version, options.targetDpi);
    return {
      header,
      explore,
      notes,
      formulaLegend,
      tableLegend: !facts?.tableLegend,
      coveredLines,
      ...(adjacent && {
        coveredContext(leaf, offset, lines) {
          return leaf === adjacent.route && offset === adjacent.line + 1
            && lines.every(line => coveredLines(leaf, line.number, line.number));
        },
      }),
      ...(notices ? {
        seenNotice(leaf: string, text: string) {
          const notice = noticeKey(leaf, text);
          return !!notice && notices.has(factKey(mount, version, leaf) + '\0' + notice);
        },
      } : {}),
      ...(visibleImageUnits.size ? { visibleImageUnits } : {}),
      ...(visibleImageRoutes.size ? { visibleImageRoutes } : {}),
    };
  }

  private visibleImagesInFacts(
    facts: SessionFacts | undefined,
    mount: string,
    version: number | undefined,
    targetDpi?: number,
  ): { visibleImageUnits: Set<string>; visibleImageRoutes: Set<string> } {
    const visibleImageUnits = new Set<string>();
    const visibleImageRoutes = new Set<string>();
    if (!facts || facts.seenImages.size === 0) {
      return { visibleImageUnits, visibleImageRoutes };
    }
    const prefix = `${mount}\0${version ?? 1}\0`;
    for (const [entryKey, record] of facts.seenImages) {
      if (!entryKey.startsWith(prefix)) continue;
      if (record.dpi !== undefined && targetDpi !== undefined && record.dpi < targetDpi) continue;
      const imageRoute = entryKey.slice(prefix.length);
      visibleImageRoutes.add(imageRoute);
      const unitMatch = UNIT_IMAGE_ROUTE_PATTERN.exec(imageRoute);
      if (unitMatch) {
        const kind = unitMatch[1] === 'slides' ? 'slide' : 'page';
        visibleImageUnits.add(`${kind}:${unitMatch[2]!}`);
      }
    }
    return { visibleImageUnits, visibleImageRoutes };
  }

  shouldDisclose(agent: unknown, mount: string, version: number | undefined, route: string): boolean {
    const facts = this.resolveFacts(agent, false);
    if (!facts) return true;
    return !facts.headers.has(factKey(mount, version, route));
  }

  hasSeenVersion(agent: unknown, mount: string, version: number | undefined): boolean {
    if (version === undefined) return false;
    const facts = this.resolveFacts(agent, false);
    return Boolean(facts?.seenVersions.get(mount)?.has(version));
  }

  pendingVersionChange(
    agent: unknown,
    mount: string,
    version: number | undefined,
  ): 'history-help' | 'change' | undefined {
    if (version === undefined) return undefined;
    const facts = this.resolveFacts(agent, false);
    const seen = facts?.seenVersions.get(mount);
    if (!seen || seen.size === 0 || seen.has(version)) return undefined;
    return facts!.versionHistoryHelpShown ? 'change' : 'history-help';
  }

  registerPending(token: ToolExecutionToken, pending: PendingDelivery): void {
    this.pendingByToken.set(token, pending);
  }

  commitDelivered(
    token: ToolExecutionToken | undefined,
    callId: string | undefined,
    parent: ToolCallParent | undefined,
    isError: boolean,
    blocks: readonly ContentBlock[] | undefined,
    immediatePending?: PendingDelivery,
  ): void {
    const pending = token ? this.pendingByToken.get(token) : immediatePending;
    if (token) this.pendingByToken.delete(token);
    if (!pending || parent !== undefined || isError) return;
    const text = contentText(blocks);
    if (!text) return;

    if (callId) {
      setBounded(this.deliveredByCallId, callId, pending, MAX_CALL_RECORDS);
    }

    const session = extractSession(pending.agent);
    const hasLoggedProjection = Boolean(
      session && typeof session.deriveMessages === 'function'
      && (session.deriveMessages().length > 0 || (session.surface?.contentGeneration ?? 0) > 0),
    );
    if (hasLoggedProjection) {
      const probe = emptyFacts();
      if (absorbFromPending(probe, text, pending, blocks)) {
        pending.onDelivered?.();
      }
      return;
    }

    const facts = this.memoryBucket(pending.agent, true);
    if (facts && absorbFromPending(facts, text, pending, blocks)) {
      pending.onDelivered?.();
    }
  }

  markDisclosed(agent: unknown, mount: string, version: number | undefined, route: string): void {
    if (!agent || typeof agent !== 'object') return;
    const facts = this.memoryBucket(agent, true);
    if (!facts) return;
    const key = factKey(mount, version, route);
    facts.headers.add(key);
    facts.explores.add(key);
    facts.notes.add(key);
    addSeenVersion(facts, mount, version);
  }

  resetSession(target: unknown): void {
    const id = sessionIdOf(target);
    if (id !== undefined) this.byId.delete(id);
    const obj = extractSession(target);
    if (obj) {
      this.byObject.delete(obj);
      this.projections.delete(obj);
    }
    if (target && typeof target === 'object') {
      this.byObject.delete(target);
      this.projections.delete(target);
    }
  }

  clear(): void {
    this.byId.clear();
    this.pendingByToken.clear();
    this.deliveredByCallId.clear();
  }

  attach(ctx: Context): void {
    const events = ctx as unknown as DynamicEventContext;
    events.on('session/event', (session, event) => {
      if (isCompactionSessionEvent(event)) this.resetSession(session);
    });
    events.on('session/disposed', session => {
      this.resetSession(session);
    });
    events.on('agent/created', payload => {
      if (!payload || typeof payload !== 'object') return;
      const { agent, source } = payload as { agent?: unknown; source?: string };
      if (typeof source === 'string' && RESET_AGENT_SOURCES.has(source)) this.resetSession(agent);
    });
    events.on('agent/disposed', payload => {
      if (!payload || typeof payload !== 'object') return;
      const { agent } = payload as { agent?: unknown };
      this.resetSession(agent);
    });
  }
}
