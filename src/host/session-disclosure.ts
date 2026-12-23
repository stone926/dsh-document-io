import type { Context } from '@deepseek-ai/cordis';
import type { ContentBlock } from '@deepseek-ai/dsh-llm';
import type { ToolCallParent, ToolExecutionToken } from '@deepseek-ai/dsh-tools';
import { splitRouteBases } from '../resource-uri.js';
import { noticeKey } from '../presentation/disclosed.js';
import type { DocumentDisclosureFlags } from '../presentation/window.js';
import { deliveryDigest, type DisclosureRecord } from '../presentation/disclosure.js';
import { isRecord } from './values.js';

interface DerivedMessageLike {
  role?: string;
  toolCallId?: string;
  isError?: boolean;
  content?: readonly ContentBlock[];
}

interface SessionEventLike {
  type?: string;
  surfaceOp?: string | { op?: string };
  data?: { message?: { toolCallId?: string }; meta?: unknown };
}

interface SessionLike {
  header?: { id?: string };
  surface?: { contentGeneration?: number };
  deriveMessages?: () => readonly DerivedMessageLike[];
  snapshotEvents?: () => readonly SessionEventLike[];
}

interface AgentLike {
  session?: SessionLike;
}

interface DynamicEventContext {
  on(event: string, listener: (...args: unknown[]) => unknown): () => void;
}

interface LineSpan {
  start: number;
  end: number;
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
  record?: DisclosureRecord;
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

function factKey(mount: string, version: number | undefined, route: string): string {
  const basis = routeDisclosureBasis(route);
  return `${mount}\0${version ?? 0}\0${basis}`;
}

/** The disclosure record persisted as `meta.docio.disclosure`, or undefined. */
function recordFromMeta(meta: unknown): DisclosureRecord | undefined {
  if (!isRecord(meta) || !isRecord(meta.docio)) return undefined;
  const record = meta.docio.disclosure;
  if (!isRecord(record) || typeof record.mount !== 'string' || typeof record.digest !== 'string') return undefined;
  return record as unknown as DisclosureRecord;
}

/** Records of the tool results in the session log, keyed by tool call id. */
function disclosureRecords(session: SessionLike): Map<string, DisclosureRecord> {
  const records = new Map<string, DisclosureRecord>();
  if (typeof session.snapshotEvents !== 'function') return records;
  for (const event of session.snapshotEvents()) {
    if (!event || event.type !== 'tool/result') continue;
    const data = event.data;
    const callId = data?.message?.toolCallId;
    if (typeof callId !== 'string') continue;
    const record = recordFromMeta(data?.meta);
    if (record) records.set(callId, record);
  }
  return records;
}

/** Merge one delivered disclosure record into the derived session facts. */
function absorbDisclosure(facts: SessionFacts, record: DisclosureRecord): void {
  // Only a reading response resets the adjacency anchor; an image response
  // leaves the last body position alone.
  if (record.images === undefined) facts.lastBody = undefined;
  addSeenVersion(facts, record.mount, record.version);
  if (record.help) facts.versionHistoryHelpShown = true;
  for (const route of record.headers ?? []) facts.headers.add(factKey(record.mount, record.version, route));
  for (const route of record.explores ?? []) facts.explores.add(factKey(record.mount, record.version, route));
  for (const route of record.notes ?? []) facts.notes.add(factKey(record.mount, record.version, route));
  for (const entry of record.notices ?? []) {
    for (const key of entry.keys) {
      setBounded(facts.notices, factKey(record.mount, record.version, entry.route ?? '') + '\0' + key, true, MAX_CALL_RECORDS);
    }
  }
  for (const legend of record.legends ?? []) {
    if (legend === 'table') facts.tableLegend = true;
    else if (legend === 'formula') facts.formulaLegend = true;
    else if (legend === 'recalcFormula') facts.recalcFormulaLegend = true;
  }
  for (const row of record.rows ?? []) {
    for (const [start, end] of row.spans) addLineSpan(facts, record.mount, record.version, row.route, { start, end });
    if (row.last !== undefined) facts.lastBody = { mount: record.mount, version: record.version, route: row.route, line: row.last };
  }
  for (const image of record.images ?? []) {
    addSeenImage(facts, record.mount, record.version, image.route, image.dpi);
  }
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
        const records = disclosureRecords(session);
        for (let i = cache.scannedCount; i < messages.length; i += 1) {
          const message = messages[i];
          if (!message || message.role !== 'tool' || message.isError || !message.toolCallId) continue;
          const record = records.get(message.toolCallId);
          if (!record) continue;
          // An intercepted or rewritten response keeps its meta but loses its
          // content, so the digest decides whether the record still applies.
          if (deliveryDigest(message.content ?? []) !== record.digest) continue;
          absorbDisclosure(cache.facts, record);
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
    result: { isError?: boolean; content?: readonly ContentBlock[]; meta?: unknown },
    immediatePending?: PendingDelivery,
  ): void {
    const pending = token ? this.pendingByToken.get(token) : immediatePending;
    if (token) this.pendingByToken.delete(token);
    if (!pending || parent !== undefined || result.isError) return;
    const record = recordFromMeta(result.meta) ?? pending.record;
    if (!record) return;
    // An intercepted or rewritten response keeps its meta but loses its content.
    if (deliveryDigest(result.content ?? []) !== record.digest) return;

    const session = extractSession(pending.agent);
    const hasLoggedProjection = Boolean(
      session && typeof session.deriveMessages === 'function'
      && (session.deriveMessages().length > 0 || (session.surface?.contentGeneration ?? 0) > 0),
    );
    if (!hasLoggedProjection) {
      const facts = this.memoryBucket(pending.agent, true);
      if (facts) absorbDisclosure(facts, record);
    }
    pending.onDelivered?.();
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
