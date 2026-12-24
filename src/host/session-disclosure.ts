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
  seq?: number;
  surface?: { contentGeneration?: number };
  deriveMessages?: () => readonly DerivedMessageLike[];
  snapshotEvents?: (fromSeq?: number, toSeqExclusive?: number) => readonly SessionEventLike[];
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
  scannedEventCount: number;
  recordsByCallId: Map<string, DisclosureRecord>;
  facts: SessionFacts;
}

interface InFlightClaim {
  headers?: Set<string>;
  explores?: Set<string>;
  notes?: Set<string>;
  tableLegend?: boolean;
  formulaLegend?: boolean;
  recalcFormulaLegend?: boolean;
  versionChanges?: Set<string>;
  versionHelp?: boolean;
  images?: { mount?: string; displayPath?: string; version?: number; route: string; dpi?: number }[];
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

/** Incrementally index `tool/result` disclosure records in the session log. */
function syncDisclosureRecords(session: SessionLike, cache: ProjectionCache): void {
  if (typeof session.snapshotEvents !== 'function') return;
  if (typeof session.seq === 'number') {
    if (cache.scannedEventCount > session.seq) {
      cache.scannedEventCount = 0;
      cache.recordsByCallId.clear();
    }
    if (cache.scannedEventCount === session.seq) return;
    const events = session.snapshotEvents(cache.scannedEventCount);
    for (const event of events) {
      if (!event || event.type !== 'tool/result') continue;
      const callId = event.data?.message?.toolCallId;
      if (typeof callId !== 'string') continue;
      const record = recordFromMeta(event.data?.meta);
      if (record) cache.recordsByCallId.set(callId, record);
    }
    cache.scannedEventCount = session.seq;
    return;
  }
  const events = session.snapshotEvents();
  if (events.length < cache.scannedEventCount) {
    cache.scannedEventCount = 0;
    cache.recordsByCallId.clear();
  }
  for (let i = cache.scannedEventCount; i < events.length; i += 1) {
    const event = events[i];
    if (!event || event.type !== 'tool/result') continue;
    const callId = event.data?.message?.toolCallId;
    if (typeof callId !== 'string') continue;
    const record = recordFromMeta(event.data?.meta);
    if (record) cache.recordsByCallId.set(callId, record);
  }
  cache.scannedEventCount = events.length;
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
  private readonly inFlightById = new Map<string, Map<ToolExecutionToken, InFlightClaim>>();
  private readonly inFlightByObject = new WeakMap<object, Map<ToolExecutionToken, InFlightClaim>>();
  private readonly tokenToInFlight = new Map<ToolExecutionToken, Map<ToolExecutionToken, InFlightClaim>>();

  private inFlightBucket(target: unknown, create: boolean): Map<ToolExecutionToken, InFlightClaim> | undefined {
    const id = sessionIdOf(target);
    if (id !== undefined) {
      let bucket = this.inFlightById.get(id);
      if (!bucket && create) {
        bucket = new Map();
        setBounded(this.inFlightById, id, bucket, MAX_TRACKED_SESSIONS);
      }
      return bucket;
    }
    const obj = extractSession(target) ?? (target && typeof target === 'object' ? target : undefined);
    if (!obj) return undefined;
    let bucket = this.inFlightByObject.get(obj);
    if (!bucket && create) {
      bucket = new Map();
      this.inFlightByObject.set(obj, bucket);
    }
    return bucket;
  }

  private getOrCreateClaim(agent: unknown, token: ToolExecutionToken): InFlightClaim | undefined {
    const bucket = this.inFlightBucket(agent, true);
    if (!bucket) return undefined;
    let claim = bucket.get(token);
    if (!claim) {
      claim = {};
      bucket.set(token, claim);
      this.tokenToInFlight.set(token, bucket);
    }
    return claim;
  }

  private otherInFlight(agent: unknown, exclude?: ToolExecutionToken): InFlightClaim[] {
    const bucket = this.inFlightBucket(agent, false);
    if (!bucket || bucket.size === 0) return [];
    const result: InFlightClaim[] = [];
    for (const [token, claim] of bucket) {
      if (token !== exclude) result.push(claim);
    }
    return result;
  }

  claimInFlightImages(
    agent: unknown,
    token: ToolExecutionToken | undefined,
    target: { mount?: string; displayPath?: string; version?: number },
    routes: readonly string[],
    dpi?: number,
  ): void {
    if (!agent || !token || !routes.length) return;
    if (!target.mount && !target.displayPath) return;
    const claim = this.getOrCreateClaim(agent, token);
    if (!claim) return;
    claim.images ??= [];
    for (const route of routes) {
      claim.images.push({ ...target, route, dpi });
    }
  }

  releaseInFlight(token: ToolExecutionToken | undefined): void {
    if (!token) return;
    const bucket = this.tokenToInFlight.get(token);
    if (bucket) {
      bucket.delete(token);
      this.tokenToInFlight.delete(token);
    }
    this.pendingByToken.delete(token);
  }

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
        cache = {
          generation,
          scannedCount: 0,
          scannedEventCount: cache?.scannedEventCount ?? 0,
          recordsByCallId: cache?.recordsByCallId ?? new Map(),
          facts: emptyFacts(),
        };
        this.projections.set(session, cache);
      }
      if (cache.scannedCount < messages.length) {
        syncDisclosureRecords(session, cache);
        for (let i = cache.scannedCount; i < messages.length; i += 1) {
          const message = messages[i];
          if (!message || message.role !== 'tool' || message.isError || !message.toolCallId) continue;
          const record = cache.recordsByCallId.get(message.toolCallId);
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
      displayPath?: string;
      token?: ToolExecutionToken;
    },
  ): DocumentDisclosureFlags {
    const facts = this.resolveFacts(agent, false);
    const siblings = this.otherInFlight(agent, options.token);
    const key = factKey(mount, version, route);
    const siblingHeader = siblings.some(c => c.headers?.has(key));
    const siblingExplore = siblings.some(c => c.explores?.has(key));
    const siblingNotes = siblings.some(c => c.notes?.has(key));
    const siblingTableLegend = siblings.some(c => c.tableLegend);
    const siblingFormulaLegend = siblings.some(c => options.recalculated ? c.recalcFormulaLegend : c.formulaLegend);
    const header = options.isDocumentReading
      ? (!siblingHeader && (options.forceHeader === true || !facts || !facts.headers.has(key)))
      : false;
    const explore = options.isDocumentReading
      ? (!siblingExplore && (options.forceHeader === true || !facts || !facts.explores.has(key)))
      : false;
    const notes = options.isDocumentReading
      ? (!siblingNotes && (options.forceHeader === true || !facts || !facts.notes.has(key)))
      : false;
    const formulaLegend = options.hasFormulaLegend
      ? (!siblingFormulaLegend && (options.recalculated ? !(facts?.recalcFormulaLegend ?? false) : !(facts?.formulaLegend ?? false)))
      : true;
    const tableLegend = !facts?.tableLegend && !siblingTableLegend;
    if (options.token) {
      const claim = this.getOrCreateClaim(agent, options.token);
      if (claim) {
        if (header) (claim.headers ??= new Set()).add(key);
        if (explore) (claim.explores ??= new Set()).add(key);
        if (notes) (claim.notes ??= new Set()).add(key);
        if (options.hasFormulaLegend && formulaLegend) {
          if (options.recalculated) claim.recalcFormulaLegend = true;
          else claim.formulaLegend = true;
        }
        if (tableLegend) claim.tableLegend = true;
      }
    }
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
    const { visibleImageUnits, visibleImageRoutes } = this.visibleImagesInFacts(
      facts, mount, version, options.targetDpi, siblings, options.displayPath,
    );
    return {
      header,
      explore,
      notes,
      formulaLegend,
      tableLegend,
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
    siblings: readonly InFlightClaim[] = [],
    displayPath?: string,
  ): { visibleImageUnits: Set<string>; visibleImageRoutes: Set<string> } {
    const visibleImageUnits = new Set<string>();
    const visibleImageRoutes = new Set<string>();
    const addRoute = (imageRoute: string, dpi?: number) => {
      if (dpi !== undefined && targetDpi !== undefined && dpi < targetDpi) return;
      visibleImageRoutes.add(imageRoute);
      const unitMatch = UNIT_IMAGE_ROUTE_PATTERN.exec(imageRoute);
      if (unitMatch) {
        const kind = unitMatch[1] === 'slides' ? 'slide' : 'page';
        visibleImageUnits.add(`${kind}:${unitMatch[2]!}`);
      }
    };
    if (facts && facts.seenImages.size > 0) {
      const prefix = `${mount}\0${version ?? 1}\0`;
      for (const [entryKey, record] of facts.seenImages) {
        if (!entryKey.startsWith(prefix)) continue;
        addRoute(entryKey.slice(prefix.length), record.dpi);
      }
    }
    const targetVersion = version ?? 1;
    for (const claim of siblings) {
      for (const img of claim.images ?? []) {
        const matchMount = img.mount !== undefined && img.mount === mount
          && (img.version === undefined || img.version === targetVersion);
        const matchPath = img.displayPath !== undefined && displayPath !== undefined
          && img.displayPath === displayPath
          && (img.version === undefined || img.version === targetVersion);
        if (!matchMount && !matchPath) continue;
        addRoute(img.route, img.dpi);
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
    token?: ToolExecutionToken,
  ): 'history-help' | 'change' | undefined {
    if (version === undefined) return undefined;
    const changeKey = `${mount}\0${version}`;
    const siblings = this.otherInFlight(agent, token);
    if (siblings.some(c => c.versionChanges?.has(changeKey))) return undefined;
    const facts = this.resolveFacts(agent, false);
    const seen = facts?.seenVersions.get(mount);
    if (!seen || seen.size === 0 || seen.has(version)) return undefined;
    const helpShown = facts!.versionHistoryHelpShown || siblings.some(c => c.versionHelp);
    const result = helpShown ? 'change' : 'history-help';
    if (token) {
      const claim = this.getOrCreateClaim(agent, token);
      if (claim) {
        (claim.versionChanges ??= new Set()).add(changeKey);
        if (result === 'history-help') claim.versionHelp = true;
      }
    }
    return result;
  }

  claimRegistryVersionChange(
    agent: unknown,
    mount: string,
    version: number | undefined,
    token: ToolExecutionToken | undefined,
    kind: 'history-help' | 'change',
  ): boolean {
    if (version === undefined) return true;
    const changeKey = `${mount}\0${version}`;
    const siblings = this.otherInFlight(agent, token);
    if (siblings.some(c => c.versionChanges?.has(changeKey))) return false;
    if (token) {
      const claim = this.getOrCreateClaim(agent, token);
      if (claim) {
        (claim.versionChanges ??= new Set()).add(changeKey);
        if (kind === 'history-help') claim.versionHelp = true;
      }
    }
    return true;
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
    if (token) this.releaseInFlight(token);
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
    if (id !== undefined) {
      this.byId.delete(id);
      const bucket = this.inFlightById.get(id);
      if (bucket) {
        for (const token of bucket.keys()) this.tokenToInFlight.delete(token);
        this.inFlightById.delete(id);
      }
    }
    const obj = extractSession(target);
    if (obj) {
      this.byObject.delete(obj);
      this.projections.delete(obj);
      const bucket = this.inFlightByObject.get(obj);
      if (bucket) {
        for (const token of bucket.keys()) this.tokenToInFlight.delete(token);
        this.inFlightByObject.delete(obj);
      }
    }
    if (target && typeof target === 'object') {
      this.byObject.delete(target);
      this.projections.delete(target);
    }
  }

  clear(): void {
    this.byId.clear();
    this.pendingByToken.clear();
    this.inFlightById.clear();
    this.tokenToInFlight.clear();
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
