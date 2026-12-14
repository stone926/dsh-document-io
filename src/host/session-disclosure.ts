import { CACHED_LEGEND, RECALCULATED_LEGEND } from '../formula-legend.js';
import type { Context } from '@deepseek-ai/cordis';
import type { ContentBlock } from '@deepseek-ai/dsh-llm';
import type { ToolCallParent, ToolExecutionToken } from '@deepseek-ai/dsh-tools';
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
  mount: string;
  version: number;
  route: string;
  dpi?: number;
}

interface SessionFacts {
  headers: Set<string>;
  explores: Set<string>;
  notes: Set<string>;
  notices: Map<string, true>;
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
  hasExplore?: boolean;
  documentNotes?: string[];
  hasSourceChanged?: boolean;
  hasVersionHistoryHelp?: boolean;
  lineSpan?: LineSpan;
  view?: boolean;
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

const ROOT_HEADER_PATTERN = /^\(([^\n]*); root docio:\/\/([^\s)]+)\)$/mu;
const FOOTER_URI_PATTERN = /^\([^\n]*file_path="docio:\/\/([^"\s]+)"/mu;
const IMAGE_HEADER_URI_PATTERN = /^\([^\n]*; docio:\/\/([^\s)]+)\)$/mu;
const SINGLE_IMAGE_PATTERN = /\([^()\n]*?(?: at ([1-9]\d*) DPI)?; docio:\/\/([^\s)]+)\)/u;
const BATCH_IMAGE_HEADER_PATTERN = /\([^()\n]*?(?: at ([1-9]\d*) DPI)?; root docio:\/\/([^\s)]+)\)/u;
const BATCH_IMAGE_ITEM_PATTERN = /; ([^\s)]+)\)$/u;
const UNIT_IMAGE_ROUTE_PATTERN = /^(?:layout\/)?(pages|slides)\/([1-9]\d*)\/image\.png$/u;
const DOC_FACT_HINT = /\b(?:\d+ (?:pages?|slides?|sheets?|sections?)|read through a converted |visual (?:object|asset)|drawing|without text layer|known losses)\b/u;

function emptyFacts(): SessionFacts {
  return {
    headers: new Set(),
    explores: new Set(),
    notes: new Set(),
    notices: new Map(),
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

export function routeDisclosureBasis(route: string): string {
  if (route.startsWith('recalculated/')) return 'recalculated';
  if (route.startsWith('review/')) return 'review';
  if (route.startsWith('binary/')) return 'binary';
  return '';
}

export function isCompactionSessionEvent(event: unknown): boolean {
  if (!event || typeof event !== 'object') return false;
  const record = event as SessionEventLike;
  if (typeof record.type === 'string' && COMPACTION_EVENT_TYPES.has(record.type)) return true;
  if (record.surfaceOp && typeof record.surfaceOp === 'object' && record.surfaceOp.op === 'replace') return true;
  return false;
}

function decodeSegmentSafe(segment: string): string {
  try {
    return decodeURIComponent(segment);
  } catch {
    return segment;
  }
}

function parseDocioBody(rawBody: string): {
  mount: string;
  version?: number;
  basis: string;
  route?: string;
} | undefined {
  const parts = rawBody.split('/').filter(Boolean);
  if (!parts.length) return undefined;
  const mountParts = [decodeSegmentSafe(parts[0]!)];
  let index = 1;
  while (parts[index] === 'embedded' && index + 1 < parts.length) {
    mountParts.push('embedded', decodeSegmentSafe(parts[index + 1]!));
    index += 2;
  }
  const mount = mountParts.join('/');
  let version: number | undefined;
  if (parts[index] === 'versions' && index + 1 < parts.length && /^[1-9]\d*$/.test(parts[index + 1]!)) {
    version = Number(parts[index + 1]!);
    index += 2;
  }
  const rest = parts.slice(index);
  const route = rest.length ? rest.join('/') : undefined;
  const basis = route ? routeDisclosureBasis(route) : '';
  return { mount, version, basis, route };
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
  facts.seenLineRanges.set(key, list);
}

function addSeenImage(facts: SessionFacts, mount: string, version: number | undefined, route: string, dpi?: number): void {
  if (!route) return;
  const key = `${mount}\0${version ?? 1}\0${route}`;
  const existing = facts.seenImages.get(key);
  if (!existing) {
    facts.seenImages.set(key, dpi !== undefined ? { dpi } : {});
    return;
  }
  if (existing.dpi === undefined || dpi === undefined) {
    existing.dpi = undefined;
  } else if (dpi > existing.dpi) {
    existing.dpi = dpi;
  }
}

function countImageBlocks(blocks: readonly ContentBlock[] | undefined): number {
  if (!blocks?.length) return 0;
  let count = 0;
  for (const block of blocks) {
    if (block.type === 'image') count += 1;
  }
  return count;
}

function absorbImageBlocksFromMessage(facts: SessionFacts, blocks: readonly ContentBlock[] | undefined): void {
  if (!blocks?.length || countImageBlocks(blocks) === 0) return;
  const firstText = blocks.find((b): b is Extract<ContentBlock, { type: 'text' }> => b.type === 'text' && typeof b.text === 'string')?.text;
  if (!firstText || !firstText.includes('<type>image</type>')) return;

  const single = SINGLE_IMAGE_PATTERN.exec(firstText);
  if (single) {
    const dpi = single[1] ? Number(single[1]) : undefined;
    const parsed = parseDocioBody(single[2]!);
    if (parsed?.route) {
      addSeenImage(facts, parsed.mount, parsed.version ?? 1, parsed.route, dpi);
    }
    return;
  }

  const batchHeader = BATCH_IMAGE_HEADER_PATTERN.exec(firstText);
  if (!batchHeader) return;
  const batchDpi = batchHeader[1] ? Number(batchHeader[1]) : undefined;
  const parsedRoot = parseDocioBody(batchHeader[2]!);
  if (!parsedRoot) return;
  const baseVersion = parsedRoot.version ?? 1;

  for (let i = 0; i < blocks.length - 1; i += 1) {
    const current = blocks[i];
    const next = blocks[i + 1];
    if (!current || current.type !== 'text' || typeof current.text !== 'string' || !next || next.type !== 'image') {
      continue;
    }
    const itemMatch = BATCH_IMAGE_ITEM_PATTERN.exec(current.text.trim());
    if (!itemMatch) continue;
    const rawLocation = itemMatch[1]!;
    if (rawLocation.startsWith('docio://')) {
      const parsedItem = parseDocioBody(rawLocation.slice('docio://'.length));
      if (parsedItem?.route) {
        addSeenImage(facts, parsedItem.mount, parsedItem.version ?? baseVersion, parsedItem.route, batchDpi);
      }
    } else {
      addSeenImage(facts, parsedRoot.mount, baseVersion, rawLocation, batchDpi);
    }
  }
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

function factKey(mount: string, version: number | undefined, routeOrBasis: string, isBasis = false): string {
  const basis = isBasis ? routeOrBasis : routeDisclosureBasis(routeOrBasis);
  return `${mount}\0${version ?? 0}\0${basis}`;
}

function recordReading(facts: SessionFacts, text: string, mount: string, version: number | undefined,
  options: { route?: string; body: boolean; bounds?: LineSpan }) {
  const prefix = factKey(mount, version, '');
  let route = options.route;
  for (const line of text.split('\n')) {
    if (!options.route && line.startsWith('(Source ')) {
      route = deliveredRoute(line);
      continue;
    }
    if (line.startsWith('(')) {
      for (const key of deliveredNoticeKeys(route, line, MAX_CALL_RECORDS)) {
        setBounded(facts.notices, prefix + key, true, MAX_CALL_RECORDS);
      }
      continue;
    }
    if (!route || !options.body || /… \(line truncated: \d+ of \d+ chars\)$/u.test(line)) continue;
    const number = Number(/^([1-9]\d*): /u.exec(line)?.[1]);
    const bounds = options.bounds;
    if (!Number.isSafeInteger(number) || bounds && (number < bounds.start || number > bounds.end)) continue;
    addLineSpan(facts, mount, version, route, { start: number, end: number });
  }
}

function absorbFromPending(
  facts: SessionFacts,
  text: string,
  pending: PendingDelivery,
  blocks?: readonly ContentBlock[],
): boolean {
  if (!text.includes('<content>')) return false;
  if (pending.hasSourceChanged && !text.includes(SOURCE_CHANGE_NOTE)) {
    return false;
  }
  if (pending.view) {
    const view = deliveredView(text);
    if (!view || view.mount !== pending.mount || view.version !== pending.version) return false;
    absorbLegends(facts, text);
    recordReading(facts, text, view.mount, view.version, { body: view.body, route: view.root ? 'reading.txt' : undefined });
  }
  addSeenVersion(facts, pending.mount, pending.version);
  if (pending.hasVersionHistoryHelp && text.includes('/versions')) {
    facts.versionHistoryHelpShown = true;
  }
  if (pending.isImage) {
    if (!text.includes('<type>image</type>') || countImageBlocks(blocks) === 0) {
      return false;
    }
    const deliveredCount = countImageBlocks(blocks);
    if (pending.deliveredImages?.length) {
      if (pending.deliveredImages.length === 1) {
        const item = pending.deliveredImages[0]!;
        if (text.includes(item.route)) {
          addSeenImage(facts, item.mount, item.version, item.route, item.dpi);
        }
      } else if (deliveredCount >= pending.deliveredImages.length) {
        for (const item of pending.deliveredImages) {
          if (text.includes(item.route)) {
            addSeenImage(facts, item.mount, item.version, item.route, item.dpi);
          }
        }
      } else {
        absorbImageBlocksFromMessage(facts, blocks);
      }
    } else {
      absorbImageBlocksFromMessage(facts, blocks);
    }
    return true;
  }

  const key = factKey(pending.mount, pending.version, pending.route);
  if (pending.isDocumentReading) {
    const headerDelivered = Boolean(
      pending.disclosedHeader && (!pending.headerText || text.includes(pending.headerText)),
    );
    if (headerDelivered) facts.headers.add(key);
    if (pending.hasExplore && /^\(Explore: .+\)$/mu.test(text)) {
      facts.explores.add(key);
    }
    if (pending.documentNotes) {
      const delivered = new Set(text.split('\n'));
      if (pending.documentNotes.every(line => delivered.has(line))) facts.notes.add(key);
    }
  }
  if (!pending.view) {
    absorbLegends(facts, text);
    recordReading(facts, text, pending.mount, pending.version,
      { route: pending.route, body: !!pending.lineSpan, bounds: pending.lineSpan });
  }
  return true;
}

function absorbLegends(facts: SessionFacts, text: string) {
  if (!/^\(xlsx? (?:workbook|text|literal|regex|outline)\b/mu.test(text)) return;
  for (const match of text.matchAll(/^(?:\(Note: |[1-9]\d*: \[)(Formulas shown as [^\n]*)/gmu)) {
    if (match[1]!.startsWith(CACHED_LEGEND)) facts.formulaLegend = true;
    if (match[1]!.startsWith(RECALCULATED_LEGEND)) facts.recalcFormulaLegend = true;
  }
}

function absorbFromText(facts: SessionFacts, text: string, blocks?: readonly ContentBlock[]): void {
  if (!text.includes('<content>') || !text.includes('docio://')) return;
  if (/^\(List versions .*\/versions/mu.test(text)) facts.versionHistoryHelpShown = true;
  const view = deliveredView(text);
  if (view) {
    absorbLegends(facts, text);
    addSeenVersion(facts, view.mount, view.version);
    recordReading(facts, text, view.mount, view.version, { body: view.body, route: view.root ? 'reading.txt' : undefined });
    return;
  }
  const rootMatch = ROOT_HEADER_PATTERN.exec(text);
  const footerMatch = FOOTER_URI_PATTERN.exec(text);
  const imageMatch = !rootMatch ? IMAGE_HEADER_URI_PATTERN.exec(text) : null;
  const parsedRoot = rootMatch ? parseDocioBody(rootMatch[2]!) : undefined;
  const parsedFooter = footerMatch ? parseDocioBody(footerMatch[1]!) : undefined;
  const parsedImage = imageMatch ? parseDocioBody(imageMatch[1]!) : undefined;

  const mount = parsedRoot?.mount ?? parsedFooter?.mount ?? parsedImage?.mount;
  if (!mount) return;
  absorbLegends(facts, text);
  const version = parsedFooter?.version ?? parsedRoot?.version ?? parsedImage?.version ?? 1;
  addSeenVersion(facts, mount, version);

  if (text.includes('<type>image</type>')) {
    absorbImageBlocksFromMessage(facts, blocks);
    return;
  }

  const route = parsedFooter?.route ?? (parsedRoot?.basis ? `${parsedRoot.basis}/reading.txt` : 'reading.txt');
  const basis = parsedRoot?.basis || routeDisclosureBasis(route);
  const key = factKey(mount, version, basis, true);
  const hasExplore = /^\(Explore: .+\)$/mu.test(text);
  const headerFields = rootMatch?.[1] ?? '';
  const isPart = /\b(?:page|slide|sheet|section) \d+/.test(headerFields);
  const isNav = /\b(?:outline|search ")/.test(headerFields);

  if (!isPart) {
    if (hasExplore) facts.explores.add(key);
    if (hasExplore || DOC_FACT_HINT.test(headerFields) || /^\(\+\d+ diagnostics?\b/mu.test(text) || (Boolean(rootMatch) && !isNav)) {
      facts.headers.add(key);
      facts.notes.add(key);
    }
  }

  recordReading(facts, text, mount, version, { route, body: !isNav && (!isPart || !!parsedFooter?.route) });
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
      hasExploreCandidates?: boolean;
      recalculated?: boolean;
      hasFormulaLegend?: boolean;
      sheetHeaderLines?: LineSpan;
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
    const skipWideSheetHeader = Boolean(
      options.sheetHeaderLines && facts && this.hasSeenLinesInFacts(facts, mount, version, route, options.sheetHeaderLines),
    );
    const { visibleImageUnits, visibleImageRoutes } = this.visibleImagesInFacts(facts, mount, version, options.targetDpi);
    return {
      header,
      explore,
      notes,
      formulaLegend,
      skipWideSheetHeader,
      ...(facts?.notices.size && !options.forceHeader ? {
        seenNotice(leaf: string, text: string) {
          const notice = noticeKey(leaf, text);
          return !!notice && facts.notices.has(factKey(mount, version, '') + notice);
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

  private hasSeenLinesInFacts(
    facts: SessionFacts,
    mount: string,
    version: number | undefined,
    route: string,
    span: LineSpan,
  ): boolean {
    const ranges = facts.seenLineRanges.get(`${mount}\0${version ?? 0}\0${route}`);
    if (!ranges?.length) return false;
    return ranges.some(seen => seen.start <= span.start && seen.end >= span.end);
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
