import { buildForkSeed, buildSessionHeader, checkSessionLog, SessionId } from '@deepseek-ai/dsh-session';
import { ArraySessionData } from '@deepseek-ai/dsh-session-data';
import { Session } from '@deepseek-ai/dsh-session-store';

// Detached sessions exercise the actual DSH surface without a backing store.
export function createSession(id, { cwd, header, events, inherited } = {}) {
  const key = SessionId(id);
  const log = checkSessionLog(key, header ?? buildSessionHeader(key, { cwd, isSeeded: inherited !== undefined }),
    events, inherited, header ? 'detached' : 'snapshot');
  const data = new ArraySessionData(log, { getState: () => undefined });
  return Session.fromData(data, { mode: header ? 'restore' : 'create' });
}

export function forkSession(session, id) {
  const events = buildForkSeed(session.log, session.log.length - 1);
  return createSession(id, { cwd: session.header.cwd, events, inherited: session.log.length });
}
