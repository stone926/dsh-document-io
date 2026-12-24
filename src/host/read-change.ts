import type { ToolExecutionToken } from '@deepseek-ai/dsh-tools';
import type { SourceChangeNotice, SourceDto } from '../resource-types.js';
import type { WorkspaceServices } from '../workspace-services.js';
import { hasLiveSessionProjection, type SessionDisclosureTracker } from './session-disclosure.js';

export interface ReadChangeContext {
  disclosure?: SessionDisclosureTracker;
  agent?: unknown;
  token?: ToolExecutionToken;
  isExplicitVersion?: boolean;
  readOnly?: boolean;
  deferConsume?: boolean;
  onConsume?: (consume: () => void) => void;
}

export async function planReadWithChangeNotice<T>(
  service: WorkspaceServices,
  workspace: string,
  candidate: { source: SourceDto; sourceHash?: string },
  signal: AbortSignal,
  plan: (notice: SourceChangeNotice) => T | Promise<T>,
  verify: (value: T) => Promise<void>,
  sessionContext?: ReadChangeContext,
): Promise<T> {
  const { source: { mount, version }, sourceHash } = candidate;
  if (sessionContext?.isExplicitVersion) {
    const value = await plan({});
    await verify(value);
    return value;
  }

  const registry = sourceHash && version !== undefined ? service.forWorkspace(workspace).resources.registry : undefined;
  const disclosure = sessionContext?.disclosure;
  const agent = sessionContext?.agent;
  const claimToken = sessionContext?.readOnly ? undefined : sessionContext?.token;
  const sessionNotice = disclosure && agent && version !== undefined
    ? disclosure.pendingVersionChange(agent, mount, version, claimToken)
    : undefined;
  const registryNotice = registry && sourceHash
    ? await registry.readChangeNotice(mount, sourceHash, signal, version)
    : undefined;

  let notice: 'history-help' | 'change' | undefined = sessionNotice;
  if (!notice && registryNotice) {
    const alreadySeen = Boolean(disclosure && agent && disclosure.hasSeenVersion(agent, mount, version));
    const freshLiveSession = Boolean(disclosure && agent && hasLiveSessionProjection(agent));
    if (!alreadySeen && !freshLiveSession) {
      const claimed = !disclosure || !agent
        || disclosure.claimRegistryVersionChange(agent, mount, version, claimToken, registryNotice);
      if (claimed) notice = registryNotice;
    }
  }

  if (notice) {
    const noticeValue: SourceChangeNotice = notice === 'history-help'
      ? { sourceChanged: true, versionHistoryHelp: true }
      : { sourceChanged: true };
    const value = await plan(noticeValue);
    if (sessionContext?.readOnly) {
      await verify(value);
      return value;
    }
    if (sessionContext?.deferConsume) {
      await verify(value);
      if (registry && sourceHash && registryNotice && sessionContext.onConsume) {
        sessionContext.onConsume(() => {
          void registry.consumeReadChange(mount, sourceHash, undefined, version, undefined, registryNotice).catch(() => {});
        });
      }
      return value;
    }
    if (registry && sourceHash && registryNotice) {
      if (await registry.consumeReadChange(mount, sourceHash, signal, version, () => verify(value), registryNotice)) {
        return value;
      }
    } else {
      await verify(value);
      return value;
    }
  }

  const value = await plan({});
  await verify(value);
  return value;
}
