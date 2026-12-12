import type { FsTarget } from '@deepseek-ai/dsh-fs';
import type { Context } from '@deepseek-ai/cordis';
import type { Agent } from '@deepseek-ai/dsh-agent';
import type { ToolDefinition, ToolRunContext } from '@deepseek-ai/dsh-tools';
import type {} from '@deepseek-ai/dsh-system-prompt';
import { createScope, scopeChainOf } from '@deepseek-ai/dsh-scope';
import type { PartialDocumentConfig } from '../service-types.js';
import type { WorkspaceServices } from '../workspace-services.js';
import { resolveAdapterCaps } from '../config.js';
import { createFiberTeardownCheck } from '../fiber-lifecycle.js';
import { createToolRegistrationLookup, type ToolRegistration } from '../tool-registry.js';
import { SYSTEM_PROMPT_GUIDANCE } from '../presentation/guidance.js';
import { isBinaryExportIntent } from './export-publisher.js';
import { createExportDefinition } from './export-tool.js';
import { createImageDefinition } from './image-tool.js';
import { assertTextMutationAllowed, guardMutation } from './mutation-guard.js';
import { createReadDefinition } from './read-tool.js';
import { SessionDisclosureTracker } from './session-disclosure.js';

const WRAPPER = Symbol('document-io-wrapper');
const TOOLS = ['read_image', 'read', 'export'] as const;

type ToolName = (typeof TOOLS)[number];
type WrapperDefinition = ToolDefinition & { [WRAPPER]?: boolean };

interface Binding {
  registration: ToolRegistration;
  source: ToolRegistration | undefined;
  imageSource: ToolRegistration | undefined;
  dispose(): void;
}

interface AgentScope {
  scope: ReturnType<typeof createScope>;
  bindings: Map<ToolName, Binding>;
}

function isWrapper(registration: ToolRegistration | undefined): boolean {
  return Boolean((registration?.definition as WrapperDefinition | undefined)?.[WRAPPER]);
}

export function mountAdapters(ctx: Context, service: WorkspaceServices, config: PartialDocumentConfig): void {
  const isFiberTearingDown = createFiberTeardownCheck(ctx.fiber);
  const caps = resolveAdapterCaps(config);
  const protectedTargets = new Set<string>();
  const disclosure = new SessionDisclosureTracker();
  disclosure.attach(ctx);
  const registry = createToolRegistrationLookup(ctx.tools);
  const scopes = new Map<Agent, AgentScope>();
  const owned = new WeakMap<ToolRegistration, Binding>();
  const knownAgents = new WeakSet<object>();
  const disposedAgents = new WeakSet<Agent>();
  const isOwned = (registration: ToolRegistration): boolean => owned.has(registration);
  let refreshing = false;
  let dirty = false;
  let stopping = false;

  const inactive = (): boolean => stopping || isFiberTearingDown();

  function remove(record: AgentScope | undefined, tool: ToolName): void {
    if (!record) {
      return;
    }
    const binding = record.bindings.get(tool);
    if (!binding) {
      return;
    }
    record.bindings.delete(tool);
    owned.delete(binding.registration);
    binding.dispose();
  }

  function canReadOriginalImage(exec: ToolRunContext, imageSource: ToolRegistration | undefined): boolean {
    if (!exec.agent || !imageSource || registry.resolve('read_image', exec.agent, isOwned) !== imageSource) {
      return false;
    }
    const visible = registry.resolve('read_image', exec.agent, () => false);
    const executable = ctx.tools.executable('read_image', exec.agent, exec.toolSet);
    if (!visible || executable !== visible.definition) {
      return false;
    }
    return visible === imageSource || owned.get(visible)?.source === imageSource;
  }

  function createDefinition(
    tool: ToolName,
    source: ToolRegistration | undefined,
    imageSource: ToolRegistration | undefined,
  ): ToolDefinition {
    if (tool === 'export') {
      return createExportDefinition(ctx, service, protectedTargets, caps);
    }
    if (tool === 'read') {
      return createReadDefinition(
        ctx,
        source!.definition,
        service,
        protectedTargets,
        caps,
        imageSource?.definition,
        exec => canReadOriginalImage(exec, imageSource),
        disclosure,
      );
    }
    return createImageDefinition(ctx, source!.definition, service, protectedTargets, caps, disclosure);
  }

  function install(agent: Agent): void {
    const retired = (): boolean => inactive() || disposedAgents.has(agent);
    if (retired()) {
      return;
    }
    let record = scopes.get(agent);
    for (const tool of TOOLS) {
      if (retired()) {
        return;
      }
      const previous = record?.bindings.get(tool);
      const exact = registry.own(tool, agent);
      if (exact && exact !== previous?.registration) {
        remove(record, tool);
        continue;
      }
      const source = tool === 'export' ? undefined : registry.resolve(tool, agent, isOwned);
      const imageSource = tool === 'read' ? registry.resolve('read_image', agent, isOwned) : undefined;
      if (tool !== 'export' && (!source || isWrapper(source))) {
        remove(record, tool);
        continue;
      }
      if (tool === 'export' && scopeChainOf(agent).slice(1).some(key => knownAgents.has(key))) {
        remove(record, tool);
        continue;
      }
      const inherited = registry.resolve(tool, agent, candidate => candidate === previous?.registration);
      const inheritedBinding = inherited && owned.get(inherited);
      const sameInherited = inheritedBinding
        && inheritedBinding.source === source
        && inheritedBinding.imageSource === imageSource;
      if (sameInherited || (isWrapper(inherited) && !inheritedBinding)) {
        remove(record, tool);
        continue;
      }
      if (previous && previous.source === source && previous.imageSource === imageSource) {
        continue;
      }
      remove(record, tool);
      if (retired()) {
        return;
      }
      if (!record) {
        record = { scope: createScope(ctx, agent), bindings: new Map() };
        scopes.set(agent, record);
      }
      const definition = createDefinition(tool, source, imageSource);
      (definition as WrapperDefinition)[WRAPPER] = true;
      const dispose = record.scope.ctx.tools.register(definition, { when: source?.when });
      if (retired()) {
        dispose();
        return;
      }
      const registration = registry.own(tool, agent);
      if (!registration || registration.definition !== definition) {
        dispose();
        dirty = true;
        continue;
      }
      const prompt = tool === 'read' ? record.scope.ctx.systemPrompt.section({
        name: 'tool:read',
        order: ctx.systemPrompt.getSectionOrder('TOOL_READ'),
        text: ({ scope }) => (ctx.tools.get('read', scope) as WrapperDefinition | undefined)?.[WRAPPER]
          ? SYSTEM_PROMPT_GUIDANCE : '',
      }) : undefined;
      const binding = { registration, source, imageSource, dispose() { prompt?.(); dispose(); } };
      record.bindings.set(tool, binding);
      owned.set(registration, binding);
    }
  }

  function refresh(): void {
    if (inactive()) {
      return;
    }
    if (refreshing) {
      dirty = true;
      return;
    }
    refreshing = true;
    try {
      do {
        dirty = false;
        const agents = ctx.agents.list().filter(agent => !disposedAgents.has(agent));
        for (const agent of agents) {
          knownAgents.add(agent);
        }
        agents.sort((left, right) => scopeChainOf(left).length - scopeChainOf(right).length);
        for (const agent of agents) {
          install(agent);
        }
      } while (dirty && !inactive());
    } finally {
      refreshing = false;
    }
  }

  async function guardIntent<T>(target: FsTarget, actor: object | undefined, next: () => T | Promise<T>): Promise<T> {
    const signal = (actor as { signal?: AbortSignal } | undefined)?.signal;
    if (isBinaryExportIntent(actor, target) && !await ctx.fs.stat(target, signal)) {
      return next();
    }
    await assertTextMutationAllowed(ctx, target, protectedTargets, signal);
    return next();
  }

  async function guardDeletion<T>(target: FsTarget, actor: object | undefined, next: () => T | Promise<T>): Promise<T> {
    await assertTextMutationAllowed(ctx, target, protectedTargets, (actor as { signal?: AbortSignal } | undefined)?.signal, 'deleted');
    return next();
  }

  ctx.on('agent/created', () => {
    refresh();
    return undefined;
  });
  ctx.on('agent/disposed', async ({ agent }) => {
    disposedAgents.add(agent);
    const record = scopes.get(agent);
    if (record) {
      scopes.delete(agent);
      for (const tool of [...record.bindings.keys()]) {
        remove(record, tool);
      }
      await record.scope.dispose();
    }
  });
  ctx.on('tools/change', refresh);
  ctx.on('tools/execute', async (exec, next) => {
    await guardMutation(ctx, exec, protectedTargets);
    return next();
  }, true);
  ctx.on('fs/write-intent', guardIntent, true);
  ctx.on('fs/edit-intent', guardIntent, true);
  ctx.on('fs/delete-intent', guardDeletion, true);
  ctx.effect(() => async () => {
    stopping = true;
    for (const record of scopes.values()) {
      await record.scope.dispose();
    }
    scopes.clear();
    protectedTargets.clear();
    disclosure.clear();
    await service.close();
  }, 'document-io.lifecycle');
  refresh();
}
