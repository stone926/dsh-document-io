import { isAbsolute } from 'node:path';
import type { Context } from '@deepseek-ai/cordis';
import { TypertRemoteService } from '@deepseek-ai/dsh-typert-protocol';
import type { InvocationDescriptor } from '@deepseek-ai/dsh-typert-protocol';
import type { SetupInspection, SetupJob, SetupPlan, SetupSelection, RuntimeSelection } from './setup-types.js';
import { isSetupError } from './setup-storage.js';
export { resolveSetupHostOptions } from './setup-host.js';

export interface SetupRemoteManager {
  inspect(): Promise<SetupInspection>;
  plan(selection: SetupSelection): Promise<SetupPlan>;
  start(request: { requestId: string; planId: string }): Promise<SetupJob>;
  status(jobId?: string): Promise<SetupJob | null>;
  cancel(jobId: string): Promise<SetupJob>;
  verify(): Promise<SetupInspection>;
}

const SERVICE = 'docioSetup';
function failure(code: string, message: string, details: Record<string, unknown> = {}): Error {
  return Object.assign(new Error(message), { code, details, isDSHRemoteError: true });
}
function object(value: unknown, fields: readonly string[], required: readonly string[] = []): Record<string, unknown> {
  if (value === null || typeof value !== 'object' || Array.isArray(value)
    || ![Object.prototype, null].includes(Object.getPrototypeOf(value) as object | null)
    || Reflect.ownKeys(value).some(key => typeof key !== 'string' || !fields.includes(key))
    || required.some(key => !Object.hasOwn(value, key))) {
    throw failure('docio-setup/invalid-request', 'Supply only the documented setup request fields.');
  }
  return value as Record<string, unknown>;
}
function identifier(value: unknown, field: string): string {
  if (typeof value !== 'string' || !/^[A-Za-z0-9_.:-]{1,160}$/.test(value)) {
    throw failure('docio-setup/invalid-request', `${field} must be an identifier returned by this Host.`);
  }
  return value;
}
function source(value: unknown): RuntimeSelection {
  const selected = object(value, ['kind', 'id', 'path'], ['kind']);
  if (selected.kind === 'managed') { object(selected, ['kind']); return { kind: 'managed' }; }
  if (selected.kind === 'candidate') {
    object(selected, ['kind', 'id'], ['id']);
    return { kind: 'candidate', id: identifier(selected.id, 'candidate id') };
  }
  if (selected.kind === 'explicit') {
    object(selected, ['kind', 'path'], ['path']);
    if (typeof selected.path !== 'string' || !isAbsolute(selected.path) || selected.path.length > 4096
      || /[\u0000-\u001f\u007f]/.test(selected.path)) {
      throw failure('docio-setup/invalid-request', 'An explicit runtime requires an absolute path on the Host.');
    }
    return { kind: 'explicit', path: selected.path };
  }
  throw failure('docio-setup/invalid-request', 'Choose a Host candidate, an explicit Host path, or the managed runtime.');
}

export class DocioSetupRemoteService extends TypertRemoteService {
  constructor(ctx: Context, private readonly manager: SetupRemoteManager) { super(ctx, SERVICE); }

  private owner(): void {
    if (this.ctx.invocation?.peer.principal.kind !== 'owner') {
      throw failure('docio-setup/owner-required', 'Only the Host owner can manage the document environment.');
    }
  }
  private async call<T>(action: () => Promise<T>): Promise<T> {
    try { return await action(); }
    catch (error) {
      if (isSetupError(error)) throw failure(error.code, error.message, { retryable: error.retryable });
      throw error;
    }
  }
  async inspect(request: unknown): Promise<SetupInspection> { this.owner(); object(request, []); return this.call(() => this.manager.inspect()); }
  async plan(request: unknown): Promise<SetupPlan> {
    this.owner(); const input = object(request, ['selection'], ['selection']);
    const selection = object(input.selection, ['python', 'uv'], ['python', 'uv']);
    const selected = { python: source(selection.python), uv: source(selection.uv) };
    return this.call(() => this.manager.plan(selected));
  }
  async start(request: unknown): Promise<SetupJob> {
    this.owner(); const input = object(request, ['requestId', 'planId'], ['requestId', 'planId']);
    const selected = { requestId: identifier(input.requestId, 'requestId'), planId: identifier(input.planId, 'planId') };
    return this.call(() => this.manager.start(selected));
  }
  async status(request: unknown): Promise<SetupJob | null> {
    this.owner(); const input = object(request, ['jobId']);
    const jobId = Object.hasOwn(input, 'jobId') ? identifier(input.jobId, 'jobId') : undefined;
    return this.call(() => this.manager.status(jobId));
  }
  async cancel(request: unknown): Promise<SetupJob> {
    this.owner(); const input = object(request, ['jobId'], ['jobId']); const jobId = identifier(input.jobId, 'jobId');
    return this.call(() => this.manager.cancel(jobId));
  }
  async verify(request: unknown): Promise<SetupInspection> { this.owner(); object(request, []); return this.call(() => this.manager.verify()); }
}

export const setupInvocationDescriptors: readonly InvocationDescriptor[] = Object.freeze(
  ['inspect', 'plan', 'start', 'status', 'cancel', 'verify'].map(method => Object.freeze({
    id: `dsh-document-io#${SERVICE}/${method}`, service: SERVICE, namespace: SERVICE, method,
    invocation: { kind: 'direct' as const },
    parameters: [{ name: 'request', wire: 'request', source: 'json' as const, codec: { mode: 'src-json' as const } }],
    result: { mode: 'src-json' as const },
  })),
);

export function registerSetupRemote(ctx: Context, manager: SetupRemoteManager): DocioSetupRemoteService {
  const registry = ctx.get('typert') as unknown as { register?: (contribution: unknown) => unknown } | undefined;
  if (typeof registry?.register !== 'function') throw failure('docio-setup/remote-unavailable', 'The Host Typert registry is unavailable.');
  const service = new DocioSetupRemoteService(ctx, manager);
  registry.register({ package: 'dsh-document-io', face: 'host', schemas: [],
    model: { services: [], events: [], objects: [] }, invocations: setupInvocationDescriptors });
  return service;
}
