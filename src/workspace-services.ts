import type { DocumentConfig, ServiceDependencies, ServiceArgs } from './service-types.js';
import { resolve } from 'node:path';
import { DocumentService } from './document-service.js';
import { DecodedStates } from './decoded-states.js';
import { workspacePaths } from './paths.js';
import { DocumentError, aborted } from './errors.js';
import type { SetupManager } from './setup-manager.js';
import type { BoundEnvironment, SetupCapability } from './setup-types.js';
import { isPresentation } from './document-formats.js';
import { parseResourceUri } from './resource-uri.js';
import { resolvePythonBinding } from './profile-worker.js';

type WorkspaceArgs = ServiceArgs & { workspace: string };
type WorkspaceDependencies = Omit<ServiceDependencies, 'workspace' | 'setup'>;

function capability(args: ServiceArgs, image: boolean): SetupCapability | undefined {
  if (args.format === 'doc') return 'word';
  if (args.format === 'xls') return 'workbook';
  if (!isPresentation(args.format)) return;
  if (args.format === 'pptx' && (image || args.intent === 'image' || args.exportFormat === 'png')) {
    const route = args.resourceUri && parseResourceUri(args.resourceUri).route;
    if (!route || /^slides\/[1-9]\d*\/(?:renders\/[1-9]\d*\/)?image\.png$/.test(route)) return;
  }
  return 'structured';
}

export class WorkspaceServices {
  config: Partial<DocumentConfig>; dependencies: WorkspaceDependencies; services: Map<string, DocumentService>; closed: boolean;
  readonly retiring = new Set<DocumentService>();
  private readonly lifetime = new AbortController();
  constructor(config: Partial<DocumentConfig>, dependencies: WorkspaceDependencies = {}, private readonly setup?: Pick<SetupManager, 'resolveBinding'>) {
    this.config = config;
    this.dependencies = { ...dependencies, decodedStates: dependencies.decodedStates ?? new DecodedStates() };
    this.services = new Map();
    this.closed = false;
  }
  forWorkspace(workspace: string) {
    if (this.closed) throw new DocumentError('FS_ABORTED', 'Document service is closed.');
    workspacePaths(workspace);
    const key = resolve(workspace);
    if (!this.services.has(key)) this.services.set(key, new DocumentService(this.config, { ...this.dependencies, workspace: key, setup: this.setup }));
    return this.services.get(key)!;
  }
  private bound(workspace: string, binding: BoundEnvironment): DocumentService {
    if (this.closed) throw new DocumentError('FS_ABORTED', 'Document service is closed.');
    const generations = `${resolve(workspace)}\0`, key = generations + binding.generation;
    if (!this.services.has(key)) {
      for (const [other, service] of this.services) {
        if (!other.startsWith(generations)) continue;
        this.services.delete(other);
        this.retiring.add(service);
        service.retire().then(() => this.retiring.delete(service), () => {});
      }
      this.services.set(key, new DocumentService({ ...this.config, pythonPath: binding.pythonExecutable }, { ...this.dependencies, workspace: resolve(workspace) }));
    }
    return this.services.get(key)!;
  }
  private dispatch<T>(input: WorkspaceArgs, image: boolean, work: (service: DocumentService, args: ServiceArgs) => Promise<T>): Promise<T> {
    const { workspace } = input;
    const native = this.forWorkspace(workspace);
    const setup = this.setup;
    if (!setup) return input.resourceUri ? work(native, input) : native.withInputSnapshot(input, args => work(native, args));
    const run = async (args: ServiceArgs) => {
      const required = capability(args, image);
      if (!required) return work(native, args);
      const signal = args.signal ? AbortSignal.any([args.signal, this.lifetime.signal]) : this.lifetime.signal;
      const binding = await resolvePythonBinding(setup, required, signal);
      aborted(signal);
      return work(this.bound(workspace, binding), args);
    };
    return input.resourceUri ? run(input) : native.withInputSnapshot(input, run);
  }
  async resolveResource(args: { uri: string; workspace: string; sessionId?: string; signal?: AbortSignal }) {
    return this.forWorkspace(args.workspace).resolveResource(args);
  }
  async readResource(input: WorkspaceArgs) {
    return this.dispatch(input, false, (service, args) => service.readResource(args));
  }
  async readNavigation(input: WorkspaceArgs) {
    return this.dispatch(input, false, (service, args) => service.readNavigation(args));
  }
  async renderResource(input: WorkspaceArgs) {
    return this.dispatch(input, true, (service, args) => service.renderResource(args));
  }
  async exportResource(input: WorkspaceArgs) {
    return this.dispatch(input, false, (service, args) => service.exportResource(args));
  }
  close() {
    this.closed = true;
    this.lifetime.abort();
    return Promise.all([...this.services.values(), ...this.retiring].map(service => service.close()));
  }
}
