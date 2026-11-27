import type { DocumentConfig, ServiceDependencies, ServiceArgs } from './service-types.js';
import { resolve } from 'node:path';
import { DocumentService } from './document-service.js';
import { DecodedStates } from './decoded-states.js';
import { workspacePaths } from './paths.js';
import { DocumentError } from './errors.js';
import type { SetupManager } from './setup-manager.js';
import type { BoundEnvironment, SetupCapability } from './setup-types.js';
import { SetupError } from './setup-storage.js';
import { isEbook, isPresentation, isWord } from './document-formats.js';
import { parseResourceUri } from './resource-uri.js';

type WorkspaceArgs = ServiceArgs & { workspace: string };

function setupRequired(reason: string, message: string) {
  return new DocumentError('DOCUMENT_SETUP_REQUIRED', message,
    { stage: 'setup', reason, requiresUserAction: true, setup: { bundle: 'dsh-document-io', action: 'open-bundle' } });
}

function capability(args: ServiceArgs, image: boolean): SetupCapability | undefined {
  if (isEbook(args.format) || args.format === 'pdf' || args.format === 'xlsx') return;
  if (image || args.intent === 'image' || args.exportFormat === 'png') {
    const route = args.resourceUri && parseResourceUri(args.resourceUri).route;
    if (args.format === 'pptx' && (!route || /^slides\/[1-9]\d*\/(?:renders\/[1-9]\d*\/)?image\.png$/.test(route))) return;
    if (args.format === 'docx' && (!route || route.startsWith('layout/'))) return;
  }
  if (isWord(args.format)) return 'word';
  if (args.format === 'xls') return 'workbook';
  if (isPresentation(args.format)) return 'structured';
}

export class WorkspaceServices {
  config: Partial<DocumentConfig>; dependencies: Omit<ServiceDependencies, 'workspace'>; services: Map<string, DocumentService>; closed: boolean;
  readonly retiring = new Set<DocumentService>();
  constructor(config: Partial<DocumentConfig>, dependencies: Omit<ServiceDependencies, 'workspace'> = {}, private readonly setup?: SetupManager) {
    this.config = config;
    this.dependencies = { ...dependencies, decodedStates: dependencies.decodedStates ?? new DecodedStates() };
    this.services = new Map();
    this.closed = false;
  }
  forWorkspace(workspace: string) {
    if (this.closed) throw new DocumentError('FS_ABORTED', 'Document service is closed.');
    workspacePaths(workspace);
    const key = resolve(workspace);
    if (!this.services.has(key)) this.services.set(key, new DocumentService(this.config, { ...this.dependencies, workspace: key }));
    return this.services.get(key)!;
  }
  private async binding(setup: SetupManager): Promise<BoundEnvironment> {
    if (this.closed) throw new DocumentError('FS_ABORTED', 'Document service is closed.');
    let binding;
    try { binding = await setup.resolveBinding(); }
    catch (error) {
      if (this.closed) throw new DocumentError('FS_ABORTED', 'Document service is closed.');
      throw setupRequired(error instanceof SetupError ? error.code.toLowerCase().replaceAll('_', '-') : 'setup-unavailable',
        'Prepare or repair the document environment in the dsh-document-io plugin details before reading this document.');
    }
    if (this.closed) throw new DocumentError('FS_ABORTED', 'Document service is closed.');
    return binding;
  }
  private bound(workspace: string, binding: BoundEnvironment, capability?: SetupCapability): DocumentService {
    if (this.closed) throw new DocumentError('FS_ABORTED', 'Document service is closed.');
    if (capability && !binding.capabilities[capability].ready) throw setupRequired('capability-not-ready',
      `The ${capability} capability needs environment verification in the dsh-document-io plugin details.`);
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
      return work(this.bound(workspace, await this.binding(setup), required), args);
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
    return Promise.all([...this.services.values(), ...this.retiring].map(service => service.close()));
  }
}
