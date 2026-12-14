import type { DocumentConfig, PartialDocumentConfig, ServiceDependencies, ServiceArgs } from './service-types.js';
import { resolve } from 'node:path';
import { resolveConfig, resolveDecodedStateCacheChars } from './config.js';
import { DocumentService } from './document-service.js';
import { DecodedStates } from './decoded-states.js';
import { workspacePaths } from './paths.js';
import { DocumentError } from './errors.js';

type WorkspaceArgs = ServiceArgs & { workspace: string };
type WorkspaceDependencies = Omit<ServiceDependencies, 'workspace'>;

export class WorkspaceServices {
  config: DocumentConfig; dependencies: WorkspaceDependencies; services: Map<string, DocumentService>; closed: boolean;
  constructor(config: PartialDocumentConfig, dependencies: WorkspaceDependencies = {}) {
    this.config = resolveConfig(config);
    this.dependencies = { ...dependencies, decodedStates: dependencies.decodedStates ?? new DecodedStates(resolveDecodedStateCacheChars(this.config.workerIdleMemoryMb)) };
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
  private dispatch<T>(input: WorkspaceArgs, work: (service: DocumentService, args: ServiceArgs) => Promise<T>): Promise<T> {
    const request = { ...input, recoveryMode: input.recoveryMode ?? this.config.recoveryMode };
    const service = this.forWorkspace(input.workspace);
    return request.resourceUri ? work(service, request) : service.withInputSnapshot(request, args => work(service, args));
  }
  async resolveResource(args: { uri: string; workspace: string; sessionId?: string; signal?: AbortSignal }) {
    return this.forWorkspace(args.workspace).resolveResource(args);
  }
  withReading<T>(input: WorkspaceArgs, work: (access: import('./view/resources.js').DocumentAccess) => Promise<T>) {
    return this.dispatch(input, (service, args) => service.withReading(args, work));
  }
  async readResource(input: WorkspaceArgs) {
    return this.dispatch(input, (service, args) => service.readResource(args));
  }
  async readNavigation(input: WorkspaceArgs) {
    return this.dispatch(input, (service, args) => service.readNavigation(args));
  }
  async renderResource(input: WorkspaceArgs) {
    return this.dispatch(input, (service, args) => service.renderResource(args));
  }
  async renderResources(input: WorkspaceArgs) {
    return this.dispatch(input, (service, args) => service.renderResources(args));
  }
  async exportResource(input: WorkspaceArgs) {
    return this.dispatch(input, (service, args) => service.exportResource(args));
  }
  close() {
    this.closed = true;
    return Promise.all([...this.services.values()].map(service => service.close()));
  }
}
