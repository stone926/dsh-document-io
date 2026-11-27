import type { RuntimeEvidence } from './setup-runtime.js';

export type SetupCapability = 'word' | 'workbook' | 'structured';
export type RuntimeSelection = { kind: 'candidate'; id: string } | { kind: 'explicit'; path: string } | { kind: 'managed' };
export interface SetupSelection {
  python: RuntimeSelection;
  uv: RuntimeSelection;
}
export interface CapabilityStatus { ready: boolean; reason?: string }
export type SetupPhase = 'planned' | 'acquiring-tool' | 'creating-environment' | 'installing-dependencies' | 'verifying' | 'committing' | 'succeeded' | 'cancelling' | 'cancelled' | 'failed' | 'interrupted';
export interface SetupJob {
  id: string;
  requestId: string;
  planId: string;
  profile: string;
  phase: SetupPhase;
  createdAt: string;
  updatedAt: string;
  generation?: string;
  progress?: { bytes: number; totalBytes?: number };
  error?: { code: string; message: string; retryable: boolean; diagnostic?: string };
}
export interface SetupPlan {
  id: string;
  profile: string;
  createdAt: string;
  expiresAt: string;
  selection: SetupSelection;
  python: RuntimeEvidence | null;
  uv: RuntimeEvidence | null;
  actions: Array<{ kind: 'download-uv' | 'download-python' | 'create-environment' | 'install-dependencies' | 'verify' | 'reuse'; description: string }>;
  writes: string[];
  sources: { pythonPackages: string; tools: string };
  downloadBytes: number | null;
  lockHash: string;
  policyHash: string;
  projectHash: string;
}
export interface BoundEnvironment {
  schemaVersion: 1;
  generation: string;
  identity: string;
  pythonExecutable: string;
  venvFingerprint?: string;
  base: RuntimeEvidence;
  installer: RuntimeEvidence;
  lockHash: string;
  projectHash: string;
  policyHash: string;
  workerProtocol: number;
  createdAt: string;
  capabilities: Record<SetupCapability, CapabilityStatus>;
  distributions: Array<{ name: string; version: string; location: string }>;
}
export interface SetupInspection {
  profile: string;
  host: { deployment: 'desktop' | 'web' | 'unknown'; node: RuntimeEvidence; desktopAvailability: string };
  candidates: { python: RuntimeEvidence[]; uv: RuntimeEvidence[] };
  environment: { state: 'missing' | 'needs-choice' | 'preparing' | 'ready' | 'repair-required'; generation?: string; reason?: string };
  capabilities: Record<SetupCapability, CapabilityStatus>;
  binding?: BoundEnvironment;
  lastJob?: SetupJob;
  diagnostics: string[];
}
export interface SetupManagerOptions {
  home?: string;
  profile?: string;
  deployment?: 'desktop' | 'web' | 'unknown';
  pythonSource?: string;
  uvPath?: string;
  legacyPythonPath?: string;
  network?: { proxy?: string; caFile?: string; offline?: boolean };
}
