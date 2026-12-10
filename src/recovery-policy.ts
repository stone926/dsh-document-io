import { AsyncLocalStorage } from 'node:async_hooks';

export type RecoveryMode = 'strict' | 'heuristic';
export const DEFAULT_RECOVERY_MODE: RecoveryMode = 'strict';
export const RECOVERY_POLICY_VERSION = 'character-recovery-v1';

const recoveryMode = new AsyncLocalStorage<RecoveryMode>();

export function currentRecoveryMode(fallback: RecoveryMode = DEFAULT_RECOVERY_MODE): RecoveryMode {
  return recoveryMode.getStore() ?? fallback;
}

export function withRecoveryMode<T>(mode: RecoveryMode | undefined, callback: () => T): T {
  return recoveryMode.run(mode ?? currentRecoveryMode(), callback);
}

export type RecoveryDerivation = 'literal' | 'declared' | 'normative-decoding' | 'conventional-mapping'
  | 'nominal-glyph-equivalence' | 'engine-extraction' | 'heuristic' | 'unresolved';

export interface RecoveryAssessment {
  sourceLayer: 'original' | 'normalized' | 'backend';
  derivation: RecoveryDerivation;
  evidenceStatus: 'verified' | 'supported' | 'ambiguous' | 'conflicting' | 'unresolved';
  decision: 'accept' | 'retain-source' | 'retain-unresolved';
  mode: RecoveryMode;
  policyVersion: string;
}

export function recoveryAssessment(details: Omit<RecoveryAssessment, 'mode' | 'policyVersion'>): RecoveryAssessment {
  return { ...details, mode: currentRecoveryMode(), policyVersion: RECOVERY_POLICY_VERSION };
}
