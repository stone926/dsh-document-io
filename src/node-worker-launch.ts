import { dirname, isAbsolute, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { resolveWorkerHeapMb } from './config.js';
import { DocumentError } from './errors.js';
import type { DocumentConfig } from './service-types.js';

export function nodeWorkerLaunch(entryUrl: URL, name: string, limits: DocumentConfig, options: { windowsProcessTree?: boolean } = {}) {
  const entry = fileURLToPath(entryUrl), desktop = Boolean(process.versions.electron);
  const heapMb = resolveWorkerHeapMb(limits, 'default');
  const startupMessage = desktop ? `The bundled Node runtime could not start the ${name} worker. Repair the DSH Desktop installation.`
    : `The Node ${name} worker could not start. Verify the plugin installation and run doctor.`;
  return {
    ...options,
    get executable() {
      if (!desktop) return process.execPath;
      const runtime = process.env.DSH_PRIMARY_RUNTIME;
      if (!runtime || !isAbsolute(runtime)) throw new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE', startupMessage, { stage: 'startup' });
      return join(runtime, 'dependencies', 'node', 'bin', process.platform === 'win32' ? 'node.exe' : 'node');
    },
    args: [`--max-old-space-size=${heapMb}`, entry], cwd: dirname(entry), startupMessage,
  };
}
