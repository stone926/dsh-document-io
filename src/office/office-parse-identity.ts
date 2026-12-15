import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { SYMBOL_MAPS_FILE } from '../font/symbol-maps.js';
import { ADOBE_GLYPH_LIST_FILE, ZAPF_DINGBATS_GLYPH_LIST_FILE } from '../font/font-pua.js';
import { createRequire } from 'node:module';
import { hashDistModules } from '../module-digest.js';
import { windowsMetafileBackend } from './office-gdiplus.js';
import { crossPlatformMetafileBackend } from './office-metafile-svg.js';
import { sharpInstallationIdentity } from '../image/sharp-installation.js';
import type { DocumentConfig } from '../service-types.js';
import { currentRecoveryMode, RECOVERY_POLICY_VERSION } from '../recovery-policy.js';

const require = createRequire(import.meta.url);
const semanticKeys = ['maxInputBytes', 'maxDocumentPages', 'maxImagePixels', 'maxImageBytes', 'maxArtifactBytes',
  'readMaxLineLength', 'maxArchiveEntries', 'maxUncompressedBytes', 'maxNestingDepth',
  'maxRangeCells', 'maxEmbeddedDepth'] as const;

export function officeParseConfig(config: Partial<DocumentConfig>) {
  return Object.fromEntries(semanticKeys.flatMap(key => config[key] === undefined ? [] : [[key, config[key]]]));
}

let implementation: Promise<string> | undefined;
async function digestModules(): Promise<string> {
  const hash = createHash('sha256');
  await hashDistModules(hash, {
    entries: ['office-worker.js'],
    directories: ['office', 'pptx', 'doc', 'word', 'cfb', 'font', 'image', 'xlsx'],
    rootFiles: [
      'mermaid-projection.js', 'table-semantics.js', 'table-records.js', 'grid.js',
      'merge-sweep.js', 'line-escape.js', 'cell-records.js', 'config.js',
      'zip-inflate.js', 'xml-feed.js', 'opc-paths.js', 'digest-file.js',
    ],
  });
  hash.update(await readFile(SYMBOL_MAPS_FILE));
  hash.update(await readFile(ADOBE_GLYPH_LIST_FILE));
  hash.update(await readFile(ZAPF_DINGBATS_GLYPH_LIST_FILE));
  hash.update(JSON.stringify({ sharp: await sharpInstallationIdentity(), windowsMetafile: windowsMetafileBackend ?? null, crossPlatformMetafile: crossPlatformMetafileBackend }));
  for (const name of ['fflate', 'saxes', 'iconv-lite', 'string-width']) hash.update(name).update(require(name + '/package.json').version);
  hash.update(process.versions.unicode ?? '').update(process.platform).update(process.arch);
  return hash.digest('hex');
}
export async function officeParseFingerprint(config: Partial<DocumentConfig>, recoveryMode = currentRecoveryMode(config.recoveryMode)): Promise<string> {
  const code = await (implementation ??= digestModules().catch(error => { implementation = undefined; throw error; }));
  const policy = { config: officeParseConfig(config), recoveryMode, recoveryPolicyVersion: RECOVERY_POLICY_VERSION };
  return createHash('sha256').update(code).update(JSON.stringify(policy)).digest('hex');
}
