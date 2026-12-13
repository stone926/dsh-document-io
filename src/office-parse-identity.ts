import { createHash } from 'node:crypto';
import { readdir, readFile } from 'node:fs/promises';
import { SYMBOL_MAPS_FILE } from './symbol-maps.js';
import { ADOBE_GLYPH_LIST_FILE, ZAPF_DINGBATS_GLYPH_LIST_FILE } from './font-pua.js';
import { createRequire } from 'node:module';
import { windowsMetafileBackend } from './office-gdiplus.js';
import { crossPlatformMetafileBackend } from './office-metafile-svg.js';
import { sharpInstallationIdentity } from './sharp-installation.js';
import type { DocumentConfig } from './service-types.js';
import { currentRecoveryMode, RECOVERY_POLICY_VERSION } from './recovery-policy.js';

const require = createRequire(import.meta.url);
const root = new URL('./', import.meta.url);
const semanticKeys = ['maxInputBytes', 'maxDocumentPages', 'maxImagePixels', 'maxImageBytes', 'maxImageDimension', 'maxArtifactBytes',
  'readMaxLineLength', 'maxViewBytes', 'maxXmlBytes', 'maxArchiveEntries', 'maxUncompressedBytes', 'maxXmlDepth', 'maxXmlNodes',
  'maxXmlTextChars', 'maxWorkbookSheets', 'maxWorkbookObjects', 'maxRangeCells', 'maxWordObjects', 'maxEmbeddedDepth',
  'maxChartCells', 'maxChartFallbackBytes', 'maxDiagramNodes', 'maxDiagramConnections', 'maxDiagramDepth',
  'mermaidMaxNodes', 'mermaidMaxEdges', 'mermaidMaxNodeChars', 'maxAltChunkBytes', 'maxWorksheetRules',
  'maxDefinedNamesInIndex', 'connectorSnapToleranceEmu', 'connectorLabelDistanceEmu'] as const;

export function officeParseConfig(config: Partial<DocumentConfig>) {
  return Object.fromEntries(semanticKeys.flatMap(key => config[key] === undefined ? [] : [[key, config[key]]]));
}

let implementation: Promise<string> | undefined;
async function digestModules(): Promise<string> {
  const hash = createHash('sha256');
  const names = (await readdir(root)).filter(name => /^(office-worker|office-parse-identity|font-.+|pptx-.+|ooxml-.+|mermaid-projection|media-containers|embedded-(?:office-artifacts|document-payload)|doc-.+|legacy-.+|cfb-.+|office-math-.+|office-(image-.+|static-.+|bitmap|gdiplus|gdi-fonts|metafile(?:-[^/]+)?)|sharp-(installation|runtime)|package-identity|original-image|image-(exif|delivery)|(?:gif|jpeg|png|webp)-image|png-animation|xlsx-(zip.*|xml.*|budget|opc.*)|word-.+|symbol-maps|table-(semantics|records)|grid|merge-sweep|line-escape|cell-records|picture-resources|config|zip-inflate|xml-feed|opc-paths|digest-file)\.js$/.test(name)).sort();
  for (let at = 0; at < names.length; at += 12) {
    const batch = names.slice(at, at + 12);
    const buffers = await Promise.all(batch.map(name => readFile(new URL(name, root))));
    batch.forEach((name, index) => hash.update(name).update(buffers[index]!));
  }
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
