import { readFile, mkdir } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { DEFAULTS } from '../dist/document-service.js';
import { WordReader } from '../dist/word-reader.js';
import { decodeWordGraphStore } from '../dist/word-graph-store.js';
import { WorkerSupervisor } from '../dist/worker-supervisor.js';

const input = [];
for await (const chunk of process.stdin) input.push(chunk);
const { source, outputDir, config: overrides, pythonPath, origin = 'original', original } = JSON.parse(Buffer.concat(input));
const config = { ...DEFAULTS, ...overrides };
const python = new WorkerSupervisor({ root: dirname(outputDir), pythonPath });
const reader = new WordReader(config, () => python);
try {
  await mkdir(outputDir, { recursive: true });
  const built = await reader.build({ source, outputDir, origin, original, reading: { alias: 'fixture.docx', format: 'docx',
    limits: { lineWidth: 2000, maxOutputBytes: config.maxViewBytes, maxTableRowBytes: 65536, grid: {} } } });
  const graph = decodeWordGraphStore(await readFile(join(outputDir, built.graph.file)));
  const entries = [...graph.objects.filter(obj => obj.attributes.sourceXmlKind).map(obj => [obj.sourceId, obj]),
    ...[...(graph.inventory?.metadata ?? []), ...graph.inventory.branches.flatMap(b => b.alternatives),
      ...graph.objects.flatMap(obj => obj.attributes.drawingResiduals ?? [])].map(item => [JSON.stringify([item.locator.part, item.locator.nodePath]),
      { locator: item.locator, attributes: { sourceXmlKind: 'reserialized-fragment' } }])];
  const evidence = await reader.sourceXml({ file: source, sha256: built.sourceSha256 }, entries.map(([, target]) => target));
  console.log(JSON.stringify({ graph, evidence: Object.fromEntries(entries.map(([key], i) => [key, evidence[i]])) }));
} catch (error) {
  if (typeof error.code !== 'string' || !error.code.startsWith('DOCUMENT_')) throw error;
  console.log(JSON.stringify({ error: { code: error.code, message: error.message } }));
} finally { await reader.dispose(); await python.dispose(); }
