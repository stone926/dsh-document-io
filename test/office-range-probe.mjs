import { createRequire } from 'node:module';
import { createHash } from 'node:crypto';
import { pathToFileURL } from 'node:url';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { resolve, join } from 'node:path';
import { OfficeHost } from '../dist/office-host.js';
import { OfficeRangeRenderer } from '../dist/office-range-renderer.js';
import { generateRangeFixtures } from '../scripts/generate-office-range.mjs';
import { rangePixelCounts } from './image-pixels.js';

const [runtimeArgument, scratchArgument] = process.argv.slice(2);
if (!runtimeArgument || !scratchArgument) throw new Error('Arguments: installed DSH root, fresh synthetic scratch root');
const runtime = resolve(runtimeArgument), scratch = resolve(scratchArgument);
await mkdir(scratch, { mode: 0o700 });
await generateRangeFixtures(scratch);
const requireHost = createRequire(join(runtime, 'package.json'));
const [{ Context }, { default: OfficeKit }] = await Promise.all([
  import(pathToFileURL(requireHost.resolve('@deepseek-ai/cordis')).href),
  import(pathToFileURL(requireHost.resolve('@deepseek-ai/dsh-office-kit')).href),
]);
const ctx = new Context();
const evidence = { node: process.version, platform: process.platform, arch: process.arch, rangeStatus: 'unverified' };
try {
  const provider = new OfficeKit(ctx, OfficeKit.Config({ outputDirectory: join(scratch, 'office-outputs'), timeoutMs: 120000,
    maxInputBytes: 16 * 1024 * 1024, maxOutputBytes: 32 * 1024 * 1024 }));
  await ctx.fiber.await();
  const renderer = new OfficeRangeRenderer({ host: new OfficeHost(() => provider), enabled: true });
  const file = join(scratch, 'range-styled.xlsx'), hash = createHash('sha256').update(await readFile(file)).digest('hex');
  evidence.health = await renderer.health();
  const { image, ...metadata } = await renderer.render({ directory: scratch, file, hash }, { sheet: '预算 表', range: 'A1:D6', dpi: 144 });
  evidence.image = metadata;
  const path = join(scratch, 'range.png');
  await writeFile(path, image, { flag: 'wx', mode: 0o600 });
  evidence.pixels = await rangePixelCounts(image);
  const pixels = evidence.pixels;
  evidence.rangeStatus = pixels.opaque > pixels.pixels * 0.95 && pixels.yellow > 1000 && pixels.purple > 1000 && pixels.black > 500 && pixels.red === 0 ? 'pixel-probe-passed' : 'pixel-probe-failed';
} catch (error) { evidence.rangeStatus = 'render-failed'; evidence.reason = error.code ?? error.message; }
finally { await ctx.fiber.dispose(); }
await writeFile(join(scratch, 'evidence.json'), JSON.stringify(evidence, null, 2), { flag: 'wx', mode: 0o600 });
console.log(JSON.stringify(evidence));
