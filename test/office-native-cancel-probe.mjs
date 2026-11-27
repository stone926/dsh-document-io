import { createRequire } from 'node:module';
import { pathToFileURL } from 'node:url';
import { readFile, writeFile } from 'node:fs/promises';
import { createHash, randomUUID } from 'node:crypto';
import { join, resolve } from 'node:path';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import { snapshotHostSource } from '../dist/office-file-read.js';
import { workerEnvironment } from '../dist/worker-supervisor.js';

const [runtimeArgument, scratchArgument] = process.argv.slice(2);
if (process.platform !== 'win32' || !runtimeArgument || !scratchArgument) throw new Error('Windows arguments: installed DSH root, existing synthetic range-probe directory');
const scratch = resolve(scratchArgument), execute = promisify(execFile), env = workerEnvironment(scratch);
const requireHost = createRequire(join(resolve(runtimeArgument), 'package.json'));
const [{ Context }, { OfficeKit }] = await Promise.all([
  import(pathToFileURL(requireHost.resolve('@deepseek-ai/cordis')).href),
  import(pathToFileURL(requireHost.resolve('@deepseek-ai/dsh-office-kit')).href),
]);
const maxInputBytes = 16 * 1024 * 1024, maxOutputBytes = 32 * 1024 * 1024;
const suffix = randomUUID(), inputPath = join(scratch, 'cancel-large.xlsx');
const hash = async file => createHash('sha256').update(await readFile(file)).digest('hex');
const sourceHash = await hash(inputPath);
const ctx = new Context();
function source(file, digest) {
  return snapshotHostSource({ directory: scratch, file, hash: digest }, maxInputBytes);
}

async function ownedPids() {
  const program = `$owned = @(Get-CimInstance Win32_Process -Filter "Name = 'dsoffice.exe' AND ParentProcessId = ${process.pid}" | ForEach-Object { [int]$_.ProcessId }); @{ pids = $owned } | ConvertTo-Json -Compress`;
  const result = await execute('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', program], { env, windowsHide: true, maxBuffer: 4096, timeout: 10000 });
  return JSON.parse(result.stdout).pids;
}

async function cancelObserved(run, evidence) {
  const baseline = await ownedPids();
  const helpers = async () => (await ownedPids()).filter(pid => !baseline.includes(pid));
  const controller = new AbortController();
  let settled = false;
  const operation = run(controller.signal).then(
    () => { settled = true; return { ok: true }; },
    error => { settled = true; return { ok: false, code: error.code, name: error.name }; },
  );
  try {
    const observeUntil = Date.now() + 15000;
    let seen = [];
    while (!settled && Date.now() < observeUntil) {
      seen = await helpers();
      if (seen.length) break;
    }
    if (!seen.length) {
      if (settled) evidence.resultBeforeObservation = await operation;
      throw new Error('Native helper was not observed before operation completion');
    }
    evidence.observedOwnedPids = seen;
    const began = Date.now();
    controller.abort();
    evidence.cancelResult = await operation;
    evidence.cancellationSettledMs = Date.now() - began;
    const cleanupUntil = Date.now() + 15000;
    do {
      evidence.remainingOwnedPids = await helpers();
    } while (evidence.remainingOwnedPids.length && Date.now() < cleanupUntil);
    evidence.originalHashUnchanged = sourceHash === await hash(inputPath);
    if (evidence.cancelResult.ok || evidence.cancelResult.name !== 'AbortError'
      || evidence.remainingOwnedPids.length || !evidence.originalHashUnchanged) throw new Error('Shared Office cancellation did not stop its native helper cleanly');
    evidence.status = 'verified';
  } finally {
    controller.abort();
    await operation;
  }
}

const evidence = { node: process.version, platform: process.platform, arch: process.arch, status: 'unverified', pdfCancellation: {}, rangeCancellation: {} };
try {
  new OfficeKit(ctx, OfficeKit.Config({ outputDirectory: join(scratch, `office-outputs-${suffix}`), timeoutMs: 120000, maxInputBytes, maxOutputBytes }));
  await ctx.fiber.await();
  const provider = ctx.officeKit;
  const request = { extension: 'xlsx', source: await source(inputPath, sourceHash) };
  await cancelObserved(signal => provider.convert({ ...request, priority: 'foreground' }, signal), evidence.pdfCancellation);
  await cancelObserved(signal => provider.renderImages({ ...request, sheet: 'Cancellation synthetic', range: 'A1:D60000',
    dpi: 144, maxImages: 10000, maxPixels: 16777216, maxDimension: 8192, maxBytes: maxOutputBytes }, signal), evidence.rangeCancellation);
  const recoveryPath = join(scratch, 'range-styled.xlsx');
  const recovery = await provider.convert({ extension: 'xlsx', priority: 'foreground', source: await source(recoveryPath, await hash(recoveryPath)) });
  evidence.recoveryPdfBytes = recovery.pdf.byteLength;
  if (evidence.recoveryPdfBytes <= 1000) throw new Error('Shared Office conversion did not recover after cancellation');
  evidence.status = 'verified';
} catch (error) {
  evidence.status = 'failed';
  evidence.reason = error.code ?? error.message;
  process.exitCode = 1;
} finally {
  await ctx.fiber.dispose();
  evidence.afterDisposeOwnedPids = await ownedPids();
}
await writeFile(join(scratch, `native-cancel-evidence-${suffix}.json`), JSON.stringify(evidence, null, 2), { flag: 'wx', mode: 0o600 });
console.log(JSON.stringify(evidence));
