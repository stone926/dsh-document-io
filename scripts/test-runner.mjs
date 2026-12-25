import { spawn, spawnSync } from 'node:child_process';
import { existsSync, readFileSync, statSync } from 'node:fs';
import { glob, mkdir, writeFile } from 'node:fs/promises';
import { availableParallelism } from 'node:os';
import { dirname, relative, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { REPORT_PREFIX } from './test-job-reporter.mjs';

const scriptDir = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(scriptDir, '..');
const timingsPath = resolve(repoRoot, '.local', 'test-timings.json');
const reporterUrl = pathToFileURL(resolve(scriptDir, 'test-job-reporter.mjs')).href;

const VALUE_FLAGS = new Set([
  '--test-name-pattern',
  '--test-skip-pattern',
  '--test-reporter',
  '--test-reporter-destination',
  '--test-concurrency',
  '--test-shard',
  '--test-timeout',
  '--test-isolation',
  '--test-rerun-failures',
  '--test-global-setup',
]);

const PASSTHROUGH_FLAGS = [
  '--test-reporter',
  '--test-reporter-destination',
  '--test-isolation',
  '--test-shard',
  '--test-name-pattern',
  '--test-skip-pattern',
  '--watch',
];

const INTEGRATION_PATTERNS = [
  /hostHarness|sessionHostHarness|WorkspaceServices/,
  /new DocumentService\b|\bserviceFor\b/,
  /new (?:PdfWorker|OfficeWorker|WordReader|XlsxReader)\b/,
  /\b(?:readEbook|runImageWorker|openPdfiumDocument|extractNativePdf|renderNativePdf|pdfium-raster)\b/,
  /\bspawn(?:Sync)?\b/,
];

// Files touching process globals, module hooks, timers/mocks, native Office temp dirs,
// or module-level singletons run in dedicated processes rather than shared shards.
const ISOLATION_PATTERNS = [
  /process\.(?:chdir|env|exitCode|versions|cwd)/,
  /\b(?:registerHooks|syncBuiltinESMExports)\b/,
  /\bt\.mock\b|Date\.now\s*=|globalThis\.|\.prototype\.\w+\s*=/,
  /\bnativeOfficeTest\b/,
  /Module\._load|require\.cache|SHARP_UNAVAILABLE|sharpUnavailable|PdfPageCache/,
  /\b(?:FPDF_DestroyLibrary|createPdfRuntime)\b/,
];

const hasGlobChars = value => /[*?[\]{}]/.test(value);
const slash = value => value.replaceAll('\\', '/');

function parseTestArgs(rawArgs) {
  let fast = false;
  let profile = false;
  let testMode = false;
  const flags = [];
  const targets = [];

  for (let i = 0; i < rawArgs.length; i++) {
    const arg = rawArgs[i];
    if (arg === '--fast') { fast = true; continue; }
    if (arg === '--profile') { profile = true; continue; }
    if (arg === '--test') { testMode = true; flags.push(arg); continue; }
    if (testMode && arg.startsWith('-')) {
      flags.push(arg);
      if (VALUE_FLAGS.has(arg) && i + 1 < rawArgs.length) {
        flags.push(rawArgs[++i]);
      }
      continue;
    }
    if (testMode) targets.push(arg);
    else flags.push(arg);
  }
  return { fast, profile, testMode, flags, targets };
}

async function expandTargets(targets) {
  const expanded = [];
  const seen = new Set();
  for (const target of targets) {
    if (hasGlobChars(target)) {
      const matched = [];
      for await (const entry of glob(target, { cwd: process.cwd() })) {
        matched.push(entry);
      }
      matched.sort();
      for (const entry of matched) {
        const key = resolve(entry);
        if (!seen.has(key)) { seen.add(key); expanded.push(entry); }
      }
    } else {
      const key = resolve(target);
      if (!seen.has(key)) { seen.add(key); expanded.push(target); }
    }
  }
  return expanded;
}

function inspectFile(filePath) {
  try {
    const source = readFileSync(filePath, 'utf8');
    const size = statSync(filePath).size;
    let multiplier = 1;
    if (INTEGRATION_PATTERNS[0].test(source)) multiplier = 12;
    else if (INTEGRATION_PATTERNS[1].test(source)) multiplier = 10;
    else if (INTEGRATION_PATTERNS[2].test(source) || INTEGRATION_PATTERNS[3].test(source)) multiplier = 8;
    else if (INTEGRATION_PATTERNS[4].test(source)) multiplier = 6;
    const isolate = ISOLATION_PATTERNS.some(pattern => pattern.test(source));
    return { isUnit: multiplier === 1, isolate, staticWeight: size * multiplier };
  } catch {
    return { isUnit: true, isolate: true, staticWeight: 0 };
  }
}

function loadRecordedTimings() {
  if (resolve(process.cwd()) !== repoRoot || !existsSync(timingsPath)) return {};
  try {
    const parsed = JSON.parse(readFileSync(timingsPath, 'utf8'));
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

function extractConcurrency(flags) {
  for (let i = 0; i < flags.length; i++) {
    const flag = flags[i];
    if (flag === '--test-concurrency' && i + 1 < flags.length) return Number(flags[i + 1]);
    if (flag.startsWith('--test-concurrency=')) return Number(flag.slice('--test-concurrency='.length));
  }
  return undefined;
}

function stripConcurrency(flags) {
  const result = [];
  for (let i = 0; i < flags.length; i++) {
    const flag = flags[i];
    if (flag === '--test-concurrency') { i++; continue; }
    if (flag.startsWith('--test-concurrency=')) continue;
    result.push(flag);
  }
  return result;
}

function hasPassthroughFlags(flags) {
  return flags.some(flag => PASSTHROUGH_FLAGS.some(prefix => flag === prefix || flag.startsWith(`${prefix}=`)));
}

function estimateEntries(files) {
  const recorded = loadRecordedTimings();
  return files.map(file => {
    const abs = resolve(file);
    const rel = slash(relative(repoRoot, abs));
    const info = inspectFile(abs);
    const knownMs = typeof recorded[rel] === 'number' && recorded[rel] > 0 ? recorded[rel] : undefined;
    // Heuristic conversion when no timing cache exists: ~50ms per 10KB unit, scaled by tier.
    const weight = knownMs ?? Math.max(50, Math.round(info.staticWeight / 200));
    return { file, abs, rel, ...info, weight };
  });
}

function packShards(entries, shardCount) {
  const ordered = [...entries].sort((a, b) => b.weight - a.weight);
  const bins = Array.from({ length: Math.min(shardCount, ordered.length) }, () => ({ files: [], weight: 0 }));
  for (const entry of ordered) {
    let lightest = bins[0];
    for (let i = 1; i < bins.length; i++) {
      if (bins[i].weight < lightest.weight) lightest = bins[i];
    }
    lightest.files.push(entry.file);
    lightest.weight += entry.weight;
  }
  return bins.filter(bin => bin.files.length > 0).map((bin, index) => ({
    kind: 'shard',
    label: `shard-${index + 1}`,
    files: bin.files,
    weight: bin.weight,
  }));
}

let cachedSupportsTestIsolationNone;
function supportsTestIsolationNone() {
  if (cachedSupportsTestIsolationNone === undefined) {
    const probe = spawnSync(process.execPath, ['--test-isolation=none', '-e', ''], {
      stdio: 'ignore',
      windowsHide: true,
    });
    cachedSupportsTestIsolationNone = probe.status === 0;
  }
  return cachedSupportsTestIsolationNone;
}

function runJob(job, forwardedFlags, env) {
  return new Promise(resolveJob => {
    const args = [
      ...forwardedFlags,
      ...(job.kind === 'shard' && supportsTestIsolationNone() ? ['--test-isolation=none'] : []),
      `--test-reporter=${reporterUrl}`,
      ...job.files,
    ];
    const child = spawn(process.execPath, args, {
      cwd: process.cwd(),
      env,
      windowsHide: true,
      stdio: ['ignore', 'pipe', 'pipe'],
    });
    let stdout = '';
    let stderr = '';
    child.stdout.setEncoding('utf8').on('data', chunk => { stdout += chunk; });
    child.stderr.setEncoding('utf8').on('data', chunk => { stderr += chunk; });
    child.on('error', error => {
      resolveJob({ job, code: 1, signal: null, report: null, stdout, stderr: `${stderr}\n${error.message}`.trim() });
    });
    child.on('close', (code, signal) => {
      let report = null;
      const noise = [];
      for (const line of stdout.split(/\r?\n/)) {
        if (line.startsWith(REPORT_PREFIX)) {
          try { report = JSON.parse(line.slice(REPORT_PREFIX.length)); } catch {}
        } else if (line) {
          noise.push(line);
        }
      }
      resolveJob({ job, code: code ?? 1, signal: signal ?? null, report, stdout: noise.join('\n'), stderr: stderr.trim() });
    });
  });
}

async function runShardedSuite(entries, flags, { concurrency, profile }) {
  const started = performance.now();
  const isolated = entries.filter(entry => entry.isolate);
  const shardSafe = entries.filter(entry => !entry.isolate);
  // Use finer shards (~2x concurrency) so work-stealing balances uneven shards
  // and heavy isolated files launch immediately alongside the heaviest shards.
  const shardCount = shardSafe.length >= 2
    ? Math.max(2, Math.min(shardSafe.length, concurrency * 2))
    : shardSafe.length;

  const jobs = [
    ...packShards(shardSafe, shardCount),
    ...isolated.map(entry => ({ kind: 'isolated', label: entry.rel, files: [entry.file], weight: entry.weight })),
  ].sort((a, b) => b.weight - a.weight);

  const forwardedFlags = stripConcurrency(flags);
  const env = {
    ...process.env,
    DOCIO_REPO_ROOT: repoRoot,
    ...(process.env.VIPS_CONCURRENCY ? {} : { VIPS_CONCURRENCY: '2' }),
    ...(process.env.DOCIO_TEST_INTRA_CONCURRENCY ? {} : { DOCIO_TEST_INTRA_CONCURRENCY: '2' }),
  };

  let cursor = 0;
  let totalPass = 0;
  let totalFail = 0;
  let totalSkip = 0;
  let totalTodo = 0;
  const allFailures = [];
  const crashedJobs = [];
  const fileDurations = {};
  const jobDurations = [];

  async function worker() {
    while (cursor < jobs.length) {
      const job = jobs[cursor++];
      const outcome = await runJob(job, forwardedFlags, env);
      if (outcome.report) {
        totalPass += outcome.report.pass;
        totalFail += outcome.report.fail;
        totalSkip += outcome.report.skip;
        totalTodo += outcome.report.todo;
        allFailures.push(...outcome.report.failures);
        Object.assign(fileDurations, outcome.report.fileDurations);
        jobDurations.push({ label: job.label, files: job.files.length, ms: outcome.report.jobDurationMs ?? 0 });
      }
      if (outcome.code !== 0 && (!outcome.report || outcome.report.fail === 0)) {
        crashedJobs.push(outcome);
      }
    }
  }

  await Promise.all(Array.from({ length: Math.min(concurrency, jobs.length) }, () => worker()));

  const wallSeconds = (performance.now() - started) / 1000;
  const totalTests = totalPass + totalFail + totalSkip + totalTodo;
  const shardSummary = `${jobs.filter(j => j.kind === 'shard').length} shards + ${isolated.length} isolated`;
  console.log(
    `Tests ${totalTests} | pass ${totalPass} | skip ${totalSkip} | fail ${totalFail} | ${wallSeconds.toFixed(2)}s (${entries.length} files, ${shardSummary}, concurrency=${concurrency})`,
  );

  if (profile) {
    const sortedJobs = [...jobDurations].sort((a, b) => b.ms - a.ms);
    console.log('Top 12 slowest jobs:');
    for (const item of sortedJobs.slice(0, 12)) {
      console.log(`  ${(item.ms / 1000).toFixed(2).padStart(6)}s  ${item.label} (${item.files} file${item.files === 1 ? '' : 's'})`);
    }
    const sorted = Object.entries(fileDurations).sort((a, b) => b[1] - a[1]);
    const cpuSum = sorted.reduce((sum, [, ms]) => sum + ms, 0) / 1000;
    console.log(`Profile sum=${cpuSum.toFixed(1)}s | Top 20 slowest files:`);
    for (const [file, ms] of sorted.slice(0, 20)) {
      console.log(`  ${(ms / 1000).toFixed(2).padStart(6)}s  ${file}`);
    }
  }

  if (allFailures.length || crashedJobs.length) {
    for (const failure of allFailures) {
      console.error(`\n✖ ${failure.file} :: ${failure.name}`);
      if (failure.error?.stack) console.error(failure.error.stack);
      else if (failure.error?.message) console.error(`  ${failure.error.message}`);
    }
    for (const crashed of crashedJobs) {
      const reason = crashed.signal ? `signal ${crashed.signal}` : `code ${crashed.code}`;
      console.error(`\n✖ Job ${crashed.job.label} exited with ${reason}`);
      if (crashed.stderr) console.error(crashed.stderr);
      if (crashed.stdout) console.error(crashed.stdout);
    }
    process.exitCode = 1;
  }

  if (resolve(process.cwd()) === repoRoot && (profile || entries.length >= 20) && Object.keys(fileDurations).length) {
    const merged = {
      ...loadRecordedTimings(),
      ...Object.fromEntries(Object.entries(fileDurations).map(([file, ms]) => [file, Math.round(ms)])),
    };
    await mkdir(dirname(timingsPath), { recursive: true });
    await writeFile(timingsPath, JSON.stringify(merged, null, 2) + '\n', 'utf8');
  }
}

const rawArgs = process.argv.slice(2);
if (!rawArgs.length) throw new Error('Provide Node test arguments or a test script.');

const parsed = parseTestArgs(rawArgs);
if (!parsed.testMode || !parsed.targets.length) {
  const child = spawn(process.execPath, rawArgs, { stdio: 'inherit', windowsHide: true });
  child.on('error', error => { console.error(error.message); process.exitCode = 1; });
  child.on('exit', code => { process.exitCode = code ?? 1; });
} else {
  let files = await expandTargets(parsed.targets);
  let entries = estimateEntries(files);
  if (parsed.fast) {
    entries = entries.filter(entry => entry.isUnit);
    if (!entries.length) throw new Error('No fast unit test files matched.');
  }

  const explicitConcurrency = extractConcurrency(parsed.flags);
  const defaultConcurrency = Math.max(2, Math.min(availableParallelism(), 12));
  const concurrency = explicitConcurrency ?? defaultConcurrency;
  const useSharded = entries.length >= 2 && !hasPassthroughFlags(parsed.flags);

  if (useSharded) {
    await runShardedSuite(entries, parsed.flags, { concurrency, profile: parsed.profile });
  } else {
    const orderedFiles = entries.length >= 2
      ? [...entries].sort((a, b) => b.weight - a.weight).map(entry => entry.file)
      : entries.map(entry => entry.file);
    const finalArgs = [...parsed.flags];
    if (entries.length >= 2 && explicitConcurrency === undefined) {
      finalArgs.push(`--test-concurrency=${concurrency}`);
    }
    finalArgs.push(...orderedFiles);
    const child = spawn(process.execPath, finalArgs, { stdio: 'inherit', windowsHide: true });
    child.on('error', error => { console.error(error.message); process.exitCode = 1; });
    child.on('exit', code => { process.exitCode = code ?? 1; });
  }
}
