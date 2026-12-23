import { relative, resolve } from 'node:path';

export const REPORT_PREFIX = '__DOCIO_JOB_REPORT__:';

const repoRoot = resolve(process.env.DOCIO_REPO_ROOT ?? process.cwd());
const slash = value => value.replaceAll('\\', '/');

function formatError(error) {
  if (!error) return { message: 'Unknown test failure' };
  const cause = error.cause ?? error;
  const message = typeof cause.message === 'string' && cause.message.length
    ? cause.message
    : typeof error.message === 'string'
      ? error.message
      : String(cause);
  const stack = typeof cause.stack === 'string'
    ? cause.stack
    : typeof error.stack === 'string'
      ? error.stack
      : undefined;
  return {
    message,
    ...(cause.code !== undefined ? { code: String(cause.code) } : {}),
    ...(stack ? { stack } : {}),
  };
}

export default async function* docioJobReporter(source) {
  const started = performance.now();
  const fileDurations = {};
  const failures = [];
  let pass = 0;
  let fail = 0;
  let skip = 0;
  let todo = 0;

  const fileKey = data => {
    const raw = data?.entryFile ?? data?.file;
    return raw ? slash(relative(repoRoot, raw)) : undefined;
  };
  const addDuration = (data) => {
    // Only top-level (nesting === 0) tests/suites contribute to a file's duration,
    // avoiding double-counting subtests and eliminating shard queue wait time.
    if (data?.nesting !== 0) return;
    const key = fileKey(data);
    const ms = data?.details?.duration_ms;
    if (key && typeof ms === 'number' && ms >= 0) {
      fileDurations[key] = (fileDurations[key] ?? 0) + ms;
    }
  };

  for await (const event of source) {
    if (event.type === 'test:pass') {
      addDuration(event.data);
      if (event.data?.details?.type !== 'suite') {
        if (event.data?.skip !== undefined) skip++;
        else if (event.data?.todo !== undefined) todo++;
        else pass++;
      }
    } else if (event.type === 'test:fail') {
      addDuration(event.data);
      if (event.data?.details?.type !== 'suite') {
        fail++;
        failures.push({
          file: fileKey(event.data) ?? '',
          name: event.data?.name ?? '(unnamed test)',
          error: formatError(event.data?.details?.error),
        });
      }
    }
  }

  const jobDurationMs = performance.now() - started;
  yield `${REPORT_PREFIX}${JSON.stringify({ pass, fail, skip, todo, failures, fileDurations, jobDurationMs })}\n`;
}
