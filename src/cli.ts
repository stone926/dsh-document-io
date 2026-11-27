#!/usr/bin/env node
import { readFile } from 'node:fs/promises';
import { runDoctor } from './doctor.js';
import { packagePath } from './package-root.js';

const help = 'Usage: docio doctor\n\nChecks native document readers and PDF rendering. Check Office conversion in the target DSH Host\'s Office service.\n  --help, -h    Show help\n  --version     Show package version';
const args = process.argv.slice(2);
if (args[0] === 'doctor' && args.length === 1) {
  await runDoctor();
} else if (!args.length || (args.length === 1 || args.length === 2 && args[0] === 'doctor') && ['-h', '--help'].includes(args.at(-1)!)) {
  console.log(help);
} else if (args.length === 1 && args[0] === '--version') {
  const manifest = JSON.parse(await readFile(packagePath('package.json'), 'utf8')) as { version: string };
  console.log(manifest.version);
} else {
  console.error(help);
  process.exitCode = 2;
}
