#!/usr/bin/env node
import { readFile } from 'node:fs/promises';
import { SetupManager } from './setup-manager.js';
import { runDoctor } from './doctor.js';
import { runCli } from './cli-command.js';
import { packagePath } from './package-root.js';

void runCli(process.argv.slice(2), {
  createManager: options => new SetupManager(options),
  runDoctor,
  version: async () => {
    const manifest = JSON.parse(await readFile(packagePath('package.json'), 'utf8')) as { version: string };
    return manifest.version;
  },
  output: text => process.stdout.write(`${text}\n`),
  error: text => process.stderr.write(`${text}\n`),
}).then(code => { process.exitCode = code; }).catch(() => {
  process.stderr.write('SETUP_COMMAND_FAILED: unable to close the setup service.\n');
  process.exitCode = 1;
});
