import { spawn } from 'node:child_process';

const args = process.argv.slice(2);
if (!args.length) throw new Error('Provide Node test arguments or a test script.');
const child = spawn(process.execPath, args, { stdio: 'inherit', windowsHide: true });
child.on('error', error => { console.error(error.message); process.exitCode = 1; });
child.on('exit', code => { process.exitCode = code ?? 1; });
