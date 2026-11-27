#!/usr/bin/env node
if (process.argv[2] !== 'doctor') process.argv.splice(2, 0, 'doctor');
import('../dist/cli.js');
