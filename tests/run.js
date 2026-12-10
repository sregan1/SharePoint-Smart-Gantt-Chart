'use strict';
// Compiles the code under test, then runs every tests/*.test.js with Node's
// built-in test runner. Usage: npm run test:unit
const { spawnSync } = require('child_process');
const fs = require('fs');
const path = require('path');

const root = path.join(__dirname, '..');
const out = path.join(root, 'temp', 'test-build');
fs.rmSync(out, { recursive: true, force: true });

const tsc = spawnSync(process.execPath, [require.resolve('typescript/bin/tsc'), '-p', path.join(__dirname, 'tsconfig.json')],
  { cwd: root, stdio: 'inherit' });
if (tsc.status !== 0) {
  console.error('\nTypeScript compile of the test build failed.');
  process.exit(tsc.status || 1);
}

const files = fs.readdirSync(__dirname).filter(f => f.endsWith('.test.js')).map(f => path.join(__dirname, f));
const run = spawnSync(process.execPath, ['--test', ...files], { cwd: root, stdio: 'inherit' });
process.exit(run.status === null ? 1 : run.status);
