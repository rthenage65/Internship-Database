'use strict';

const fs = require('node:fs');
const path = require('node:path');
const { spawnSync } = require('node:child_process');

const root = path.resolve(__dirname, '..');
const args = [
  'exec', '--yes', '--package=esbuild@0.25.0', '--', 'esbuild',
  'public/app.js',
  '--bundle',
  '--platform=browser',
  '--conditions=browser',
  '--alias:node:fs=./scripts/browser-shims/fs.js',
  '--alias:node:path=./scripts/browser-shims/path.js',
  '--outfile=dist/app.js'
];
const npmCli = process.env.npm_execpath;
const command = npmCli
  ? process.execPath
  : process.platform === 'win32'
    ? (process.env.ComSpec || 'cmd.exe')
    : 'npm';
const commandArgs = npmCli
  ? [npmCli, ...args]
  : process.platform === 'win32'
    ? ['/d', '/s', '/c', `npm ${args.join(' ')}`]
    : args;
const result = spawnSync(command, commandArgs, { cwd: root, stdio: 'inherit' });
if (result.error) throw result.error;
if (result.status !== 0) process.exit(result.status || 1);

const outputDirectory = path.join(root, 'dist');
fs.mkdirSync(outputDirectory, { recursive: true });
for (const file of ['index.html', 'styles.css', 'favicon.svg']) {
  fs.copyFileSync(path.join(root, 'public', file), path.join(outputDirectory, file));
}
