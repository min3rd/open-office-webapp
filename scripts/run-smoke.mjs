import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const esbuild = path.join(root, 'node_modules', 'esbuild', 'bin', 'esbuild');
if (!fs.existsSync(esbuild)) {
  console.error('Missing esbuild. Run npm install first.');
  process.exit(1);
}
const outDir = path.join(root, '.tmp');
fs.mkdirSync(outDir, { recursive: true });
const outFile = path.join(outDir, 'smoke.mjs');

const build = spawnSync(process.execPath, [
  esbuild,
  path.join(root, 'scripts', 'smoke.mts'),
  '--bundle',
  '--platform=node',
  '--format=esm',
  `--outfile=${outFile}`,
], { cwd: root, stdio: 'inherit' });

if (build.status !== 0) process.exit(build.status ?? 1);

const run = spawnSync(process.execPath, [outFile], { cwd: root, stdio: 'inherit' });
process.exit(run.status ?? 1);
