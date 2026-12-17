import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const dist = path.join(root, 'dist');

function runNode(script, args = []) {
  const result = spawnSync(process.execPath, [script, ...args], { cwd: root, stdio: 'inherit' });
  if (result.status !== 0) process.exit(result.status ?? 1);
}

// 1) Regenerate TS i18n dictionaries from the JSON sources.
runNode(path.join(root, 'scripts', 'generate-i18n.mjs'));

// 2) Clean dist and compile the Angular library (partial compilation + d.ts).
fs.rmSync(dist, { recursive: true, force: true });
const ngc = path.join(root, 'node_modules', '@angular', 'compiler-cli', 'bundles', 'src', 'bin', 'ngc.js');
if (!fs.existsSync(ngc)) {
  console.error(`Missing Angular compiler: ${ngc}. Run npm install first.`);
  process.exit(1);
}
runNode(ngc, ['-p', 'tsconfig.lib.json']);

// 3) Copy static assets into dist.
function copyDir(from, to) {
  fs.mkdirSync(to, { recursive: true });
  for (const entry of fs.readdirSync(from, { withFileTypes: true })) {
    const src = path.join(from, entry.name);
    const dest = path.join(to, entry.name);
    if (entry.isDirectory()) copyDir(src, dest);
    else fs.copyFileSync(src, dest);
  }
}

fs.mkdirSync(path.join(dist, 'styles'), { recursive: true });
fs.copyFileSync(path.join(root, 'src', 'styles.css'), path.join(dist, 'styles', 'open-office-webapp.css'));
fs.mkdirSync(path.join(dist, 'i18n'), { recursive: true });
for (const lang of ['vi', 'en']) {
  fs.copyFileSync(path.join(root, 'src', 'i18n', `${lang}.json`), path.join(dist, 'i18n', `${lang}.json`));
}
copyDir(path.join(root, 'assets', 'word-calibration'), path.join(dist, 'word-calibration'));

// 4) Basic sanity check.
const required = [
  'index.js',
  'index.d.ts',
  'public-api.js',
  'public-api.d.ts',
  'app/core/office/index.js',
  'app/core/office/index.d.ts',
  'app/core/office/office-calc.worker.js',
  'styles/open-office-webapp.css',
  'i18n/vi.json',
  'i18n/en.json',
];
const missing = required.filter((file) => !fs.existsSync(path.join(dist, file)));
if (missing.length) {
  console.error('Build output is missing files:', missing);
  process.exit(1);
}
console.log('Build OK:', required.length, 'expected artifacts present in dist/');
