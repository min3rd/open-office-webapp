import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const esbuild = path.join(root, 'node_modules', 'esbuild', 'bin', 'esbuild');
const tmp = path.join(root, '.tmp');
fs.mkdirSync(tmp, { recursive: true });

// 1) Verify that every documented public export resolves from dist/index.js.
const entry = path.join(tmp, 'entry-check.mjs');
const entryBundle = path.join(tmp, 'entry-check.bundle.mjs');
fs.writeFileSync(entry, `
import {
  officeEngine,
  parseDocx,
  saveDocx,
  parseXlsx,
  saveXlsx,
  parseCsv,
  evaluateFormula,
  isOfficeFileName,
  buildOfficeOpenUrl,
  OfficeWebappComponent,
  bootstrapOfficeWebapp,
  provideOfficeWebapp,
  OfficeI18nService,
  TranslatePipe,
  OFFICE_VI_DICTIONARY,
  OFFICE_EN_DICTIONARY,
  OfficeStorageService,
  OfficeDraftService,
  OFFICE_API_BASE_URL,
  OFFICE_STORAGE_BASE_URL,
} from '../dist/index.js';

const names = {
  officeEngine, parseDocx, saveDocx, parseXlsx, saveXlsx, parseCsv, evaluateFormula,
  isOfficeFileName, buildOfficeOpenUrl, OfficeWebappComponent, bootstrapOfficeWebapp,
  provideOfficeWebapp, OfficeI18nService, TranslatePipe, OFFICE_VI_DICTIONARY,
  OFFICE_EN_DICTIONARY, OfficeStorageService, OfficeDraftService, OFFICE_API_BASE_URL,
  OFFICE_STORAGE_BASE_URL,
};
const missing = Object.entries(names).filter(([, value]) => value === undefined || value === null).map(([key]) => key);
if (missing.length) {
  console.error('Missing public exports:', missing);
  process.exit(1);
}
if (typeof officeEngine.openOfficeFile !== 'function' || typeof officeEngine.evaluateFormula !== 'function') {
  console.error('officeEngine namespace is incomplete');
  process.exit(1);
}
if (Object.keys(OFFICE_VI_DICTIONARY).length !== Object.keys(OFFICE_EN_DICTIONARY).length || Object.keys(OFFICE_VI_DICTIONARY).length < 1500) {
  console.error('i18n dictionaries are incomplete');
  process.exit(1);
}
console.log('public exports OK:', Object.keys(names).length, 'symbols');
`);

const buildEntry = spawnSync(process.execPath, [
  esbuild, entry, '--bundle', '--platform=node', '--format=esm',
  '--external:@angular/*', '--external:rxjs', '--external:rxjs/*',
  `--outfile=${entryBundle}`,
], { cwd: root, stdio: 'inherit' });
if (buildEntry.status !== 0) process.exit(buildEntry.status ?? 1);

// 2) Execute pure engine/helper checks against the compiled dist output.
const runner = path.join(tmp, 'entry-runner.mjs');
const runnerBundle = path.join(tmp, 'entry-runner.bundle.mjs');
fs.writeFileSync(runner, `
import {
  parseCsv, parseDocx, saveDocx, parseXlsx, saveXlsx, evaluateFormula,
  isOfficeFileName, buildOfficeOpenUrl,
} from '../dist/app/core/office/index.js';
import { OFFICE_VI_DICTIONARY, OFFICE_EN_DICTIONARY } from '../dist/i18n/dictionaries.js';

const sheet = {
  name: 'Sheet1',
  cells: new Map([
    ['A1', { ref: 'A1', row: 1, col: 1, value: '2', type: 'number' }],
    ['A2', { ref: 'A2', row: 2, col: 1, value: '3', type: 'number' }],
  ]),
  maxRow: 2,
  maxCol: 1,
  merges: [],
};
const checks = [];
const result = evaluateFormula(sheet, '=SUM(A1:A2)');
checks.push(['evaluateFormula', result === '5', result]);
const csv = parseCsv(new TextEncoder().encode('a,b\\n1,2\\n'));
checks.push(['parseCsv', csv.sheets[0].cells.get('B2')?.value === '2', String(csv.sheets[0].cells.get('B2')?.value)]);
checks.push(['isOfficeFileName', isOfficeFileName('report.DOCX') && !isOfficeFileName('image.png'), '']);
checks.push(['dictionary parity', Object.keys(OFFICE_VI_DICTIONARY).length === Object.keys(OFFICE_EN_DICTIONARY).length && Object.keys(OFFICE_VI_DICTIONARY).length > 1500, String(Object.keys(OFFICE_VI_DICTIONARY).length)]);
checks.push(['exports present', Boolean(parseDocx && saveDocx && parseXlsx && saveXlsx && parseCsv && buildOfficeOpenUrl), '']);
const failed = checks.filter(([, ok]) => !ok);
for (const [name, ok, detail] of checks) console.log((ok ? 'PASS' : 'FAIL') + ' ' + name + (detail ? ' (' + detail + ')' : ''));
process.exit(failed.length ? 1 : 0);
`);

const buildRunner = spawnSync(process.execPath, [
  esbuild, runner, '--bundle', '--platform=node', '--format=esm',
  `--outfile=${runnerBundle}`,
], { cwd: root, stdio: 'inherit' });
if (buildRunner.status !== 0) process.exit(buildRunner.status ?? 1);

const run = spawnSync(process.execPath, [runnerBundle], { cwd: root, stdio: 'inherit' });
process.exit(run.status ?? 0);
