import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const i18nDir = path.join(root, 'src', 'i18n');

function readDictionary(lang) {
  const file = path.join(i18nDir, `${lang}.json`);
  const data = JSON.parse(fs.readFileSync(file, 'utf8'));
  if (!data || typeof data !== 'object' || Array.isArray(data)) {
    throw new Error(`Invalid i18n dictionary: ${file}`);
  }
  return data;
}

const vi = readDictionary('vi');
const en = readDictionary('en');

const out = [
  '// Generated from src/i18n/vi.json and src/i18n/en.json. Do not edit by hand.',
  '// Run `npm run generate:i18n` to regenerate.',
  '',
  `export const OFFICE_VI_DICTIONARY: Readonly<Record<string, string>> = ${JSON.stringify(vi, null, 2)};`,
  '',
  `export const OFFICE_EN_DICTIONARY: Readonly<Record<string, string>> = ${JSON.stringify(en, null, 2)};`,
  '',
].join('\n');

fs.writeFileSync(path.join(i18nDir, 'dictionaries.ts'), out, 'utf8');

const viKeys = Object.keys(vi);
const enKeys = Object.keys(en);
const missingInEn = viKeys.filter((key) => !(key in en));
const missingInVi = enKeys.filter((key) => !(key in vi));
console.log(JSON.stringify({
  vi: viKeys.length,
  en: enKeys.length,
  missingInEn: missingInEn.length,
  missingInVi: missingInVi.length,
}, null, 2));
if (missingInEn.length || missingInVi.length) {
  console.warn('i18n key parity mismatch', { missingInEn: missingInEn.slice(0, 20), missingInVi: missingInVi.slice(0, 20) });
}
