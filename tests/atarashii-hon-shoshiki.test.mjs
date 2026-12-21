/* atarashii-hon-shoshiki.test.mjs - NEW-FMT-EN (2026-12-21)
 *
 * Bug: in a NEW book (no file opened) XLSX.SSF is not loaded, so fmtForDisplay fell to applyNumFmt,
 *      which does not know #,##0"円" -> the screen (and the copied text) showed 1234.4.
 *      Excel shows 1,234円 (COM measured seat#63, sadame_exally_kieru2b2x_b1H_shiken).
 * Fix: numbers with a non-date format use lib/shoshiki.js (same table as TEXT(), 15-digit rounding).
 *      Dates/times stay with applyNumFmt; formats the table cannot draw keep the old path.
 * Expected values are written by hand (not built from our code).
 * Usage: node tests/atarashii-hon-shoshiki.test.mjs [--self-test]
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const Shoshiki = require(path.join(ROOT, 'lib/shoshiki.js'));
const XLSX = require(path.join(ROOT, 'lib/xlsx.full.min.js'));
const 本 = fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8');

function 切る(src, 名) {
  const i = src.indexOf('function ' + 名 + '(');
  if (i < 0) throw new Error(名 + ' not found in book.html');
  let 深 = 0;
  const j = src.indexOf('{', i);
  for (let k = j; k < src.length; k++) {
    if (src[k] === '{') 深++;
    else if (src[k] === '}') { 深--; if (!深) return src.slice(i, k + 1); }
  }
  throw new Error('cannot cut ' + 名);
}

function 組む(src) {
  const body = ['_十五桁', 'fmtForDisplay', 'applyNumFmt', 'forDisplay', 'excelGeneral', 'parseDate', 'parseDateStr', 'parseTime', '_平らな十進']
    .map((n) => 切る(src, n)).join('\n');
  return new Function('XLSX', 'BookOpen', 'Shoshiki', body + '\nvar GEN_枠 = 11; return fmtForDisplay;');
}

/* [label, raw, fmt, want] new book: BookOpen.isOpened() false, no XLSX */
const 新しい本 = [
  ['N1 1234.4 #,##0"円" (Excel COM 1,234円)', 1234.4, '#,##0"円"', '1,234円'],
  ['N2 string "1234.4" same', '1234.4', '#,##0"円"', '1,234円'],
  ['N3 15-digit round 34779.49999999999', 34779.49999999999, '#,##0"円"', '34,780円'],
  ['N4 negative', -1234.4, '#,##0"円"', '-1,234円'],
  ['N5 1234.5 rounds half up', 1234.5, '#,##0"円"', '1,235円'],
  ['N6 0.00"時間"', 8.25, '0.00"時間"', '8.25時間'],
  ['N7 "¥"#,##0', 1234.4, '"¥"#,##0', '¥1,234'],
  ['N8 known #,##0 unchanged (applyNumFmt)', 1234.4, '#,##0', '1,234'],
  ['N9 text cell stays text', 'abc', '#,##0"円"', 'abc'],
  ['N10 date fmt on 500 stays old path', 500, 'm/d', '500'],
  ['N11 date string m/d (applyNumFmt)', '2026/4/18', 'm/d', '4/18'],
  ['N12 fraction fmt (table cannot) old path', 1.5, '# ?/?', '1.5'],
  ['N13 no fmt General', 1234.4, '', '1234.4'],
];
/* opened book keeps the SSF path */
const 開いた本 = [
  ['O1 opened 1234.4 #,##0"円"', 1234.4, '#,##0"円"', '1,234円'],
];

function 走る(src) {
  const 作る = 組む(src);
  const 新 = 作る(undefined, { isOpened: () => false, withWeekday: (f) => f }, Shoshiki);
  const 開 = 作る(XLSX, { isOpened: () => true, withWeekday: (f) => f }, Shoshiki);
  const 違い = [];
  for (const [名, raw, fmt, want] of 新しい本) {
    const got = String(新(raw, fmt, 11));
    if (got !== want) 違い.push(名 + ' want "' + want + '" got "' + got + '"');
  }
  for (const [名, raw, fmt, want] of 開いた本) {
    const got = String(開(raw, fmt, 11));
    if (got !== want) 違い.push(名 + ' want "' + want + '" got "' + got + '"');
  }
  return 違い;
}

if (process.argv.includes('--self-test')) {
  /* b1: remove the fallback -> N1..N7 must go red */
  const 印 = '&& !Shoshiki.日付の書式か(fmt)) {';
  if (本.split(印).length !== 2) { console.log('self-test: marker count != 1'); process.exit(1); }
  const 壊1 = 本.replace(印, '&& false) {');
  const r1 = 走る(壊1);
  /* b2: drop the date guard -> N10 must go red */
  const 壊2 = 本.replace(印, ') {');
  const r2 = 走る(壊2);
  const ok1 = r1.length >= 7 && r1.some((s) => s.startsWith('N1 '));
  const ok2 = r2.some((s) => s.startsWith('N10 '));
  console.log('  self b1 (no fallback) red: ' + ok1 + ' (' + r1.length + ')');
  console.log('  self b2 (no date guard) red: ' + ok2 + ' (' + r2.length + ')');
  process.exit(ok1 && ok2 ? 0 : 1);
}

const 違い = 走る(本);
const 全 = 新しい本.length + 開いた本.length;
if (違い.length) {
  console.log('  FAIL ' + 違い.length + '/' + 全);
  for (const s of 違い) console.log('   - ' + s);
  process.exit(1);
}
console.log('  ' + 全 + '/' + 全 + ' passed (new book #,##0"円" = 1,234円)');
