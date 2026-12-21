/* sheet-mei.test.mjs — ★アプリが 作る シート名を 実Excel が 開けるか・同じ名と 見る 組を 全部 同じと 見るか★（NAME-LEGAL A・2026-12-22）
 *
 *  ★真値は 実Excel 16 の COM★＝tests/fixtures/sheet-mei/com-nl4〜9.txt（作り方 mk4〜9.cjs・測り方 com.ps1）
 *    T1 意地悪な 名 73（t1-names.cjs）を アプリが 決めて アプリの 書き手で 本にし、Excel が 開いて 見せた 名（com-t1.txt）と 1字も 違わない
 *       ★名の 決め方を 変えたら 赤★＝mk-t1.cjs → com-t1.ps1 で 測り直す
 *    T2 Excel が 同じ名と 見て 開けなかった 組は 鍵が 同じ・開けた 名は そのまま 残る・開けなかった 名は 替わる
 *
 *  使い方: node tests/sheet-mei.test.mjs ／ --self-test（lib を 1か所ずつ 壊して 全部 赤か）
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createRequire } from 'node:module';
import { 注記を外す } from '../scripts/lib/chuki.mjs';

const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const FX = path.join(ROOT, 'tests/fixtures/sheet-mei');
const M = require(process.env.EXALLY_SHEETMEI_OVERRIDE || path.join(ROOT, 'lib/sheet-mei.js'));
let pass = 0, fail = 0;
const T = (n, fn) => { try { fn(); pass++; console.log('  ok   ' + n); } catch (e) { fail++; console.log('  NG   ' + n + '\n       ' + (e && e.message)); } };
const eq = (a, b, m) => { if (a !== b) throw new Error((m ? m + ': ' : '') + '期待=' + JSON.stringify(b) + ' 実際=' + JSON.stringify(a)); };
const 字 = (s) => s.split(',').map((n) => String.fromCharCode(Number(n))).join('');
const 行たち = (f) => fs.readFileSync(path.join(FX, f), 'utf8').replace(/^\uFEFF/, '').split(/\r?\n/).filter((l) => l.trim()).map((l) => JSON.parse(l));
/* ★組は 作り方の 台本の 字を そのまま 読む★（同じ id aA が mk6 と mk7 に 在る＝ファイルごとに 引く） */
const 表 = (f, 名) => { const m = fs.readFileSync(path.join(FX, f), 'utf8').match(new RegExp('const ' + 名 + '=(\\{.*?\\});', 's')); return m ? (0, eval)('(' + m[1] + ')') : {}; };

const 組 = [], 単 = [];
for (const n of [4, 5, 6, 7, 8, 9]) {
  const P = 表('mk' + n + '.cjs', 'P'), S1 = 表('mk' + n + '.cjs', 'S1');
  for (const o of 行たち('com-nl' + n + '.txt')) {
    const id = o.id.replace(/^[ps]_/, '');
    if (/^s_/.test(o.id)) 単.push({ id: n + ':' + id, 名: S1[id], 開: o.opened, 見: o.last && 字(o.last) });
    else 組.push({ id: n + ':' + id, 二: P[id], 開: o.opened });
  }
}
console.log('\n[sheet-mei] 組 ' + 組.length + '（開けない ' + 組.filter((x) => !x.開).length + '）・1枚 ' + 単.length + '（開けない ' + 単.filter((x) => !x.開).length + '）');

T('★記録と 作り方が 全部 突き合う（数が 減ったら 赤）★', () => {
  eq(組.length, 68, '組'); eq(単.length, 39, '1枚');
  for (const x of 組) if (!x.二) throw new Error('作り方に 無い ' + x.id);
  for (const x of 単) if (typeof x.名 !== 'string') throw new Error('作り方に 無い ' + x.id);
});
T('★T2 Excel が 同じ名と 見た 組は 全部 鍵が 同じ★', () => {
  const 悪 = 組.filter((x) => !x.開 && !M.同じ名か(x.二[0], x.二[1])).map((x) => x.id); eq(悪.join(' '), '');
});
T('★T2 開けた 名は 客の 字の まま（制御字・改行だけ 直す）／開けない 名は 替わる★', () => {
  const 直す = { '8:c1': 'a b', '8:ls': 'a b', '8:del': 'ab' };
  for (const x of 単) {
    if (x.開) eq(M.シート名を作る(x.名, []), 直す[x.id] || (x.id === '8:fwHist' ? 'Ｈｉｓｔｏｒｙ(2)' : x.名), x.id);
    else if (!/・/.test(M.シート名を作る(x.名, []))) throw new Error('開けない 名が 替わっていない ' + x.id);
  }
});
T('★T1 意地悪な 73の 名＝実Excel が 修復なしで 開いて 見せた 名と 同じ★', () => {
  const r = 行たち('com-t1.txt')[0], 見 = r.names.map(字);
  eq(r.opened, true); eq(r.repaired, false);
  const 元 = require(path.join(FX, 't1-names.cjs')), 在る = 見.slice(0, 見.length - 元.length);
  eq(元.length, 73); eq(在る.length, 5);
  const 出 = M.名たちを決める(元, 在る);
  出.forEach((x, i) => { eq(x, 見[在る.length + i], (i + 1) + '番目 ' + JSON.stringify(元[i])); if (x.length > 31) throw new Error('31字を 越えた ' + x); });
  if (在る.length !== 5) throw new Error('渡した 在る名を 書き換えた');
});

const 作る = (名, 在る) => M.シート名を作る(名, 在る || []);
T('長さ 31/32・尾の (n) も 入れて 31・対を 割らない・切った 端の アポも 剥がす', () => {
  eq(作る('a'.repeat(31)), 'a'.repeat(31)); eq(作る('a'.repeat(32)), 'a'.repeat(31));
  eq(作る('a'.repeat(31), ['A'.repeat(31)]), 'a'.repeat(28) + '(2)');
  eq(作る('a'.repeat(30) + '😀'), 'a'.repeat(30));
  eq(作る('a'.repeat(30) + "'bc"), 'a'.repeat(30));
  eq(作る('a'.repeat(27) + "'bcde", ['a'.repeat(27) + "'bcd"]), 'a'.repeat(27) + '(2)');
});
T('端の アポ・空・History・逃がしの 下線・禁じ字', () => {
  eq(作る("'売上'"), '売上'); eq(作る("O'Brien"), "O'Brien");
  for (const x of ["'''", '', '  ', '\u3000', null, undefined, '\u200d']) eq(作る(x), 'シート', JSON.stringify(x));
  eq(作る('HISTORY'), 'HISTORY(2)');
  eq(作る('_x0041_x003A_'), '＿x0041＿x003A_'); eq(作る('_X0041_'), '＿X0041_'); eq(作る('_x00_'), '_x00_');
  eq(作る(':\\/?*[]：＼／？＊［］'), '・'.repeat(14));
});
T('番号は 続きから・同じ 物を 2回 呼んでも 同じ（/g の 位置を 持ち越さない）', () => {
  eq(作る('売上', ['売上', '売上(2)']), '売上(3)');
  for (let i = 0; i < 3; i++) { eq(作る('a/b/c'), 'a・b・c'); eq(作る('_x0041_'), '＿x0041_'); }
});
T('★別の 字は 別の 名の まま（広げ過ぎて 日本語を 混ぜない）★', () => {
  for (const [a, b] of [['ガード', 'カード'], ['パパ', 'ハハ'], ['が', 'ガ'], ['1月', '2月'], ['東京', '京東'], ['ー', '-']]) eq(M.同じ名か(a, b), false, a + '/' + b);
});
T('鍵は 広めに（アクセント・肌の色・タトウィール・外字は 同じと 見る）', () => {
  for (const [a, b] of [['é', 'e'], ['👍', '👍🏻'], ['a', 'a\u0640'], ['a', 'a\uE000'], ['a', 'a\u0378'], ['a', 'a\uFFF9'], ['Æ', 'ae'], ['ẞ', 'SS']]) eq(M.同じ名か(a, b), true, a + '/' + b);
});
/* ★シートの 名が 入る 口を 数える★（12-22・NAME-LEGAL B を 作らない 条件）
     作る口 4＝給料明細・つなげて出す・＋・手順を書く（どれも lib/sheet-mei.js を 通る）／ほかは 始めの Sheet1 と 開いた 本（Excel の 名の まま）。
     ★増えたら 赤★＝新しい 口も 部品を 通し、保存の 入口の 門（紙 sadame_exally_namelegal_b_v6）を 作るか 決め直してから ここを 直す */
const 口の型 = /\bsheets\s*\.\s*(?:push|unshift|splice)\s*\(|(^|[^\w$.])sheets\s*=(?![=>])|\bsheets\s*\[[^\]\n]*\]\s*(?:\.\s*name\s*)?=(?![=>])|(^|[^\w$.])(?:sh|sheet|板|新)\s*\.\s*name\s*=(?![=>])/g;
const 口たち = () => {
  const 出 = [];
  const 物 = ['book.html', ...['lib', 'js'].flatMap((d) => fs.readdirSync(path.join(ROOT, d)).filter((x) => /\.js$/.test(x) && !/\.min\.js$/.test(x)).map((x) => d + '/' + x))];
  for (const f of 物) {
    let t = 注記を外す(fs.readFileSync(path.join(ROOT, f), 'utf8'));
    if (f === 'book.html') t += process.env.EXALLY_SHEETMEI_KUCHI || '';
    /* 前の 1字も 食う 型なので その 分 後ろから 切る（後読みは 古い iPhone で 動かないので 使わない） */
    for (const m of t.matchAll(口の型)) { const 始 = m.index + (m[1] || m[2] || '').length; 出.push(f + ' ' + t.slice(始, 始 + 60).split('\n')[0].replace(/\s+/g, ' ').trim()); }
  }
  return 出;
};
T('★シートの 名が 入る 口は 6つだけ（作る 4・始め 1・開く 1）★', () => {
  const 見 = 口たち(), 頭 = ['sheets = [', 'sheets = res.sheets', 'sheets[0].name = SheetMei.シート名を作る(', 'sheets.push(新)', "sheets.push({name:'Sheet'+番号", 'sheets.push({ name: 名,'];
  /* ★lib の 中だけの 同じ 名の 変数★（画面の シートでは ない・12-22 に 1つずつ 読んだ）＝見逃さず 1つずつ 名指し */
  const 別物 = ['lib/chizu.js sheets = sheets || [];', 'lib/diff-preview.js sheets = o.sheets || [];', 'lib/diff-preview.js sheets.push({',
    "lib/xlsx-edit.js sheets.push({ name: name, rid: rid, part: 'xl/' + target });", 'lib/xlsx-edit.js sheets.push({ name: name, rid: rId, part: 部品 });', 'lib/xlsx-io.js sheets = wb.SheetNames.map(function (name) {'];
  for (const b of 別物) { const i = 見.indexOf(b); if (i < 0) throw new Error('別物の 一覧が 古い ' + b); 見.splice(i, 1); }
  const 余り = 見.filter((x) => !頭.some((h) => x.startsWith('book.html ' + h)));
  if (余り.length || 見.length !== 頭.length) throw new Error('口が ' + 見.length + '（正 ' + 頭.length + '）。新しい 口＝' + JSON.stringify(余り.length ? 余り : 見) + ' ⇒ 部品を 通し、NAME-LEGAL B を 決め直す');
  for (const h of 頭) eq(見.filter((x) => x.startsWith('book.html ' + h)).length, 1, h);
});
console.log('\n  ' + pass + ' ok / ' + fail + ' NG');

if (process.argv.includes('--self-test')) {
  const { spawn } = await import('node:child_process');
  const os = await import('node:os');
  const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-sheetmei-'));
  const orig = fs.readFileSync(path.join(ROOT, 'lib/sheet-mei.js'), 'utf8');
  const 替 = (a, b) => (s) => s.split(a).join(b);
  const BREAKS = [
    ['改行を 空白に しない', 替(".replace(new RegExp(改行の字, 'g'), ' ')", '')],
    ['落とす字を 落とさない', 替("      .replace(new RegExp(落とす字, 'gu'), '')\n", '')],
    ['禁じ字を 替えない', 替(".replace(new RegExp(禁じ字, 'g'), '・')", '')],
    ...['：', '＼', '／', '？', '＊', '［', '］'].map((c) => ['全角 ' + c + ' を 忘れる', (s) => s.replace("：＼／？＊［］]'", "：＼／？＊［］]'".replace(c, ''))]),
    ...[':', '\\\\\\\\', '/', '?', '*', '\\\\[', '\\\\]'].map((c) => ['半角 ' + c + ' を 忘れる', (s) => { const 頭 = "禁じ字 = '["; const i = s.indexOf(頭) + 頭.length; const j = s.indexOf(c, i); return s.slice(0, j) + s.slice(j + c.length); }]),
    ...['Cc', 'Cf', 'Cn', 'Co', 'Cs', 'Emoji_Modifier'].map((k) => ['落とす字から ' + k + ' を 外す', 替('\\\\p{' + k + '}', '')]),
    ['落とす字から タトウィールを 外す', 替('\\\\u0640', '')],
    ['逃がしの 下線を 替えない', 替(".replace(new RegExp(逃がしの下線, 'gi'), '＿')", '')],
    ['逃がしの 大文字 X を 見ない', 替("逃がしの下線, 'gi'", "逃がしの下線, 'g'")],
    ['頭の アポを 残す', 替(".replace(/^'+/, '')", '')],
    ['尾の アポを 残す', 替(".replace(/'+$/, '')", '')],
    ['切った 後の アポを 残す', 替('端のアポを剥がす(切る(元, 上限 - 尾.length))', '切る(元, 上限 - 尾.length)')],
    ['(n) の 分を 引かない', 替('上限 - 尾.length', '上限')],
    ['上限を 32に', 替('上限 = 31', '上限 = 32')],
    ['対を 割る', 替('if (c >= 0xD800 && c <= 0xDBFF) t = t.slice(0, -1);', '')],
    ['空を シートに しない', (s) => s.split("if (空か(元)) 元 = 'シート';").join('').split("if (空か(頭)) 頭 = 'シート';").join('')],
    ['History を 見ない', 替("if (同じ名か(名, 'History')) return true;", '')],
    ['決めた 名を 次に 渡さない', 替('在る.push(名);', '')],
    ['鍵に NFKC を かけない', (s) => s.replace(".normalize('NFKC').normalize('NFD')", ".normalize('NFD')").replace("return t.normalize('NFKC')", "return t.normalize('NFC')")],
    ['鍵で 大小を 見る', 替('t = t.toLowerCase().toUpperCase().toLowerCase();', '')],
    ['鍵で ß を 開かない', 替('t.toLowerCase().toUpperCase().toLowerCase()', 't.toLowerCase()')],
    ['鍵で 濁点も 落とす', 替("(m === '\\u3099' || m === '\\u309A') ? m : ''", "''")],
    ['鍵で アクセントを 残す', 替("(m === '\\u3099' || m === '\\u309A') ? m : ''", 'm')],
    ['鍵の æ', 替(".replace(/æ/g, 'ae')", '')], ['鍵の œ', 替(".replace(/œ/g, 'oe')", '')], ['鍵の þ', 替(".replace(/þ/g, 'th')", '')],
  ];
  let red = 0;
  /* ★8本ずつ 並べて 走らせる★ */
  let 番 = 0;
  const 回す = (中, env = {}) => new Promise((終) => {
    const f = path.join(TMP, 'sheet-mei-' + (番++) + '.js'); fs.writeFileSync(f, 中, 'utf8');
    const p = spawn(process.execPath, [fileURLToPath(import.meta.url)], { env: { ...process.env, EXALLY_SHEETMEI_OVERRIDE: f, ...env } });
    let 出 = ''; p.stdout.on('data', (d) => { 出 += d; }); p.stderr.resume(); p.on('close', (status) => 終({ status, stdout: 出 }));
  });
  const 素 = (await 回す(orig)).status;
  if (素 !== 0) console.log('  ★壊していない 写しが 赤★');
  /* ★口を 足したら 赤か★（画面の 字の 末に 1つ 足した 形で 数える） */
  const 足す口 = ['sheets.push({ name: x });', 'sheets = y;', 'sheets[2].name = z;', 'sheets[3] = w;', 'sheets.splice(1, 0, q);', 'sh.name = r;'];
  const 仕事 = [
    ...BREAKS.map(([name, brk]) => async () => {
      const bad = brk(orig);
      if (bad === orig) return '  ★置換できず★  ' + name;
      const r = await 回す(bad);
      return r.status !== 0 && /\d+ ok \/ [1-9]\d* NG/.test(r.stdout) ? '  赤くなった  ' + name : '  ★素通り★  ' + name + (r.status ? '（読めずに 落ちた）' : '');
    }),
    ...足す口.map((口) => async () => {
      const r = await 回す(orig, { EXALLY_SHEETMEI_KUCHI: '\n' + 口 });
      return r.status !== 0 && /\d+ ok \/ 1 NG/.test(r.stdout) ? '  赤くなった  口を 足す ' + 口 : '  ★素通り★  口を 足す ' + 口;
    }),
  ];
  const 結 = []; let 次 = 0;
  await Promise.all(Array.from({ length: 8 }, async () => { while (次 < 仕事.length) { const n = 次++; 結[n] = await 仕事[n](); } }));
  結.forEach((l) => { console.log(l); if (l.startsWith('  赤くなった')) red++; });
  const 全 = BREAKS.length + 足す口.length;
  try { fs.rmSync(TMP, { recursive: true, force: true }); } catch (e) { /* 消せなくても 数は 済んでいる */ }
  console.log('\n  ' + red + '/' + 全 + ' 通りで 赤くなった');
  process.exit(!fail && 素 === 0 && red === 全 ? 0 : 1);
}
process.exit(fail ? 1 : 0);
