/* recipe-ui.test.mjs — ★8-③ 覚えた手順（レシピ）を 画面で 実際に押す★
 *
 *  ★指示役の指示（2026-08-27）★
 *    ・押す前「AIを使います」／押した後「AIを ◯回 使いました」
 *    ・★「前と同じ事」を AIを呼ぶ前に 機械が当てる★（当てられなければ 普通に呼ぶ・★黙って外さない★）
 *    ・★実行に上限を置かない★
 *  ★部品が緑＝画面で使える ではない★ので、ここでは ★本物の book.html の字を そのまま動かす★。
 *
 *  使い方: node tests/recipe-ui.test.mjs [--self-test]
 */
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { createRequire } from 'node:module';
import { 注記を外す } from '../scripts/lib/chuki.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(__dirname, '..');
const SELF = process.argv.includes('--self-test');
const OVERRIDE = process.env.EXALLY_RECIPEUI_OVERRIDE ? JSON.parse(process.env.EXALLY_RECIPEUI_OVERRIDE) : {};
const 読む = (rel) => fs.readFileSync(OVERRIDE[rel] || path.join(ROOT, rel), 'utf8');
const require_ = createRequire(pathToFileURL(path.join(ROOT, 'package.json')));
const Recipe = require_(OVERRIDE['lib/recipe.js'] || path.join(ROOT, 'lib/recipe.js'));
const DiffPreview = require_(path.join(ROOT, 'lib/diff-preview.js'));
const Kikan = require_(path.join(ROOT, 'lib/kikan.js'));
const SheetMei = require_(path.join(ROOT, 'lib/sheet-mei.js'));

let pass = 0, fail = 0;
const T = (n, fn) => { try { fn(); pass++; console.log('  ok   ' + n); } catch (e) { fail++; console.log('  NG   ' + n + '\n       ' + (e && e.message)); } };
const ok = (c, m) => { if (!c) throw new Error(m || 'expected truthy'); };
const eq = (a, b, m) => { if (a !== b) throw new Error((m ? m + ': ' : '') + '期待=' + JSON.stringify(b) + ' 実際=' + JSON.stringify(a)); };

const book = 読む('book.html');

console.log('');
console.log('[recipe-ui] ★覚えた手順を 画面で 押す（AIは 1回も 呼ばない）★');

/* ── 本物の画面から そのまま切り出す（写し取らない＝写した瞬間に 古くなる）── */
const 切る = (頭, 尻, なに) => {
  const i = book.indexOf(頭), j = book.indexOf(尻, i + 1);
  if (i < 0 || j < 0) throw new Error('★' + なに + ' が 画面に 見つかりません★');
  return book.slice(i, j);
};
const レシピの所 = () => 切る('var _覚えた手順 = [];', 'function 診断を始める(){', 'レシピの所');
/* ★見せる字は 描く側と 同じ関数で作る★ので、その関数も 本物から 切り出して 載せる
   （写し取らない＝写した瞬間に 古くなる）。XLSX が無い機械でも 動く道（applyNumFmt）に落ちる。 */
/* ★2026-09-11 … `forDisplay(v)` に 枠が 増えて `forDisplay(v, 枠)` に なりました★
   ⇒★頭の 字を 決め打ちで 探すと 空振りします★（今日 3回 踏んだ） */
const 字にする所 = () => 切る('function forDisplay(v, 枠) {', 'function _debounce(', '字にする所');
const 窓の字 = () => 切る('<div id="rcOverlay"', '<!-- ★6 履歴', '見せる窓');

let JSDOM;
try { ({ JSDOM } = await import('jsdom')); }
catch { console.log('★jsdomが入っていません。この検証は飛ばせません（SKIPを緑と呼ばない）'); process.exit(1); }

const 店の状態 = Object.freeze({ ok: 'ok', 切れた: '切れた', ログインなし: 'ログインなし', 表なし: '表なし', ログイン切れ: 'ログイン切れ', 読めない: '読めない' });
/** ★本物の画面の字を そのまま動かす★（周りだけ こちらで用意する） */
function 台(opt) {
  opt = opt || {};
  const dom = new JSDOM('<!doctype html><html><body>' + 窓の字()
    + '<div id="ai-response-area"></div><div id="popup-response-area"></div></body></html>',
    { pretendToBeVisual: true });
  const w = dom.window;
  const 記録 = { 書いた: [], 知らせ: [], 履歴: [], 言った: [], 計算に足した: [], 揃えた時の名: [] };
  const 台本 = {
    document: w.document,
    sheets: opt.sheets || [],
    activeSheet: 0,
    Recipe: Recipe,
    DiffPreview: DiffPreview,
    RecipeStore: opt.店 === null ? undefined : (opt.店 || { 状態: 店の状態, 覚える: () => Promise.resolve(true), 覚えた物: () => Promise.resolve({ レシピたち: [], 状態: 'ok', 倉庫: true }) }),
    Auth: opt.Auth,
    console: { warn: () => {}, log: console.log },
    setCell: (r, c, v) => 記録.書いた.push({ r, c, v }),
    render: () => {},
    switchSheet: (i) => { 記録.移った = i; },
    rebuildSheetTabs: () => { 記録.タブを作り直した = true; },
    addSheetToEngine: (n) => 記録.計算に足した.push(n),
    板を揃える: () => { 記録.揃えた = (記録.揃えた || 0) + 1; 記録.揃えた時の名.push((opt.sheets || []).map((s) => s.name)); },   // ★計算側の板と 画面の板を 揃える（件B'・2026-11-13）＝呼ばれた時に 画面に在った 板の名を 残す
    loadSheetIntoEngine: () => {},
    Kikan: Kikan,
    SheetMei: opt.名の部品なし ? undefined : SheetMei,   // ★NAME-LEGAL A★
    notify: (h) => 記録.知らせ.push(String(h)),
    showToast: (h) => 記録.知らせ.push(String(h)),
    履歴に残す: (種類, 見出し, 中身, f, credit) => 記録.履歴.push({ 種類, 見出し, credit }),
    addAIChatMsg: (t, x) => 記録.言った.push({ どこ: 'panel', 字: String(x) }),
    _addPopupMsg: (t, x) => 記録.言った.push({ どこ: 'popup', 字: String(x) }),
    _aiFetch: opt.aiFetch || (() => Promise.resolve({ ok: false, 言葉: 'この検査では AIを 呼びません' })),
  };
  const 名 = Object.keys(台本);
  const f = new w.Function(...名, 字にする所() + ';' + レシピの所()
    + ';return {先に手順で当てる:先に手順で当てる,手順を書く:手順を書く,手順をやめる:手順をやめる,'
    + '覚えた:function(a){_覚えた手順=a;},いまの表の要約:いまの表の要約,'
    + '使えるシート名:使えるシート名,きれいな値:_きれいな値,'
    + '状態:function(x){ if(x!==undefined) _手順の状態=x; return _手順の状態; },手順:function(){ return _覚えた手順; },'
    + '読む:覚えた手順を読む,期限:function(ms){ _手順の期限ミリ=ms; },この頁:function(x){ _この頁で覚えた.push(x); },'
    + '送る:function(){ _送り番号++; },釦の箱:_釦の箱を出す,やり方を覚える:やり方を覚える};');
  const api = f(...名.map((k) => 台本[k]));
  /* ★既定は「読めた」★（当てる試験は 読めた後の 話）。読めない時の 試験は opt.状態 で 変える */
  api.状態(opt.状態 === undefined ? 店の状態.ok : opt.状態);
  return { api, 記録, w };
}

const 表 = (行数) => {
  const data = { '0,0': { v: '日付' }, '0,1': { v: '金額' } };
  for (let r = 1; r <= 行数; r++) { data[r + ',0'] = { v: '8/' + r }; data[r + ',1'] = { v: 100 * r }; }
  return [{ name: '売上', data: data }];
};
const レシピ = (頼み, 表たち) => Recipe.レシピを作る(頼み, 頼み, Recipe.要約を作る(表たち[0]),
  [{ 種類: '式の列を足す', 見出し: '税込', 式: '=B{行}*1.1' }]);

/* ══ ①AIを呼ぶ前に 機械が当てる ══ */
T('★覚えた物が 1つも無ければ 当てない（黙って何も言わない）★', () => {
  const { api, 記録 } = 台({ sheets: 表(5) });
  eq(api.先に手順で当てる('税込を足して'), false);
  eq(記録.言った.length, 0, '★覚えていないのに 客に 言い訳している★');
});
T('★前と同じ事なら AIを1回も呼ばずに 当てる★', () => {
  const t = 表(5);
  const { api, 記録, w } = 台({ sheets: t });
  api.覚えた([レシピ('税込を足して', t)]);
  eq(api.先に手順で当てる('税込を足して'), true, '★当てていない（AIに行ってしまう）★');
  eq(記録.書いた.length, 0, '★見せる前に 書き換えている（勝手に直している）★');
  eq(w.document.getElementById('rcOverlay').style.display, 'flex', '★見せていない★');
  ok(記録.言った.some((x) => x.字.indexOf('AIは使いません') > 0), '★0円だと 言っていない★');
});
T('★実行に上限を置かない（500行でも 全部・見せる数と 直す数が 同じ）★', () => {
  const t = 表(500);
  const { api, 記録, w } = 台({ sheets: t });
  api.覚えた([レシピ('税込を足して', t)]);
  api.先に手順で当てる('税込を足して');
  const 字 = w.document.getElementById('rcGo').textContent;
  eq(字, 'この 501か所を 直す', '★上限で 切っている（見出し1＋500行）★');
  /* ★見せた数と 直した数が 同じか★＝見せる所だけ直しても、書く所で 切っていたら 嘘になる。
     ★実際に 切ってみたら 素通りした（2026-08-27）★＝小さい表でしか 押していなかった。 */
  api.手順を書く();
  eq(記録.書いた.length, 501, '★見せた数だけ 直していない（書く所で 切っている）★');
  eq(記録.書いた[500].v, '=B501*1.1', '★最後の行に 当たっていない★');
});
T('★押して はじめて 直る／AIを 0回 と 言う★', () => {
  const t = 表(5);
  const { api, 記録 } = 台({ sheets: t });
  api.覚えた([レシピ('税込を足して', t)]);
  api.先に手順で当てる('税込を足して');
  api.手順を書く();
  eq(記録.書いた.length, 6, '★全行に 当たっていない★');
  eq(記録.書いた[1].v, '=B2*1.1', '★行の番号に なっていない★');
  ok(記録.知らせ.some((x) => x.indexOf('AIを 0回 使いました') > 0), '★0回だと 言っていない★');
  eq(記録.履歴[0].credit, 0, '★履歴に AIを使った事にしている★');
});
T('★やめたら 1セルも 書かない★', () => {
  const t = 表(5);
  const { api, 記録, w } = 台({ sheets: t });
  api.覚えた([レシピ('税込を足して', t)]);
  api.先に手順で当てる('税込を足して');
  api.手順をやめる();
  api.手順を書く();
  eq(記録.書いた.length, 0, '★やめたのに 書いている★');
  eq(w.document.getElementById('rcOverlay').style.display, 'none', '★窓が 開いたまま★');
});

/* ══ ②当てられない時は 黙って外さない ══ */
T('★同じ形でも 違う頼みなら 当てない（理由を言ってから AIへ）★', () => {
  const t = 表(5);
  const { api, 記録 } = 台({ sheets: t });
  api.覚えた([レシピ('税込を足して', t)]);
  eq(api.先に手順で当てる('平均を出して'), false);
  ok(記録.言った.some((x) => x.字.indexOf('前と違う頼みです') > 0), '★なぜ使わなかったかを 言っていない★');
  ok(記録.言った.some((x) => x.字.indexOf('AIに聞きます') > 0), '★このあと どうなるかを 言っていない★');
});
/* ══ ★12-17 MULTISORT v5★ 止めた手順は 当てない・覚えない ══ */
const 並べ二つ = [{ 種類: '並べ替え', 列: 'A', 向き: '昇順' }, { 種類: '並べ替え', 列: 'B', 向き: '降順' }];
T('★v5 止めた レシピは 1セルも 当てずに 訳を言って AIへ★', () => {
  const t = 表(5);
  const { api, 記録, w } = 台({ sheets: t });
  api.覚えた([Recipe.レシピを作る('並べて', '並べて', Recipe.要約を作る(t[0]), 並べ二つ)]);
  eq(api.先に手順で当てる('並べて'), false, '★止めた手順で 当てた★');
  eq(記録.書いた.length, 0, '★書いている★');
  ok(w.document.getElementById('rcOverlay').style.display !== 'flex', '★止めたのに 見せる窓を 開いた★');
  ok(記録.言った.some((x) => x.字.indexOf('の所で') > 0 && x.字.indexOf('並べ替え') > 0), '★どこで 止めたかを 言っていない★');
  ok(記録.言った.some((x) => x.字.indexOf('AIに聞きます') > 0), '★このあと どうなるかを 言っていない★');
  ok(!記録.言った.some((x) => x.字.indexOf('変わる所が ありませんでした') > 0), '★止めた訳でなく「変わる所が無い」と 言った★');
});
const TV = async (n, fn) => { try { await fn(); pass++; console.log('  ok   ' + n); } catch (e) { fail++; console.log('  NG   ' + n + '\n       ' + (e && e.message)); } };
await TV('★v5 当てられない手順は 覚えない（AIで 覚える）★', async () => {
  const t = 表(5);
  let 入れた = 0;
  const 店 = { 状態: 店の状態, 覚える: () => { 入れた++; return Promise.resolve(true); }, 覚えた物: () => Promise.resolve({ レシピたち: [], 状態: 'ok', 倉庫: true }) };
  const { api, 記録 } = 台({ sheets: t, 店, aiFetch: () => Promise.resolve({ ok: true, 言葉: JSON.stringify({ 手順: 並べ二つ }) }) });
  await api.やり方を覚える('並べて', 'ai-response-area');
  eq(api.手順().length, 0, '★止まる手順を 覚えた★');
  eq(入れた, 0, '★止まる手順を 倉庫に 入れた★');
  ok(記録.言った.some((x) => x.字.indexOf('覚えられませんでした') >= 0 && x.字.indexOf('の所で') > 0), '★覚えなかった訳を 言っていない★');
});
T('★v5 マクロの手順も 覚える前に 当ててみる（止まれば 覚えない）★', () => {
  const b = 注記を外す(book, { html: true });
  const i = b.indexOf('async function マクロの手順を覚える(');
  const 体 = b.slice(i, b.indexOf('\nfunction ', i + 10));
  const 試 = 体.indexOf('if(試し && 試し.止めた)'), 入 = 体.indexOf('_覚えた手順.push(');
  ok(試 > 0 && 入 > 0 && 試 < 入, '★止まる マクロの手順を 覚えてから 止める（先に 覚えている）★');
});
T('★列の名前が変わったら 当てない（違う表に 当てない）★', () => {
  const t = 表(5);
  const 覚 = レシピ('税込を足して', t);
  const 別 = 表(5); 別[0].data['0,1'] = { v: '売上高' };
  const { api, 記録 } = 台({ sheets: 別 });
  api.覚えた([覚]);
  eq(api.先に手順で当てる('税込を足して'), false);
  ok(記録.言った.some((x) => x.字.indexOf('覚えた表と違います') > 0), '★理由を 言っていない★');
});
T('★スマホの窓でも 同じ言葉が 出る（口が違っても 中身は1本）★', () => {
  const t = 表(5);
  const { api, 記録 } = 台({ sheets: t });
  api.覚えた([レシピ('税込を足して', t)]);
  const 口 = { 足す: (ty, x) => 記録.言った.push({ どこ: 'popup', 字: String(x) }) };
  api.先に手順で当てる('平均を出して', 口);
  ok(記録.言った.length > 0, '★何も 言っていない★');
  ok(記録.言った.every((x) => x.どこ === 'popup'), '★スマホで押したのに パネルへ出している★');
});

/* ══ ★切り出す（1人分×何月分）を 画面で 押す★ ══════════════
   ★司さんの言葉（2026-08-27）★「1人分と 何月分って 分けて表示もさせれるん？」 */
const 給料表 = (人たち, 始まりの通し番号, 日数) => {
  const d = { '0,0': { v: 'ZERO代行　給料表' }, '1,0': { v: '日付' } };
  人たち.forEach((n, i) => { d['1,' + (i + 1)] = { v: n }; });
  for (let r = 0; r < 日数; r++) {
    /* ★画面と同じ形★＝式のセルは v が空で 計算した値は d（字） */
    d[(r + 2) + ',0'] = { v: '', f: '=A' + r, d: String(始まりの通し番号 + r), numFmt: 'm/d;@' };
    人たち.forEach((n, i) => { d[(r + 2) + ',' + (i + 1)] = { v: '', f: '=X', d: String((i + 1) * 100 + r) }; });
  }
  return [{ name: '給料表', data: d }];
};
const 切り出しレシピ = (t, 頼み) => Recipe.レシピを作る(頼み, 頼み, Recipe.要約を作る(t[0]),
  [{ 種類: '切り出す', 人: '見本一四', 月: '2026-01', 始まりの日: 1 }]);

T('★1人分×1月分を 出す（AIを 1回も 呼ばない）★', () => {
  const t = 給料表(['見本一四', '架空二'], 46023, 60);
  const { api, 記録, w } = 台({ sheets: t });
  api.覚えた([切り出しレシピ(t, '見本一四の1月分を出して')]);
  eq(api.先に手順で当てる('見本一四の1月分を出して'), true, '★当てていない（AIに行ってしまう）★');
  eq(記録.書いた.length, 0, '★見せる前に 書いている★');
  eq(w.document.getElementById('rcOverlay').style.display, 'flex', '★見せていない★');
  eq(w.document.getElementById('rcGo').textContent, '新しいシートに 31行 出す', '★出す数が 違う★');
  ok(w.document.getElementById('rcList').textContent.indexOf('見本一四 1月分') > 0, '★シートの名前を 見せていない★');
});
T('★押すと 新しいシートが 出来る（元の表は 触らない）★', () => {
  const t = 給料表(['見本一四'], 46023, 60);
  const 元 = JSON.stringify(t[0].data);
  const { api, 記録 } = 台({ sheets: t });
  api.覚えた([切り出しレシピ(t, '見本一四の1月分を出して')]);
  api.先に手順で当てる('見本一四の1月分を出して');
  api.手順を書く();
  eq(t.length, 2, '★シートが 増えていない★');
  eq(t[1].name, '見本一四 1月分');
  eq(Object.keys(t[1].data).length, 64, '★31行×2列＋見出し で 64セル★');
  eq(JSON.stringify(t[0].data), 元, '★元の表が 書き換わった★');
  eq(記録.書いた.length, 0, '★元のシートに 書き込んでいる★');
  ok(記録.タブを作り直した, '★タブを 作り直していない（見えない）★');
  /* ★件B'（2026-11-13）から 計算側へは addSheetToEngine でなく 板を揃える（画面の板を 名で 揃える）で 入れる★ */
  ok(記録.揃えた時の名.some((名たち) => 名たち.indexOf('見本一四 1月分') >= 0), '★計算する側に 入れていない（新しいシートを 足した後に 板を揃える を 呼んでいない＝式が 動かない）★');
  ok(記録.知らせ.some((x) => x.indexOf('AIを 0回 使いました') > 0), '★0回だと 言っていない★');
  eq(記録.履歴[0].credit, 0, '★履歴に AIを使った事にしている★');
});
T('★2回目も AIを 0回（同じ頼み・同じ形）★', () => {
  const t = 給料表(['見本一四'], 46023, 60);
  const { api, 記録 } = 台({ sheets: t });
  api.覚えた([切り出しレシピ(t, '見本一四の1月分を出して')]);
  for (let i = 0; i < 2; i++) {
    eq(api.先に手順で当てる('見本一四の1月分を出して'), true, '★' + (i + 1) + '回目に 外れた★');
    api.手順を書く();
  }
  eq(t.length, 3, '★2回目が 出ていない★');
  eq(t[2].name, '見本一四 1月分(2)', '★同じ名前の シートを 2枚 作った★');
  eq(記録.履歴.filter((x) => x.credit > 0).length, 0, '★AIを使った事に なっている★');
});
T('★居ない人の時は 理由を言って AIへ（黙って 外さない）★', () => {
  const t = 給料表(['見本一四'], 46023, 60);
  const { api, 記録 } = 台({ sheets: t });
  const レ = Recipe.レシピを作る('居ない人の1月分', '居ない人の1月分', Recipe.要約を作る(t[0]),
    [{ 種類: '切り出す', 人: '居ない人', 月: '2026-01', 始まりの日: 1 }]);
  api.覚えた([レ]);
  eq(api.先に手順で当てる('居ない人の1月分'), false);
  ok(記録.言った.some((x) => x.字.indexOf('見つかりません') > 0), '★理由を 言っていない★');
  ok(記録.言った.some((x) => x.字.indexOf('AIに聞きます') > 0), '★このあと どうなるかを 言っていない★');
});
T('★スマホの窓でも 同じ道を通る（口が違っても 中身は1本）★', () => {
  const t = 給料表(['見本一四'], 46023, 60);
  const { api, 記録, w } = 台({ sheets: t });
  api.覚えた([切り出しレシピ(t, '見本一四の1月分を出して')]);
  const 口 = { 足す: (ty, x) => 記録.言った.push({ どこ: 'popup', 字: String(x) }) };
  eq(api.先に手順で当てる('見本一四の1月分を出して', 口), true, '★スマホで 当たらない★');
  ok(記録.言った.length > 0 && 記録.言った.every((x) => x.どこ === 'popup'), '★パネルへ出している★');
  eq(w.document.getElementById('rcOverlay').style.display, 'flex', '★スマホで 窓が 出ない★');
  api.手順を書く();
  eq(t.length, 2, '★スマホで 出せていない★');
});
T('★同じ名前のシートを 2枚 作らない★', () => {
  const t = 給料表(['見本一四'], 46023, 60);
  const { api } = 台({ sheets: t });
  eq(api.使えるシート名('給料表'), '給料表(2)');
  eq(api.使えるシート名('新しい名前'), '新しい名前');
});
T('★下見で 見せた 名 ＝ 出来る 名（在る名と 重なる 時も）★', () => {
  const t = 給料表(['見本一四'], 46023, 60);
  t.push({ name: '見本一四 1月分', data: {} });
  const { api, w } = 台({ sheets: t });
  api.覚えた([切り出しレシピ(t, '見本一四の1月分を出して')]);
  api.先に手順で当てる('見本一四の1月分を出して');
  ok(w.document.getElementById('rcList').textContent.indexOf('「見本一四 1月分(2)」') >= 0, '★下見の 名が 出来る 名と 違う★ ' + w.document.getElementById('rcList').textContent);
  api.手順を書く();
  eq(t[2].name, '見本一四 1月分(2)');
});
T('★下見の 後に シートが 変わったら 何も 書かずに 知らせる★', () => {
  const t = 給料表(['見本一四'], 46023, 60);
  const { api, 記録 } = 台({ sheets: t });
  api.覚えた([切り出しレシピ(t, '見本一四の1月分を出して')]);
  api.先に手順で当てる('見本一四の1月分を出して');
  t.push({ name: '見本一四 1月分', data: {} });
  api.手順を書く();
  eq(t.length, 2, '★シートを 足した★');
  eq(記録.書いた.length, 0, '★書いた★');
  ok(記録.知らせ.some((x) => x.indexOf('シートが 変わった') >= 0), '★知らせていない★');
});
T('★名の部品が 読めない 時は 下見も 出さず 1セルも 書かずに 知らせる★', () => {
  const t = 表(5);
  const { api, 記録, w } = 台({ sheets: t, 名の部品なし: true });
  api.覚えた([レシピ('税込を足して', t)]);
  api.先に手順で当てる('税込を足して');
  ok(w.document.getElementById('rcOverlay').style.display !== 'flex', '★下見を 出した★');
  api.手順を書く();
  eq(記録.書いた.length, 0, '★書いた★');
  ok(記録.知らせ.some((x) => x.indexOf('部品が 読めません') >= 0), '★知らせていない★');
});
T('★日付は 通し番号のまま 見せない（1/1 と 見せる）★', () => {
  const { api } = 台({ sheets: 給料表(['見本一四'], 46023, 60) });
  eq(api.きれいな値({ v: 46023, numFmt: 'm/d;@' }), '1/1', '★通し番号のまま 見せている★');
  eq(api.きれいな値({ v: 46023 }), '46023', '★書式が日付でないのに 日付にしている★');
  eq(api.きれいな値({ v: 1234 }), '1234', '★金額を 日付に化けさせている★');
  eq(api.きれいな値({ v: '', d: '9,775' }), '9,775');
});
T('★小数を そのまま 見せない（描く側と 同じ字にする）★', () => {
  /* ★実際に押して 見つけた（2026-08-28）★＝10662.166666666664 と 出ていた。 */
  const { api } = 台({ sheets: 給料表(['見本一四'], 46023, 60) });
  eq(api.きれいな値({ v: 10662.166666666664, numFmt: '#,##0' }), '10,662', '★小数が そのまま 出ている★');
});

/* ══ ③画面の作り（本物の字を読む） ══ */
T('★聞く口は 1つだけ＝スマホも 同じ1本を通る★', () => {
  const b = 注記を外す(book, { html: true });
  ok(/function _sendToAIMobile\(text\)\{\s*return AIに聞く\(text, _AIの出し口\('popup'\)\);/.test(b),
    '★スマホが 別の道を 通っている（地図・掘る・回数・履歴・レシピが 抜ける）★');
  ok(b.indexOf('async function AIに聞く(text, 口, 選び)') > 0, '★中身が 1本に なっていない★');
  eq((b.match(/await _aiFetch\(\{ message: 送る/g) || []).length, 1, '★AIを呼ぶ所が 2つ在る★');
});
T('★AIを呼ぶ前に 機械が当てる（呼んでから ではない）★', () => {
  const b = 注記を外す(book, { html: true });
  const i = b.indexOf('async function AIに聞く(text, 口, 選び)');
  const 当 = b.indexOf('先に手順で当てる(text, 口, 選び)', i);
  const 呼 = b.indexOf('await _aiFetch(', i);
  ok(当 > 0 && 呼 > 0 && 当 < 呼, '★AIを呼んでから 当てている（お金がかかってから 当てても 遅い）★');
});
T('★押す前は「AIを使います」＝数を書かない★', () => {
  const b = 注記を外す(book, { html: true });
  ok(b.indexOf('この やり方を 覚える（AIを使います）') > 0, '★押す前に 言っていない★');
  ok(b.indexOf('AIを 1回 使います') < 0, '★押す前に 数を 書いている（掘ると 何度も動く）★');
});
T('★開いた時に 覚えた物を 読む（押す時に 待たせない）★', () => {
  const b = 注記を外す(book, { html: true });
  const i = b.indexOf('提案を始める();');
  ok(i > 0 && b.slice(i, i + 300).indexOf('覚えた手順を読む();') > 0, '★開いた時に 読んでいない★');
});
T('★客に見せる字に ★ を書かない（レシピの所）★', () => {
  const 所 = 注記を外す(レシピの所(), { html: true });
  const 字 = (所.match(/'[^']*'/g) || []).join('');
  ok(字.indexOf('★') < 0, '★客の字に ★ が出ている★：' + 字.slice(0, 120));
});
T('★中の言葉（指紋・レシピ・JSON）を 客に見せない★', () => {
  const 所 = 注記を外す(レシピの所(), { html: true });
  const 字 = (所.match(/'[^']*'/g) || []).join(' ');
  for (const 語 of ['指紋', 'レシピ', 'JSON', '手順を読む']) {
    ok(字.indexOf(語) < 0, '★中の言葉「' + 語 + '」が 客に出ている★');
  }
});

/* ══ ★12-16 RECIPE★ 読めない時に 黙って AIを使わない ══════════════ */
const TA = async (n, fn) => { try { await fn(); pass++; console.log('  ok   ' + n); } catch (e) { fail++; console.log('  NG   ' + n + '\n       ' + (e && e.message)); } };
const 釦口 = (記録) => ({
  足す: (ty, x) => 記録.言った.push({ どこ: 'panel', 字: String(x) }),
  釦たち: (字, 釦) => { 記録.釦 = { 字, 名: 釦.map((b) => b.名), 釦 }; },
});
const 待つ = (ms) => new Promise((r) => setTimeout(r, ms));
for (const [st, 止める, 字, 名] of [
  ['読めない', true, 'AIを使う前に 止めました', 'もう一度 読む|このまま AIに聞く'],
  ['未読', true, 'AIを使う前に 止めました', 'もう一度 読む|このまま AIに聞く'],
  ['読み中', true, 'AIを使う前に 止めました', 'もう一度 読む|このまま AIに聞く'],
  ['知らない状態', true, 'AIを使う前に 止めました', 'もう一度 読む|このまま AIに聞く'],
  ['ログイン切れ', true, 'ログインが 切れています', 'もう一度 読む|このまま AIに聞く'],
  ['ログインなし', true, 'ログインが 切れています', 'もう一度 読む|このまま AIに聞く'],
  ['切れた', true, '全部は 読めませんでした', 'このまま AIに聞く'],
  ['ok', false, '', ''],
  ['表なし', false, '', ''],
]) {
  T('★当たらない＋状態「' + st + '」＝' + (止める ? '止めて 釦' : 'AIへ 通す') + '★', () => {
    const t = 表(5);
    const { api, 記録 } = 台({ sheets: t, 状態: st });
    api.覚えた([レシピ('税込を足して', t)]);
    const 口 = 釦口(記録);
    eq(api.先に手順で当てる('平均を出して', 口), 止める, '★止める／通す が 違う★');
    if (止める) {
      ok(記録.釦 && 記録.釦.字.indexOf(字) >= 0, '★言葉が 違う★：' + (記録.釦 && 記録.釦.字));
      eq(記録.釦.名.join('|'), 名, '★釦が 違う★');
      ok(!記録.言った.some((x) => x.字.indexOf('AIに聞きます') >= 0), '★止めたのに「AIに聞きます」と 言った★');
    } else ok(!記録.釦, '★読めたのに 止めた★');
  });
}
T('★表の形が 読めない（要約なし）早い出口も 門を通る★', () => {
  const { api, 記録 } = 台({ sheets: [], 状態: '読めない' });
  eq(api.先に手順で当てる('平均を出して', 釦口(記録)), true, '★早い出口から 黙って AIへ 流れた★');
  const b = 台({ sheets: [], 状態: '表なし' });
  eq(b.api.先に手順で当てる('平均を出して', 釦口(b.記録)), false);
});
T('★当たれば 状態に 関わらず 当てる（0円）★', () => {
  const t = 表(5);
  const { api, 記録 } = 台({ sheets: t, 状態: '読めない' });
  api.覚えた([レシピ('税込を足して', t)]);
  eq(api.先に手順で当てる('税込を足して', 釦口(記録)), true);
  ok(!記録.釦, '★当たったのに 釦を 出した★');
});
T('★［このまま AIに聞く］（手順を飛ばす）は 止めない★', () => {
  const t = 表(5);
  const { api, 記録 } = 台({ sheets: t, 状態: '読めない' });
  api.覚えた([レシピ('税込を足して', t)]);
  eq(api.先に手順で当てる('平均を出して', 釦口(記録), { 手順を飛ばす: true }), false);
});
T('★店が 読み込めていない（RecipeStore 無し）＝通さない★', () => {
  const t = 表(5);
  const { api, 記録 } = 台({ sheets: t, 店: null, 状態: 'ok' });
  eq(api.先に手順で当てる('平均を出して', 釦口(記録)), true, '★店が無いのに AIへ 通した★');
});
await TA('★店が 返らない＝期限で 読めない・遅れた答えは 捨てる★', async () => {
  let 返す;
  const 店 = { 状態: 店の状態, 覚える: () => Promise.resolve(true), 覚えた物: () => new Promise((r) => { 返す = r; }) };
  const { api } = 台({ sheets: 表(5), 店, 状態: '未読' });
  api.期限(30);
  const p = api.読む();
  eq(api.状態(), '読み中');
  await p;
  eq(api.状態(), '読めない', '★期限で 切れていない（客が 待ち続ける）★');
  返す({ 状態: 'ok', レシピたち: [{ 指紋: 'a', 頼み: 'b' }] });
  await 待つ(10);
  eq(api.状態(), '読めない', '★遅れた答えで 上書きした★');
  eq(api.手順().length, 0);
});
await TA('★古い読みの 答えは 新しい読みを 上書きしない★', async () => {
  const 返す = [];
  const 店 = { 状態: 店の状態, 覚える: () => Promise.resolve(true), 覚えた物: () => new Promise((r) => 返す.push(r)) };
  const { api } = 台({ sheets: 表(5), 店, 状態: '未読' });
  const p1 = api.読む(); const p2 = api.読む();
  await 待つ(5);
  返す[1]({ 状態: 'ok', レシピたち: [] }); await p2;
  返す[0]({ 状態: '読めない', レシピたち: [] }); await p1;
  eq(api.状態(), 'ok', '★古い答えで 上書きした★');
});
await TA('★店が 投げても 読めない（必ず 解ける）★', async () => {
  const 店 = { 状態: 店の状態, 覚える: () => Promise.resolve(true), 覚えた物: () => { throw new Error('x'); } };
  const { api } = 台({ sheets: 表(5), 店, 状態: '未読' });
  await api.読む();
  eq(api.状態(), '読めない');
});
await TA('★店が 無い時の 読みも 読めない★', async () => {
  const { api } = 台({ sheets: 表(5), 店: null, 状態: '未読' });
  await api.読む();
  eq(api.状態(), '読めない');
});
await TA('★読み直しで この画面で 覚えた物を 消さない★', async () => {
  const 店 = { 状態: 店の状態, 覚える: () => Promise.resolve(true), 覚えた物: () => Promise.resolve({ 状態: 'ok', レシピたち: [{ 指紋: 'x', 頼み: 'y' }] }) };
  const { api } = 台({ sheets: 表(5), 店 });
  api.この頁({ 指紋: 'p', 頼み: 'q' }); api.この頁({ 指紋: 'x', 頼み: 'y' });
  await api.読む();
  eq(api.手順().length, 2, '★消した か 二重に した★');
});
await TA('★ログインし直したら 読み直す（★知らせの中では 読まない★）★', async () => {
  let 知らせ = null, 読んだ = 0;
  const Auth = { sb: { auth: { onAuthStateChange: (cb) => { 知らせ = cb; } } } };
  const 店 = { 状態: 店の状態, 覚える: () => Promise.resolve(true), 覚えた物: () => { 読んだ++; return Promise.resolve({ 状態: 'ok', レシピたち: [] }); } };
  const { api } = 台({ sheets: 表(5), 店, Auth, 状態: 'ログイン切れ' });
  ok(typeof 知らせ === 'function', '★見張りを 付けていない★');
  知らせ('SIGNED_IN');
  eq(読んだ, 0, '★知らせの 中で 読んだ（supabase の 錠で 固まる）★');
  eq(api.状態(), 'ログイン切れ', '★知らせの 中で 読みを 始めた（supabase の 錠で 固まる）★');
  await 待つ(20);
  eq(読んだ, 1, '★ログインし直しても 読み直さない★');
  eq(api.状態(), 'ok');
  知らせ('SIGNED_IN'); await 待つ(20);
  eq(読んだ, 1, '★読めているのに また 読んだ★');
});
T('★釦は 1回きり・前の頼みの 釦は 効かない★', () => {
  const { api, w } = 台({ sheets: 表(5) });
  const 言った = []; let 押した = 0;
  api.釦の箱('ai-response-area', (x) => 言った.push(x), '字', [{ 名: 'A', する: () => 押した++ }, { 名: 'B', する: () => 押した++ }]);
  const bs = w.document.querySelectorAll('#ai-response-area button');
  eq(bs.length, 2);
  bs[0].click(); bs[1].click();
  eq(押した, 1, '★2回 動いた（二重に AI）★');
  eq(w.document.querySelectorAll('#ai-response-area button').length, 0, '★箱が 残った★');
  api.釦の箱('ai-response-area', (x) => 言った.push(x), '字', [{ 名: 'A', する: () => 押した++ }]);
  api.送る();
  w.document.querySelector('#ai-response-area button').click();
  eq(押した, 1, '★前の 頼みの 釦で AIを 使った★');
  ok(言った.some((x) => x.indexOf('前の 頼みの ボタンです') >= 0), '★言っていない★');
});
T('★釦の高さは 字に合わせる（14px→36）★', () => {
  const b = 注記を外す(book, { html: true });
  ok(b.indexOf("font-size:14px;height:36px;") > 0, '★釦の高さが 字と 合っていない★');
});
T('★状態の字は RecipeStore.状態 から（画面に 直に 書かない）★', () => {
  const 所 = 注記を外す(レシピの所(), { html: true });
  const 直 = (所.match(/'(ok|表なし|切れた|ログイン切れ|ログインなし)'/g) || []);
  eq(直.length, 0, '★状態の字を 直に 書いている★：' + 直.join(','));
  ok(/_手順の状態 === S\.ok \|\| _手順の状態 === S\.表なし/.test(所), '★通す門が 一覧の形でない★');
});
T('★AIに聞く：門が先・待ちは 落ち着くまで・finally で 必ず 戻す★', () => {
  const b = 注記を外す(book, { html: true });
  const i = b.indexOf('async function AIに聞く(text, 口, 選び)');
  const 門 = b.indexOf('if(_AI走り中){', i), 番 = b.indexOf('_送り番号++;', i), 客 = b.indexOf("口.足す('user', text);", i);
  ok(i > 0 && 門 > i && 番 > 門 && 客 > 番, '★門が 先に 無い（二重送りで 二重に 払う）★');
  ok(b.indexOf('口.字を戻す(text);', i) > 0 && b.indexOf('口.字を戻す(text);', i) < 番, '★断った時に 打った字を 戻していない★');
  ok(/do \{ 見た = _手順の読み; await 見た; \} while\(_手順の読み !== 見た\);/.test(b.slice(i, i + 2000)), '★読みが 落ち着くまで 待っていない★');
  const 尻 = b.indexOf('function sendToAI(){', i);
  ok(/\} finally \{\s*_AI走り中 = false;\s*口\.考え中\(false\);\s*口\.止める\(false\);/.test(b.slice(i, 尻)), '★finally で 戻していない（固まる）★');
  for (const 所 of ["_AIの出し口(どこ){"]) {
    const j = b.indexOf(所);
    const k = b.indexOf('async function AIに聞く', j);
    eq((b.slice(j, k).match(/釦たち: function/g) || []).length, 2, '★釦たちが 両方の口に 無い★');
    eq((b.slice(j, k).match(/字を戻す: function/g) || []).length, 2, '★字を戻すが 両方の口に 無い★');
  }
});

console.log('');
console.log('  ' + pass + ' 緑 / ' + fail + ' 赤');

if (SELF) {
  const { spawnSync } = await import('node:child_process');
  const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-recipeui-'));
  console.log('');
  console.log('[self-test] わざと壊して 赤くなるかを数える（★repo は読むだけ★）');
  const BREAKS = [
    /* ★12-17 MULTISORT v5★ */
    ['book.html', '★v5 止めた手順を そのまま 当てに行く★', (s) => s.replace("  if(出 && 出.止めた) return 外れ(", "  if(false) return 外れ(")],
    ['book.html', '★v5 止まる手順を AIで 覚える★', (s) => s.replace("  if(試し && 試し.止めた){ 言う(", "  if(false){ 言う(")],
    ['book.html', '★v5 止まる マクロの手順を 覚える★', (s) => s.replace("  if(試し && 試し.止めた){ showToast(", "  if(false){ showToast(")],
    ['book.html', '★AIを呼んでから 当てる★', (s) => s.replace('  if(先に手順で当てる(text, 口, 選び)) return;\n', '')],
    ['book.html', '★見せずに 直す★', (s) => s.replace("  document.getElementById('rcOverlay').style.display = 'flex';", '  手順を書く();')],
    ['book.html', '★やめても 書く★', (s) => s.replace('  if(!待) return;', '')],
    ['book.html', '★上限を置く（先頭100行だけ）★',
      (s) => s.replace('  var 番地 = Object.keys(待.変える);', '  var 番地 = Object.keys(待.変える).slice(0, 100);')],
    ['book.html', '★0回だと 言わない★', (s) => s.replace('<span class="toast-n">AIを 0回 使いました</span>', '')],
    ['book.html', '★履歴に AIを使った事にする★',
      (s) => s.replace("{ やった: '覚えた手順を 当てた（AIは呼んでいない）', 何か所: 番地.length + 出した行 }, null, 0);",
                       "{ やった: '覚えた手順を 当てた', 何か所: 番地.length + 出した行 }, null, 1);")],
    ['book.html', '★黙って外す（理由を言わない）★',
      (s) => s.replace("    return 外れ(_覚えた手順.length ? ('覚えた手順は 使いませんでした（' + 答.なぜ + '）。AIに聞きます。') : '');", "    return 外れ('');")],
    ['book.html', '★スマホを 別の道に 戻す★',
      (s) => s.replace("function _sendToAIMobile(text){\n  return AIに聞く(text, _AIの出し口('popup'));\n}",
                       "async function _sendToAIMobile(text){\n  var r = await _aiFetch({ message: text, history: [] });\n  _addPopupMsg('ai', r.言葉);\n}")],
    ['book.html', '★スマホで押した言葉を パネルへ出す★',
      (s) => s.replace("  var 言う = (口 && 口.足す) ? 口.足す : function(t, x){ addAIChatMsg(t, x); };",
                       "  var 言う = function(t, x){ addAIChatMsg(t, x); };")],
    /* ★12-16 RECIPE★ */
    ['book.html', '★期限の 競争を 外す（客が 待ち続ける）★', (s2) => s2.replace('var 読み = Promise.race([店, 期限]).then(', 'var 読み = 店.then(')],
    ['book.html', '★門が 全部 通す★', (s2) => s2.replace('return !!S && (_手順の状態 === S.ok || _手順の状態 === S.表なし);', 'return true;')],
    ['book.html', '★古い答えで 上書きする★', (s2) => s2.replace('    if(番 !== _手順の読み番号) return _覚えた手順;\n', '')],
    ['book.html', '★知らせの 中で 読む★', (s2) => s2.replace('      setTimeout(覚えた手順を読む, 0);', '      覚えた手順を読む();')],
    ['book.html', '★状態の字を 直に 書く★', (s2) => s2.replace('(_手順の状態 === S.ok || _手順の状態 === S.表なし)', "(_手順の状態 === 'ok' || _手順の状態 === '表なし')")],
    ['book.html', '★二重送りの 門を 外す★', (s2) => s2.replace('  if(_AI走り中){', '  if(false){')],
    ['book.html', '★前の 頼みの 釦を 効かせる★', (s2) => s2.replace("      if(番 !== _送り番号){", '      if(false){')],
    ['book.html', '★早い出口は 門を 通らない★', (s2) => s2.replace("  if(!要約) return 外れ('');", '  if(!要約) return false;')],
    ['book.html', '★読み直しで この画面の 物を 消す★', (s2) => s2.replace('_手順を混ぜる(Array.isArray(r.レシピたち) ? r.レシピたち : [], _この頁で覚えた)', '(Array.isArray(r.レシピたち) ? r.レシピたち : [])')],
    ['book.html', '★finally を 外す★', (s2) => s2.replace('  } finally {\n    /* ★どの道で 抜けても 固まらない★（考え中・送る釦・門を 必ず 戻す） */\n    _AI走り中 = false;', '  } finally {\n    /* x */\n    void 0;')],
    ['book.html', '★押す前に 数を書く★', (s) => s.replace('この やり方を 覚える（AIを使います）', 'この やり方を 覚える（AIを 1回 使います）')],
    ['book.html', '★開いた時に 覚えた物を 読まない★', (s) => s.replace('      覚えた手順を読む();\n', '')],
    ['book.html', '★客の字に ★ を書く★',
      (s) => s.replace("'前と同じ事なので、覚えた手順で やります。AIは使いません。'", "'★前と同じ事なので、覚えた手順で やります。AIは使いません。★'")],
    ['lib/recipe.js', '★行の番号に 置き換えない★',
      (s) => s.replace('String(t.式).replace(/\\{行\\}/g, String(r + 1))', 'String(t.式)')],
    ['lib/recipe.js', '★頼みが違っても 当てる★',
      (s) => s.replace('if (同形 && 同頼) {', 'if (同形) {')],
    /* ★切り出す（1人分×何月分）★ */
    ['book.html', '★新しいシートを 作らない（切り出しが 一生 出ない）★',
      (s2) => s2.replace('  for(var m=0;m<待.出すシート.length;m++){', '  for(var m=0;m<0;m++){')],
    ['book.html', '★出すシートを 見せずに 出す（直す前に 見せない）★',
      (s2) => s2.replace('  var 新 = _手順の待ち.出すシート;', '  var 新 = [];')],
    ['book.html', '★同じ名前のシートを 2枚 作る★',
      (s2) => s2.replace("  return SheetMei.シート名を作る(名, _今のシート名たち());", '  return 名;')],   // ★NAME-LEGAL A（2026-12-22）で 部品へ
    ['book.html', '★下見の 名を 生のまま 見せる★',
      (s2) => s2.replace("'新しいシート「' + _手順の待ち.名たち[m]", "'新しいシート「' + 新[m].name")],
    ['book.html', '★下見の 後に シートが 変わっても 書く★',
      (s2) => s2.replace('if(名たち.length !== 待.名たち.length || 名たち.some(function(x, j){ return x !== 待.名たち[j]; })){', 'if(false){')],
    ['book.html', '★タブを 作り直さない（出したのに 見えない）★',
      (s2) => s2.replace('    rebuildSheetTabs();\n    switchSheet(sheets.length - 1);', '    switchSheet(sheets.length - 1);')],
    ['book.html', '★計算する側に 入れない（式が 動かない）★',
      (s2) => s2.replace("    板を揃える();   /* ★名で 足すだけでなく 中身も 流す★（前は 計算側で 空） */", '')],   // ★件B'（2026-11-13）で addSheetToEngine(名) → 板を揃える()
    ['book.html', '★日付を 通し番号のまま 見せる★',
      (s2) => s2.replace('    if(ymd) return Kikan.日の字(ymd, false);', '')],
    ['book.html', '★出せない理由を 言わない（黙って 外す）★',
      (s2) => s2.replace("      ? ('（' + 出.出すシート[0].なぜ + '）') : '（当てても 変わる所が ありませんでした）';",
                         "      ? '' : '';")],
    ['book.html', '★小数を そのまま 見せる（描く側と 別の字にする）★',
      (s2) => s2.replace('  try { return String(fmtForDisplay(raw, cell.numFmt)).trim(); }',
                         '  try { return String(raw); }')],
    ['book.html', '★書式が日付でない数まで 日付にする★',
      (s2) => s2.replace("if(typeof Kikan !== 'undefined' && cell.numFmt && /[ymd]/i.test(String(cell.numFmt))",
                         "if(typeof Kikan !== 'undefined' && (true)")],
  ];
  /* ★壊した写しの 隣に lib を 丸ごと 置く★（2026-11-03）
     ＝前は lib/recipe.js の 壊した写し だけを TMP に 置いていたので ★require('./chizu.js') で 落ちて 何を壊しても 赤★
       （★壊していない 写しでも 赤＝lib/recipe.js を 壊す 2本は 効いていなかった（book.html を 壊す 21本は 効いていた）★・tests/recipe.test.mjs と 同じ穴）。
     ⇒ ★先に 壊していない 写しが 緑か を見る★（book.html も lib/recipe.js も）。緑でなければ 数えずに 止める。 */
  fs.cpSync(path.join(ROOT, 'lib'), path.join(TMP, 'lib'), { recursive: true });
  const 置き場 = (rel) => rel.startsWith('lib/') ? path.join(TMP, rel) : path.join(TMP, rel.replace(/[\\/]/g, '_'));
  const 回す = (rel, f) => spawnSync(process.execPath, ['--max-old-space-size=4096', path.join(__dirname, 'recipe-ui.test.mjs')], { encoding: 'utf8',
    env: Object.assign({}, process.env, { EXALLY_RECIPEUI_OVERRIDE: JSON.stringify({ [rel]: f }) }) });
  for (const rel of [...new Set(BREAKS.map((b) => b[0]))]) {
    const f0 = 置き場(rel);
    fs.writeFileSync(f0, fs.readFileSync(path.join(ROOT, rel), 'utf8'), 'utf8');
    const 素 = 回す(rel, f0);
    if (素.status !== 0) {
      console.log('  ★壊していない 写し（' + rel + '）が 赤★＝壊し方を 数えても 意味が ありません');
      console.log(String(素.stdout || '').slice(-800) + String(素.stderr || '').slice(-800));
      try { fs.rmSync(TMP, { recursive: true, force: true }); } catch (e) { /* 消せなくても 結果は 赤 */ }
      process.exit(1);
    }
  }
  console.log('  壊していない 写しは 緑（見張りが 効く 状態）');
  let red = 0;
  for (const [rel, name, brk] of BREAKS) {
    const orig = fs.readFileSync(path.join(ROOT, rel), 'utf8');
    const bad = brk(orig);
    if (bad === orig) { console.log('  ★置換できず★  ' + name); continue; }
    const f = 置き場(rel);
    fs.writeFileSync(f, bad, 'utf8');
    const r = 回す(rel, f);
    fs.writeFileSync(f, orig, 'utf8');   /* ★次の壊しの 隣に 壊れた物を 残さない★ */
    if (r.status !== 0) { red++; console.log('  赤くなった  ' + name); }
    else console.log('  ★素通り★  ' + name);
  }
  try { fs.rmSync(TMP, { recursive: true, force: true }); } catch (e) { /* 消せなくても検査は済んでいる */ }
  console.log('');
  console.log('  ' + red + '/' + BREAKS.length + ' 通りで赤くなった');
  process.exit(red === BREAKS.length ? 0 : 1);
}

process.exit(fail ? 1 : 0);
