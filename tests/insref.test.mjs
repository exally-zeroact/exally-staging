/* insref.test.mjs — ★行・列を 丸ごと 挿入／削除した時に 式が 追う（本物の book.html で 押す）★（INS-REF-1a・2026-12-21）
 *
 *  真値 = tests/fixtures/insref-com-2026-12-21.out.txt（実Excel 16.0 COM）。★期待の 字は そのファイルから 読む★（式をずらす から 作らない）
 *  値は 本物の 計算側（HyperFormula）から 読む（B1 =A6*2 が 3行目の 挿入の 後も 14）。
 *  断る（名前・条件付き書式・開いた ファイルの 式・端）＝★何も 変えない★（字・控えの 数 が 前と 同じ）。
 *  設計 sadame_exally_insref_v4a＋v5a（止め K1〜K7）。
 *
 *  使い方: node tests/insref.test.mjs [--self-test]
 *   --self-test：book.html の 写しを 1か所ずつ 壊して 赤に なるかを 数える（repo は 読むだけ）
 */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { spawnSync } from 'node:child_process';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(__dirname, '..');
const SELF = process.argv.includes('--self-test');
const BOOK_PATH = process.env.EXALLY_INSREF_BOOK || path.join(ROOT, 'book.html');

let JSDOM;
try { ({ JSDOM } = await import('jsdom')); }
catch { console.log('★jsdomが入っていません。この検証は飛ばせません（SKIPを緑と呼ばない）。npm install してください。'); process.exit(1); }

if (SELF) {
  const 元 = fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8');
  const 壊し = [
    ['行の挿入で 試しを 呼ばない', s => s.replace("var 直し = _挿入の試し(true, true, selR1, selR2-selR1+1, null); if (!直し) return false;", "var 直し = {一覧:[], 板たち:[activeSheet], 書く:function(){}};")],
    ['v を 書かない（K1）', s => s.replace('c.f = x.後; c.v = x.後;', 'c.f = x.後;')],
    ['今の板を 古い 鍵へ 書く（K2）', s => s.replace("鍵 = (x.板 === activeSheet) ? _挿入の鍵(x.鍵, 挿) : x.鍵;", "鍵 = x.鍵;")],
    ['名前で 断らない（K7）', s => s.replace("if (_挿入の字(参, 挿, true) !== 参) return {断る:'名前が 動く 所を 指している'};", ';')],
    ['条件付きで 断らない（K7）', s => s.replace("if (!_条件付きは今のままで良いか(ru, 挿, s2 === activeSheet)) return", "if (false) return")],
    ['開いた式で 断らない', s => s.replace("if (y.開いた式) return {断る:'開いた ファイルの 式が 動く 所を 指している'};", ';')],
    ['取り消しで 他の板を 戻さない', s => s.replace("if (y && y.f === x.後) { y.f = x.前; y.v = x.前; } else _残Z++;", ";")],
    ['やり直しで 他の板を 書かない', s => s.replace("      _直Y.書く();\n", "\n")],
    ['転んでも 戻さない（K5）', s => s.replace("  if (良し) return true;\n", "  return true;\n")],
    ['表の 残す行を 除かない（K3）', s => s.replace("if (除く鍵 && 除く鍵[key]) continue;", ";")],
    ['他の板を 流さない（K4）', s => s.replace("一覧.forEach(function(x){ if (板たち.indexOf(x.板) < 0) 板たち.push(x.板); });", ";")],
    ['流せなくても 黙る（P1）', s => s.replace("console.warn('[Exally] シートを計算側へ流せませんでした', e); return false; }\n  /* ★計算し直しと", "console.warn('[Exally] シートを計算側へ流せませんでした', e); }\n  /* ★計算し直しと")],
    ['1マスずつ 転んでも 成功（P1）', s => s.replace("console.warn('[Exally] シートを計算側へ流せませんでした', e); return false; }\n  }", "console.warn('[Exally] シートを計算側へ流せませんでした', e); return true; }\n  }")],
    ['広い 板を 丸ごと 流す（固まる）', s => s.replace("if (前の鍵 && _広い板か(idx, maxR, maxC)) {", "if (false) {")],
  ];
  let 赤 = 0;
  for (const [名, f] of 壊し) {
    const 字 = f(元);
    if (字 === 元) { console.log('  NG   壊せない ' + 名); continue; }
    const 道 = path.join(os.tmpdir(), 'insref-self-' + process.pid + '.html');
    fs.writeFileSync(道, 字);
    const r = spawnSync(process.execPath, [fileURLToPath(import.meta.url)], { env: Object.assign({}, process.env, { EXALLY_INSREF_BOOK: 道 }), encoding: 'utf8', timeout: 180000 });
    fs.unlinkSync(道);
    if (r.status !== 0) { 赤++; console.log('  ok   ' + 名 + ' -> 赤'); } else console.log('  NG   ' + 名 + ' -> 緑のまま');
  }
  console.log('insref --self-test: ' + 赤 + '/' + 壊し.length + ' 赤');
  process.exit(赤 === 壊し.length ? 0 : 1);
}

const CANVAS_STUB = [
  '(function(){var noop=function(){};var ctx=new Proxy({},{get:function(t,k){',
  ' if(k==="measureText")return function(){return{width:40};};',
  ' if(k==="canvas")return{width:900,height:600};',
  ' if(k==="getImageData")return function(){return{data:[]};};',
  ' if(k==="createLinearGradient"||k==="createPattern")return function(){return{addColorStop:noop};};',
  ' return noop;}});HTMLCanvasElement.prototype.getContext=function(){return ctx;};})();',
].join('\n');

const html = fs.readFileSync(BOOK_PATH, 'utf8');
const dom = new JSDOM(html.replace(/<script[\s\S]*?<\/script>/g, ''), {
  runScripts: 'dangerously', url: 'http://localhost/', pretendToBeVisual: true,
  beforeParse(w) {
    w.fetch = () => Promise.reject(new Error('no net')); w.scrollTo = () => {}; w.alert = () => {};
    w.matchMedia = w.matchMedia || (() => ({ matches: false, addListener() {}, removeListener() {}, addEventListener() {}, removeEventListener() {} }));
    w.requestAnimationFrame = (cb) => setTimeout(() => cb(1), 0); w.cancelAnimationFrame = () => {};
    w.eval(CANVAS_STUB);
  },
});
const win = dom.window, doc = win.document;
const inject = (c) => { const el = doc.createElement('script'); el.textContent = c; doc.body.appendChild(el); };
const srcs = [...html.matchAll(/<script src="([^"]+)"><\/script>/g)].map((m) => m[1].split('?')[0]).filter((s) => !/^https?:/.test(s));
for (const s of srcs) { const p = path.join(ROOT, s); if (fs.existsSync(p)) inject(fs.readFileSync(p, 'utf8')); }
for (const m of html.matchAll(/<script(?![^>]*\ssrc=)[^>]*>([\s\S]*?)<\/script>/g)) inject(m[1]);
try { doc.dispatchEvent(new win.Event('DOMContentLoaded', { bubbles: true })); } catch (e) { /* 続ける */ }
try { win.dispatchEvent(new win.Event('load')); } catch (e) { /* 続ける */ }

let pass = 0, fail = 0;
const T = (n, fn) => { try { fn(); pass++; console.log('  ok   ' + n); } catch (e) { fail++; console.log('  NG   ' + n + '\n       ' + (e && e.message)); } };
const ok = (c, m) => { if (!c) throw new Error(m || 'expected truthy'); };
const eq = (a, b, m) => { if (a !== b) throw new Error((m ? m + ': ' : '') + 'expected ' + JSON.stringify(b) + ' got ' + JSON.stringify(a)); };
function 知らせ(fn) {
  const 出た = []; const 元 = win.notify;
  win.notify = function (m) { 出た.push(String(m)); };
  let 戻り; try { 戻り = fn(); } finally { win.notify = 元; }
  return { 出た, 戻り };
}

/* ── 本の 支度：Sheet1・Sheet2 ── */
if (!win.hf) { console.log('★計算側（hf）が 立たない＝値を 測れない（SKIP を 緑と 呼ばない）'); process.exit(1); }
if (win.sheets.length < 2) win.addSheet();
win.switchSheet(0);
const 名1 = win.sheets[0].name, 名2 = win.sheets[1].name;
const 列 = s => { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
const 番地 = a => { const m = /^([A-Z]+)(\d+)$/.exec(a); return [+m[2] - 1, 列(m[1])]; };
function 空にする() {
  if (win.editingCell) win.cancelEdit();
  for (let i = 0; i < 2; i++) { win.switchSheet(i); const s = win.sheets[i]; s.data = {}; s.condFormats = []; s.tables = []; s.validations = {}; }
  if (win.名前の箱) win.名前の箱.空にする();
  win.switchSheet(0);
  win.undoStack.length = 0; win.redoStack.length = 0;
  win._板を流し直す確か([0, 1]);
}
function 置く(板, a, 字) { win.switchSheet(板); const [r, c] = 番地(a); win.setCell(r, c, 字, true); }
function 字(板, a) { const x = win.sheets[板].data[番地(a).join(',')]; return x ? x.f : undefined; }
function 値(板, a) { const [r, c] = 番地(a); return win.hf.getCellValue({ sheet: win._hfSid(板), row: r, col: c }); }
function 押す(板, 縦, 入れる, 上, 幅) {
  win.switchSheet(板);
  if (縦) win.sel(上, 0, 上 + 幅 - 1, 0); else win.sel(0, 上, 0, 上 + 幅 - 1);
  return 知らせ(() => 縦 ? (入れる ? win.ctxInsertRow() : win.ctxDeleteRow()) : (入れる ? win.ctxInsertCol() : win.ctxDeleteCol()));
}
const 操作 = { IR3: [true, true, 2, 1], IR35: [true, true, 2, 3], DR3: [true, false, 2, 1], DR35: [true, false, 2, 3], ICB: [false, true, 1, 1], DCB: [false, false, 1, 1] };

/* ── ① 実Excel COM の 行（ins1 と ins2・本物の 押し方）── */
const OUT = fs.readFileSync(path.join(ROOT, 'tests/fixtures/insref-com-2026-12-21.out.txt'), 'utf8').split(/\r?\n/);
const ins1 = { I1: 'IR3', I2: 'IR3', I3: 'IR3', I4: 'IR3', I4b: 'IR3', I5: 'IR3', I6: 'IR3:S2', I7: 'IR3', I7b: 'IR3', I7c: 'IR3',
  I8: 'IR3:S2', I9: 'IR35', I12: 'IR3', I14: 'IR3', I15: 'IR3',
  D1: 'DR3', D2: 'DR3', D3: 'DR3', D4: 'DR3', D5: 'DR3', D6: 'DR3', D7: 'DR35', D8: 'DR35', D10: 'DR3', D11: 'DR3' };
const ins2 = { I11: 'IR3', D12: 'DR3', C1: 'ICB', C2: 'ICB', C3: 'ICB', C4: 'ICB', C4b: 'ICB', C5: 'DCB', C6: 'DCB', C7: 'DCB', C8: 'DCB' };
const 行 = [];
let 節 = 1;
for (const l of OUT) {
  if (/^### /.test(l)) 節 = /^### ins1/.test(l) ? 1 : 9;
  let m;
  if (節 !== 1) continue;
  if ((m = /^(\w+) (=.*?) @(\S+) -> (\S+) :: (=.*)$/.exec(l)) && ins2[m[1]]) 行.push({ 名: m[1], 式: m[2], 元: m[3], 先: m[4], 欲: m[5], 操: ins2[m[1]], 板: 0 });
  else if ((m = /^(\w+) (=.*?) :: (=.*)$/.exec(l)) && ins1[m[1]]) {
    const [操, 板] = ins1[m[1]].split(':');
    行.push({ 名: m[1], 式: m[2], 元: 'Z1', 先: 'Z1', 欲: m[3], 操, 板: 板 === 'S2' ? 1 : 0 });
  }
}
T('★COM の 行を 全部 読めた（' + 行.length + '）★', () => ok(行.length === Object.keys(ins1).length + Object.keys(ins2).length, '読めた 数 ' + 行.length));
for (const r of 行) {
  T(r.名 + ' ' + r.式 + ' ' + r.操 + (r.板 ? '（Sheet2）' : '') + ' -> ' + r.欲, () => {
    空にする();
    置く(r.板, r.元, r.式);
    const [縦, 入れる, 上, 幅] = 操作[r.操];
    const o = 押す(0, 縦, 入れる, 上, 幅);
    ok(o.戻り !== false, '断った ' + o.出た.join('／'));
    eq(字(r.板, r.先), r.欲, '字');
    eq(win.sheets[r.板].data[番地(r.先).join(',')].v, r.欲, 'v===f（K1）');
  });
}

/* ── ② 値（B1 =A6*2 → 14 の まま）・他の板だけが 指す（K4）── */
T('★B1 =A6*2 は 3行目に 挿入しても 14（前は 0）★', () => {
  空にする(); 置く(0, 'A6', '7'); 置く(0, 'B1', '=A6*2');
  eq(値(0, 'B1'), 14, '前');
  押す(0, true, true, 2, 1);
  eq(字(0, 'B1'), '=A7*2'); eq(値(0, 'B1'), 14, '後');
});
T('★Sheet2 だけが 指す＝Sheet2 の 字と 値が すぐ 合う（K4）★', () => {
  空にする(); 置く(0, 'A7', '5'); 置く(1, 'A1', '=' + 名1 + '!A7*2');
  eq(値(1, 'A1'), 10, '前');
  押す(0, true, true, 2, 1);
  eq(字(1, 'A1'), '=' + 名1 + '!A8*2'); eq(値(1, 'A1'), 10, '後');
});
T('★隣の マスは 変わらない（K2・式の 無い 値）★', () => {
  空にする(); 置く(0, 'A6', '7'); 置く(0, 'C2', 'あ'); 置く(0, 'C9', '9'); 置く(0, 'B1', '=A6*2');
  押す(0, true, true, 2, 1);
  eq(字(0, 'C2'), 'あ'); eq(字(0, 'C10'), '9'); eq(字(0, 'A7'), '7');
});

/* ── ③ 取り消し・やり直し ×2（他の板の 字と 値）── */
T('★Z→Y→Z→Y：他の板の 字と 値が 毎回 合う★', () => {
  空にする(); 置く(0, 'A7', '5'); 置く(1, 'A1', '=' + 名1 + '!A7*2'); 置く(0, 'B1', '=A7+1');
  押す(0, true, true, 2, 1);
  for (let i = 0; i < 2; i++) {
    win.switchSheet(0); win.doUndo();
    eq(字(1, 'A1'), '=' + 名1 + '!A7*2', 'Z' + i); eq(字(0, 'B1'), '=A7+1', 'Z 今の板 ' + i);
    eq(値(1, 'A1'), 10, 'Z 値 ' + i); eq(値(0, 'B1'), 6, 'Z 値 今 ' + i);
    win.doRedo();
    eq(字(1, 'A1'), '=' + 名1 + '!A8*2', 'Y' + i); eq(字(0, 'B1'), '=A8+1', 'Y 今の板 ' + i);
    eq(値(1, 'A1'), 10, 'Y 値 ' + i); eq(値(0, 'B1'), 6, 'Y 値 今 ' + i);
  }
});
T('★取り消しは その後 直した 所を 戻さない（fail-closed・数えて 知らせる）★', () => {
  空にする(); 置く(0, 'A7', '5'); 置く(1, 'A1', '=' + 名1 + '!A7*2');
  押す(0, true, true, 2, 1);
  置く(1, 'A1', '=99'); win.switchSheet(0);
  const o = 知らせ(() => win.doUndo());
  eq(字(1, 'A1'), '=99'); ok(o.出た.join('').indexOf('戻していません') >= 0, '知らせ ' + o.出た.join('／'));
});

/* ── ④ 断る＝何も 変えない ── */
function 断るか(名, 支度, 欲しい字, 押し) {
  T('★断る：' + 名 + '（何も 変えない）★', () => {
    空にする(); 支度();
    const 前 = JSON.stringify([win.sheets[0].data, win.sheets[1].data]), 控え = win.undoStack.length;
    const o = 押す(0, ...(押し || [true, true, 2, 1]));
    eq(o.戻り, false, '戻り');
    eq(JSON.stringify([win.sheets[0].data, win.sheets[1].data]), 前, '字が 変わった');
    eq(win.undoStack.length, 控え, '控えを 積んだ');
    ok(o.出た.join('').indexOf(欲しい字) >= 0 && o.出た.join('').indexOf('何も 変えていません') >= 0, '知らせ ' + o.出た.join('／'));
  });
}
断るか('名前 =Sheet1!A6', () => { 置く(0, 'A6', '1'); win.名前の箱.足す('売上', "='" + 名1 + "'!A6"); }, '名前');
断るか('条件付き書式 B1:B8 =A1>5', () => { win.sheets[0].condFormats = [{ 範囲: { r1: 0, c1: 1, r2: 7, c2: 1 }, 種類: '式', 値1: '=A1>5', 書式: {} }]; }, '条件付き書式');
断るか('他の板の 条件付き書式 =Sheet1!A6>5', () => { win.sheets[1].condFormats = [{ 範囲: { r1: 0, c1: 1, r2: 0, c2: 1 }, 種類: '式', 値1: '=' + 名1 + '!A6>5', 書式: {} }]; }, '条件付き書式');
断るか('開いた ファイルの 式', () => { 置く(0, 'B1', '=A6*2'); win.sheets[0].data['0,1'].開いた式 = 1; }, '開いた ファイル');
断るか('開いた式を 打ち直した後も（印は 残る）', () => { 置く(0, 'B1', '=A5'); win.sheets[0].data['0,1'].開いた式 = 1; 置く(0, 'B1', '=A6*2'); }, '開いた ファイル');
断るか('端から端に なる（E9・列 B の 挿入で A1:XFC1）', () => { 置く(0, 'A3', '=COUNT(A1:XFC1)'); }, '書き換えられない', [false, true, 1, 1]);
T('★通す：動かない 名前・条件付き書式・開いた式は 断らない★', () => {
  空にする(); 置く(0, 'A1', '3'); 置く(0, 'B1', '=A1'); win.sheets[0].data['0,1'].開いた式 = 1;
  win.名前の箱.足す('頭', "='" + 名1 + "'!$A$1");
  win.sheets[0].condFormats = [{ 範囲: { r1: 0, c1: 1, r2: 1, c2: 1 }, 種類: '式', 値1: '=$A$1>5', 書式: {} }];
  const o = 押す(0, true, true, 2, 1);
  ok(o.戻り !== false, '断った ' + o.出た.join('／')); eq(字(0, 'B1'), '=A1');
});

/* ── ⑤ 転んだら 戻す（K5）── */
T('★計算側へ 流せない＝全部 戻して 知らせる・控えを 下ろす★', () => {
  空にする(); 置く(0, 'A6', '7'); 置く(0, 'B1', '=A6*2'); 置く(1, 'A1', '=' + 名1 + '!A6');
  const 控え = win.undoStack.length, 元 = win._pushGrid;
  let n = 0; win._pushGrid = function () { if (n++ === 0) throw new Error('わざと'); return 元.apply(this, arguments); };
  let o; try { o = 押す(0, true, true, 2, 1); } finally { win._pushGrid = 元; }
  eq(o.戻り, false); eq(字(0, 'B1'), '=A6*2'); eq(字(0, 'A6'), '7'); eq(字(1, 'A1'), '=' + 名1 + '!A6');
  eq(win.undoStack.length, 控え, '控え');
  ok(o.出た.join('').indexOf('できませんでした') >= 0, '知らせ ' + o.出た.join('／'));
});

T('★計算側（hf.setSheetContent）が 投げた＝成功と 取らず 全部 戻して 知らせる（P1）★', () => {
  空にする(); 置く(0, 'A6', '7'); 置く(0, 'B1', '=A6*2'); 置く(1, 'A1', '=' + 名1 + '!A6');
  const 控え = win.undoStack.length, 元 = win.hf.setSheetContent;
  let n = 0; win.hf.setSheetContent = function () { if (n++ === 0) throw new Error('わざと'); return 元.apply(this, arguments); };
  let o; try { o = 押す(0, true, true, 2, 1); } finally { win.hf.setSheetContent = 元; }
  ok(n > 0, '流さなかった');
  eq(o.戻り, false); eq(字(0, 'B1'), '=A6*2'); eq(字(0, 'A6'), '7'); eq(字(1, 'A1'), '=' + 名1 + '!A6');
  eq(win.undoStack.length, 控え, '控え');
  ok(o.出た.join('').indexOf('できませんでした') >= 0, '知らせ ' + o.出た.join('／'));
});
T('★広い 板の 1マスずつ（hf.setCellContents）が 投げた＝全部 戻して 知らせる（P1）★', () => {
  空にする(); const 元線 = win._広い板の線; win._広い板の線 = 1000;
  置く(0, 'A61', '7'); 置く(0, 'BI1', 'r'); 置く(0, 'A10', '=A61*2'); 置く(0, 'A5', 'x');
  const 控え = win.undoStack.length, 元 = win.hf.setCellContents;
  let n = 0; win.hf.setCellContents = function () { if (n++ === 0) throw new Error('わざと'); return 元.apply(this, arguments); };
  let o; try { o = 押す(0, true, false, 4, 1); } finally { win.hf.setCellContents = 元; win._広い板の線 = 元線; }
  ok(n > 0, '流さなかった');
  eq(o.戻り, false); eq(字(0, 'A10'), '=A61*2'); eq(字(0, 'A5'), 'x');
  eq(win.undoStack.length, 控え, '控え');
  ok(o.出た.join('').indexOf('できませんでした') >= 0, '知らせ ' + o.出た.join('／'));
});
T('★取り消しで 計算側が 投げた＝字は 戻し「最新で ない」と 知らせる（P1・K6）★', () => {
  空にする(); 置く(0, 'A7', '5'); 置く(1, 'A1', '=' + 名1 + '!A7*2'); 置く(0, 'B1', '=A7+1');
  const o1 = 押す(0, true, true, 2, 1); ok(o1.戻り !== false, '断った ' + o1.出た.join('／'));
  const 元 = win.hf.setSheetContent;
  let n = 0; win.hf.setSheetContent = function () { if (n++ === 0) throw new Error('わざと'); return 元.apply(this, arguments); };
  let o; try { win.switchSheet(0); o = 知らせ(() => win.doUndo()); } finally { win.hf.setSheetContent = 元; }
  ok(n > 0, '流さなかった');
  eq(字(0, 'B1'), '=A7+1'); eq(字(1, 'A1'), '=' + 名1 + '!A7*2');
  ok(o.出た.join('').indexOf('最新で ない') >= 0, '知らせ ' + o.出た.join('／'));
});

/* ── ⑥ 表の 中身を 全部 消す（K3）：残す行は 空・式は 戻らない ── */
T('★表 3行を 消す：残した 行は 空・下の 式は 追う（K3）★', () => {
  空にする();
  置く(0, 'A1', '名'); 置く(0, 'A2', '=A9'); 置く(0, 'A3', '=A2+1'); 置く(0, 'A4', '=A3+1'); 置く(0, 'A6', '=A4*10'); 置く(0, 'A9', '5');
  win.sheets[0].tables = [{ 名: 'T1', r1: 0, c1: 0, r2: 3, c2: 0, 見出し行: true, 集計行: false, 列名: ['名'] }];
  const o = 押す(0, true, false, 1, 3);
  ok(o.戻り !== false, '断った ' + o.出た.join('／'));
  eq(字(0, 'A2') || '', '', '残した 行');
  eq(字(0, 'A4'), '=#REF!*10', '下の 式（A4 が 消えた＝#REF!）');
});

/* ── ⑦ 広い 板（最後の 行と 最後の 列に 字）＝丸ごと 流すと 固まる（測った 4GB）→ 1マスずつ 流す ── */
T('★広い 板で 行を 消す＝丸ごとは 流さず、下の 式の 値も 合う（線を 下げて 測る）★', () => {
  空にする(); const 元線 = win._広い板の線; win._広い板の線 = 1000;
  置く(0, 'A61', '7'); 置く(0, 'BI1', 'r'); 置く(0, 'A10', '=A61*2'); 置く(0, 'A5', 'x');
  const 元 = win.hf.setSheetContent; let 丸ごと = 0;
  win.hf.setSheetContent = function (sid) { if (sid === win._hfSid(0)) 丸ごと++; return 元.apply(this, arguments); };
  let o; try { o = 押す(0, true, false, 4, 1); } finally { win.hf.setSheetContent = 元; win._広い板の線 = 元線; }
  ok(o.戻り !== false, '断った ' + o.出た.join('／'));
  eq(丸ごと, 0, '丸ごと 流した 回数');
  eq(字(0, 'A9'), '=A60*2'); eq(値(0, 'A9'), 14, 'A9 の 値'); eq(値(0, 'A60'), 7); eq(値(0, 'A61'), null, '動いた 元は 空');
  eq(値(0, 'A10'), null, '前の A10 は 空');
});
T('★本物の 広さ：A1048576 と XFD1 に 字・行を 消す／戻す が 終わる★', () => {
  空にする();
  win.setCell(win.ROWS - 1, 0, 'end', true); win.setCell(0, win.COLS - 1, 'right', true);
  置く(0, 'A5', 'x'); 置く(0, 'A3', '=A9+1'); 置く(0, 'A9', '4');
  const t = Date.now(); const o = 押す(0, true, false, 4, 1);
  ok(o.戻り !== false, '断った ' + o.出た.join('／'));
  eq(字(0, 'A3'), '=A8+1'); eq(値(0, 'A3'), 5, 'A3 の 値');
  win.switchSheet(0); win.doUndo();
  eq(字(0, 'A3'), '=A9+1'); eq(値(0, 'A3'), 5, '戻した A3'); eq(win.sheets[0].data['4,0'] && win.sheets[0].data['4,0'].v, 'x', '戻した A5');
  ok(Date.now() - t < 20000, '遅い ' + (Date.now() - t) + 'ms');
});

console.log('\ninsref: ' + pass + ' 緑 / ' + fail + ' 赤');
process.exit(fail ? 1 : 0);
