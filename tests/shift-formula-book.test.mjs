// shift-formula-book.test.mjs — ★本物の book.html で 式を写す・埋める・貼る・並べ替えた時の 参照のずれ★（KIERU-2b-1・2026-12-21）
//   正解は 実Excel 16.0 を COM で押して測った真値（tests/cond-format.test.mjs:212-230 と同じ 2026-11-03 の測り）。
//   前の book.html の shiftFormula（字の置き換え）は =LOG10(A1)→=LOH11(B2)・='Q1'!A1→='R2'!B2 等で 赤。
//   ★推した真値（COM で押していない）は「推し」と書く★：複数セルの端・3D/外の本/_xlfn. の並べ替え。
//   --self-test：book.html を temp でわざと壊して 赤くなるかを数える（repo は読むだけ）
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(__dirname, '..');
const SELF = process.argv.includes('--self-test');

let JSDOM;
try { ({ JSDOM } = await import('jsdom')); }
catch { console.log('★jsdomが入っていません。この検証は飛ばせません（SKIPを緑と呼ばない）。npm install してください。'); process.exit(1); }

let pass = 0, fail = 0;
const T = (n, fn) => { try { fn(); pass++; console.log('  ok   ' + n); } catch (e) { fail++; console.log('  NG   ' + n + '\n       ' + (e && e.message)); } };
const ok = (c, m) => { if (!c) throw new Error(m || 'expected truthy'); };
const eq = (a, b, m) => { if (a !== b) throw new Error((m ? m + ': ' : '') + 'expected ' + JSON.stringify(b) + ' got ' + JSON.stringify(a)); };

const CANVAS_STUB = [
  '(function(){',
  '  var noop=function(){};',
  '  var ctx=new Proxy({}, { get:function(t,k){',
  '    if(k==="measureText") return function(){ return {width:40}; };',
  '    if(k==="canvas") return {width:900,height:600};',
  '    if(k==="getImageData") return function(){ return {data:[]}; };',
  '    if(k==="createLinearGradient"||k==="createPattern") return function(){ return {addColorStop:noop}; };',
  '    return noop;',
  '  }});',
  '  HTMLCanvasElement.prototype.getContext=function(){ return ctx; };',
  '})();',
].join('\n');

/* ★わざと壊す時も repo のファイルは1バイトも書き換えない★（2026-08-18 実際に踏んだ）
   前は book.html を直接 壊して→戻す形にしていた。すると
     ① 検査を2本 同時に走らせると、片方の「壊した状態」をもう片方が読んで ★嘘の赤★ が出る
     ② 途中で止めると ★壊した行が repo に残る★（実際に `Alt+= を測らずに作る` の行が残った）
   ⇒ 壊した中身は ★temp に置いて★、子の検査に「こっちを読め」と env で渡す。
      repo は読むだけ＝同時に何本走っても安全・途中で止めても残らない。 */
const OVERRIDE = process.env.EXALLY_SHIFT_OVERRIDE ? JSON.parse(process.env.EXALLY_SHIFT_OVERRIDE) : {};
const srcPath = (rel) => OVERRIDE[rel] || path.join(ROOT, rel);

function bootPage() {
  const html = fs.readFileSync(srcPath('book.html'), 'utf8');
  const dom = new JSDOM(html.replace(/<script[\s\S]*?<\/script>/g, ''), {
    runScripts: 'dangerously', url: 'http://localhost/', pretendToBeVisual: true,
    beforeParse(w) {
      w.fetch = () => Promise.reject(new Error('no net'));
      w.scrollTo = () => {}; w.alert = () => {};
      w.matchMedia = w.matchMedia || (() => ({ matches: false, addListener() {}, removeListener() {}, addEventListener() {}, removeEventListener() {} }));
      w.requestAnimationFrame = (cb) => setTimeout(() => cb(1), 0);
      w.cancelAnimationFrame = () => {};
      w.eval(CANVAS_STUB);
    },
  });
  const win = dom.window, doc = win.document;
  // jsdom の document.hasFocus() は blur の中で偽を返す。本物のページは同じページの中で focus が動く時 真＝そう揃える（別の窓へ移る試験だけ偽に差し替える）
  doc.hasFocus = () => true;
  const inject = (code) => { const el = doc.createElement('script'); el.textContent = code; doc.body.appendChild(el); };
  const srcs = [...html.matchAll(/<script src="([^"]+)"><\/script>/g)].map((m) => m[1].split('?')[0]).filter((s) => !/^https?:/.test(s));
  const loaded = [], missing = [];
  for (const src of srcs) {
    const p = srcPath(src);
    if (!fs.existsSync(p)) { missing.push(src); continue; }
    inject(fs.readFileSync(p, 'utf8'));
    loaded.push(src);
  }
  let inlineNG = 0;
  for (const m of html.matchAll(/<script(?![^>]*\ssrc=)[^>]*>([\s\S]*?)<\/script>/g)) {
    try { inject(m[1]); } catch (e) { inlineNG++; }
  }
  try { doc.dispatchEvent(new win.Event('DOMContentLoaded', { bubbles: true })); } catch (e) { /* 続ける */ }
  try { win.dispatchEvent(new win.Event('load')); } catch (e) { /* 続ける */ }
  doc.body.classList.remove('exally-locked');   /* ★ログインが 済んだ 形で 試す★（試験は 倉庫を 読まない＝auth.js が 鍵を 掛ける。鍵の 間は 門が キー・押しを 止める＝穴9） */
  return { win, doc, loaded, missing, inlineNG };
}

const { win, doc, loaded, missing } = bootPage();
console.log('\n[shift-formula-book] ★本物の book.html で 式のずれ★（部品 ' + loaded.length + '本・読めない ' + missing.length + '本）');

function key(k, mod) {
  mod = mod || {};
  const ev = new win.KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true, ctrlKey: !!mod.ctrl, shiftKey: !!mod.shift });
  doc.dispatchEvent(ev);
  return ev;
}
const A = (r, c) => win.sheets[win.activeSheet].data[r + ',' + c] || null;
const F = (r, c) => { const x = A(r, c); return x ? x.f : null; };
function reset(name) {
  win.sheets[win.activeSheet].data = {};
  win.sheets[win.activeSheet].name = name || 'Main';
  win.sel(0, 0, 0, 0);
  const fi = doc.getElementById('formula-input');
  if (fi) fi.blur();
  doc.body.focus();
}
let 知らせ = [];
win.showToast = function (m) { 知らせ.push(String(m)); };

T('★土台が立っている（shiftFormula・fillWithFormula・sortRange・ctxCopy・ctxPaste・CondFormat）', () => {
  for (const f of ['shiftFormula', 'fillWithFormula', 'sortRange', 'ctxCopy', 'ctxPaste', 'fillFromEdge', 'setCell', 'sel']) ok(typeof win[f] === 'function', f + ' が無い');
  ok(win.CondFormat && typeof win.CondFormat.式をずらす === 'function', 'CondFormat が無い');
});

/* V1 実Excel の .Copy（COM 2026-11-03）と Range.Sort の真値 */
T('V1 写す決まり（.Copy）＝実Excel の真値 21通り', () => {
  const 真値 = [
    ['=LOG10(A1)', 1, 1, '=LOG10(B2)'], ['=LOG10(A1)', -1, -1, '=LOG10(#REF!)'],
    ['=DEC2BIN(A1)', 1, 1, '=DEC2BIN(B2)'], ['=DEC2BIN(A1)', -1, -1, '=DEC2BIN(#REF!)'],
    ["='Q1'!A1", 1, 1, "='Q1'!B2"], ["='Q1'!A1", -1, -1, "='Q1'!#REF!"],
    ["='FY2026'!A1", 1, 1, "='FY2026'!B2"], ["='FY2026'!A1", -1, -1, "='FY2026'!#REF!"],
    ['=SUM(A:A)', 1, 1, '=SUM(B:B)'], ['=SUM(A:A)', -1, -1, '=SUM(#REF!)'],
    ['=SUM(1:1)', 1, 1, '=SUM(2:2)'], ['=SUM(1:1)', -1, -1, '=SUM(#REF!)'],
    ['=給与R7!A1', 1, 1, '=給与R7!B2'], ['=給与R7!A1', -1, -1, '=給与R7!#REF!'],
    ['=SUM(A1:B2)', 1, 1, '=SUM(B2:C3)'], ['=SUM(A1:B2)', -1, -1, '=SUM(#REF!)'],
    ['=B1', 1, 1, '=C2'], ['=B1', -1, -1, '=#REF!'],
    ['=B2*2', 3, 3, '=E5*2'], ['=B2*2', 3, 5, '=G5*2'], ['=$B$2', 3, 4, '=$B$2'],
  ];
  const 違う = 真値.filter(([x, r, c, w]) => win.shiftFormula(x, r, c) !== w).map(([x, r, c, w]) => x + ' (' + r + ',' + c + ') → ' + win.shiftFormula(x, r, c) + ' 真値 ' + w);
  eq(違う.length, 0, 違う.join(' ／ '));
});
T('V1 並べ替えの決まり（Range.Sort）＝実Excel の真値 7通り', () => {
  const o = { シート名つきは動かさない: true };
  const 真値 = [
    ['=Kintai!C4', -2, '=Kintai!C4'], ['=Main!B4', -2, '=Main!B4'], ['=SUM(Kintai!C4:D4)', -2, '=SUM(Kintai!C4:D4)'],
    ["='R7'!A4", -2, "='R7'!A4"], ['=B4*2', -2, '=B2*2'], ['=LOG10(B4)', -2, '=LOG10(B2)'], ['=B3', -2, '=B1'],
  ];
  const 違う = 真値.filter(([x, r, w]) => win.shiftFormula(x, r, 0, o) !== w).map(([x, r, w]) => x + ' → ' + win.shiftFormula(x, r, 0, o) + ' 真値 ' + w);
  eq(違う.length, 0, 違う.join(' ／ '));
});
T('V1 式でない物・ずれ0 は そのまま', () => {
  eq(win.shiftFormula('A1', 1, 1), 'A1'); eq(win.shiftFormula('', 1, 1), ''); eq(win.shiftFormula(null, 1, 1), null);
  eq(win.shiftFormula('=A1', 0, 0), '=A1');
});

/* V2 本物のキー */
T('V2 Ctrl+D：=LOG10(A1) を下へ → =LOG10(A2)（前は =LOG11(A2) で #NAME?）', () => {
  reset();
  win.setCell(0, 1, '=LOG10(A1)');
  win.sel(0, 1, 1, 1);
  key('d', { ctrl: true });
  eq(F(1, 1), '=LOG10(A2)');
});
T("V2 Ctrl+R：='Q1'!A1 を右へ → ='Q1'!B1（前は 'R1' の別シート）", () => {
  reset();
  win.setCell(0, 0, "='Q1'!A1");
  win.sel(0, 0, 0, 1);
  key('r', { ctrl: true });
  eq(F(0, 1), "='Q1'!B1");
});

/* V3 写して貼る */
T('V3 B1 =SUM(A:A) を写して C3 へ貼る → =SUM(B:B)（前は 動かない）', () => {
  reset();
  win.setCell(0, 1, '=SUM(A:A)');
  win.sel(0, 1, 0, 1); win.ctxCopy();
  win.sel(2, 2, 2, 2); win.ctxPaste();
  eq(F(2, 2), '=SUM(B:B)');
});
T('V3 2セルを 左上の端の外へ ずらして貼る → 範囲ごと #REF!（推し＝1セルの COM 真値の決まり）', () => {
  reset();
  win.setCell(1, 1, '=SUM(A1:B2)'); win.setCell(1, 2, '=LOG10(A1)');
  win.sel(1, 1, 1, 2); win.ctxCopy();
  win.sel(0, 0, 0, 0); win.ctxPaste();
  eq(F(0, 0), '=SUM(#REF!)'); eq(F(0, 1), '=LOG10(#REF!)');
});

/* V4 引いて埋める（fillWithFormula） */
T("V4 fillWithFormula(['=LOG10(A1)'],2,0,1,'row') → =LOG10(A2)・=LOG10(A3)", () => {
  const g = win.fillWithFormula(['=LOG10(A1)'], 2, 0, 1, 'row');
  eq(JSON.stringify(Array.from(g)), JSON.stringify(['=LOG10(A2)', '=LOG10(A3)']));
});

/* V5 並べ替え（シート Main・A列の 1〜4 を 降順） */
function 並べ(name, 式4) {
  reset(name);
  for (let i = 0; i < 4; i++) { win.setCell(i, 0, String(i + 1)); win.setCell(i, 1, 式4[i]); }
  知らせ = [];
  win.sel(0, 0, 3, 1);
  win.sortRange('desc');
  return 知らせ.join(' ');
}
T('V5 並べ替え：自分のシート名つき・他のシート・$ は動かず、素の参照だけ動く／知らせは 2個（他のシートは数えない）', () => {
  const t = 並べ('Main', ['=Main!C1', '=Kintai!C2', '=$C$3', '=C4*2']);
  eq(F(0, 1), '=C1*2'); eq(F(1, 1), '=$C$3'); eq(F(2, 1), '=Kintai!C2'); eq(F(3, 1), '=Main!C1');
  ok(/参照を持つ式が 2個/.test(t), '知らせの数が 2 でない: ' + t);
});
T('V5 シート名の大小文字は問わない（シート main・式は =MAIN!C1）＝数える', () => {
  const t = 並べ('main', ['=MAIN!C1', '=C2', '=C3', '=C4']);
  eq(F(3, 1), '=main!C1');   /* ZENKAKU-ALL: 打った シート名は 本当の 名の 大小に 直る（実Excel COM＝tests/fixtures/zenkaku-all/out5.tsv =sh!A1 → =ＳＨ!A1） */
  ok(/参照を持つ式が 1個/.test(t), '知らせの数が 1 でない: ' + t);
});
T("V5 引用符つき ='Main'!C1 も 自分のシート＝数える／$ と自シートを両方持つ1セルは 1個", () => {
  const t = 並べ('Main', ["='Main'!C1+$C$1", '=C2', '=C3', '=C4']);
  ok(/参照を持つ式が 1個/.test(t), '知らせの数が 1 でない: ' + t);
});
T('V5 他のシートの参照だけ（=Kintai!）なら 知らせない', () => {
  const t = 並べ('Main', ['=Kintai!C1', '=Kintai!C2', '="Main!"&C3', '=C4']);
  ok(!/参照を持つ式が/.test(t), '他のシート・字の中で 知らせた: ' + t);
  eq(F(1, 1), '="Main!"&C2', '字の外の C3 は動く');
});

/* V5b 開いた本の式（v と f が違う）を並べ替える＝ずらしだけ正しく（推し＝Range.Sort の決まりから） */
T("V5b 開いた本の 3D・外の本・_xlfn. を並べ替え（推し）", () => {
  reset('Main');
  const fs4 = ["=SUM('S1:S3'!C1)", '=[1]Sheet1!C2', '=_xlfn.XLOOKUP(A3,B:B,C:C)', '=C4'];
  const d = win.sheets[win.activeSheet].data;
  for (let i = 0; i < 4; i++) { win.setCell(i, 0, String(i + 1)); d[i + ',1'] = { v: 7, f: fs4[i], d: '7' }; }
  win.sel(0, 0, 3, 1);
  win.sortRange('desc');
  eq(F(0, 1), '=C1'); eq(F(1, 1), '=_xlfn.XLOOKUP(A2,B:B,C:C)'); eq(F(2, 1), '=[1]Sheet1!C2'); eq(F(3, 1), "=SUM('S1:S3'!C1)");
});

console.log('\n  ' + pass + ' passed, ' + fail + ' failed');

if (SELF) {
  const { spawnSync } = await import('node:child_process');
  const os = await import('node:os');
  console.log('\n[self-test] わざと壊して 赤くなるかを数える（★repo は読むだけ★）');
  const BREAKS = [
    ['B1 中身を前の字の置き換えに戻す（関数名・シート名もずらす）', (s) => s.replace('  return CondFormat.式をずらす(f, dRow, dCol, opt);\n}',
      "  return f.replace(/(\\$?)([A-Z]+)(\\$?)(\\d+)/g, function(m,a,c,b,r){ var n=letterToCol(c)+(a?0:dCol), w=parseInt(r,10)-1+(b?0:dRow); return (n<0||w<0)?'#REF!':a+colLetter(n)+b+(w+1); });\n}")],
    ['B2 並べ替えで シート名つきも動かす（opt を外す）', (s) => s.replace('next.f = shiftFormula(src.f, ずれ, 0, {シート名つきは動かさない:true});', 'next.f = shiftFormula(src.f, ずれ, 0);')],
    ['B3 知らせに 自分のシート名つきを数えない', (s) => s.replace('if(GridSort.hasAbsRef(src.f) || 自シート参照か(src.f, s.name)) ドル付き++;', 'if(GridSort.hasAbsRef(src.f)) ドル付き++;')],
    ['B4 引いて埋めるで ずらさない', (s) => s.replace("gen.push(axis==='row' ? shiftFormula(sV, d, 0) : shiftFormula(sV, 0, d));", 'gen.push(sV);')],
    ['B5 他のシートの参照も 数える', (s) => s.replace("if(m[0].slice(0,-1).toLowerCase()===名) return true;", 'return true;')],
  ];
  const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-shift-'));
  const orig = fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8');
  let red = 0;
  for (const [name, brk] of BREAKS) {
    const bad = brk(orig);
    if (bad === orig) { console.log('  ★置換できず★  ' + name); continue; }
    const tmpFile = path.join(TMP, 'book.html');
    fs.writeFileSync(tmpFile, bad, 'utf8');
    const env = Object.assign({}, process.env, { EXALLY_SHIFT_OVERRIDE: JSON.stringify({ 'book.html': tmpFile }) });
    const isRed = spawnSync(process.execPath, [path.join(__dirname, 'shift-formula-book.test.mjs')], { encoding: 'utf8', env }).status !== 0;
    if (isRed) { red++; console.log('  赤くなった  ' + name); } else console.log('  ★素通り★  ' + name);
  }
  try { fs.rmSync(TMP, { recursive: true, force: true }); } catch (e) { /* 検査は済んでいる */ }
  console.log('\n  ' + red + '/' + BREAKS.length + ' 通りで赤くなった');
  process.exit(red === BREAKS.length ? 0 : 1);
}

process.exit(fail ? 1 : 0);
