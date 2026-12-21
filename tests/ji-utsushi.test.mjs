/* ji-utsushi.test.mjs — ★字の マス（d字・ファイルの '002'）を 写しても 字のまま（実Excel と 同じ）★（2026-12-19 c0b-copy）
 *  ★なぜ★ Ctrl+D・Ctrl+R・貼り付け・値の貼り付け・置換・フォームの 行詰めが 字を setCell に そのまま 渡し、
 *   '002' が 数 2 に なった（d字 が 落ちた）。実Excel（COM 実測 truth3/4.ps1）は 字 '002' のまま。
 *   置換は General の 字は 字のまま、'@' の マスは 数（実Excel RP1/RP3）。
 *  紙 sadame_exally_c0b_copy_2026-12-19.md v2（C1〜C11）。引っぱり・'=' の 字・=TEXT の 値貼りは 今のまま（別件）。
 *  使い方: node tests/ji-utsushi.test.mjs ／ --self-test＝直しを 1つずつ 壊して（4通り）赤になるか */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createRequire } from 'node:module';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const require_ = createRequire(path.join(ROOT, 'package.json'));
let JSDOM;
try { ({ JSDOM } = require_('jsdom')); }
catch { console.log('★jsdomが入っていません（SKIPを緑と呼ばない）。npm ci してください。'); process.exit(1); }

const 元のhtml = fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8');
const 元のエンジン = fs.readFileSync(path.join(ROOT, 'exally-formula.js'), 'utf8');
const 元のgx = fs.readFileSync(path.join(ROOT, 'lib/grid-xlsx.js'), 'utf8');

/* ★壊し方★＝直しを 1つずつ 外す。★当たらなければ 壊せていない＝その場で 落とす★ */
const 一つだけ = (s, a, b) => { const n = s.split(a).length - 1; return n === 1 ? s.replace(a, b) : s; };
const 壊し方 = {
  setCellの決め: { html: (h) => 一つだけ(h, 'var _字のまま = typeof _字で入れる!==\'undefined\' && _字で入れる && ', 'var _字のまま = false && ') },
  字s: { html: (h) => 一つだけ(h, '字s:字s,写せない', '字s:null,写せない') },   /* ★KIERU-2b-2★ 割れる は 無くなった（表で 貼る＝位置が ずれない） */
  新しい本の保存: { gx: (g) => 一つだけ(g, '} else if (cell.d字 && typeof cell.v', '} else if (false && cell.d字 && typeof cell.v') },
  やり直しの印: { html: (h) => 一つだけ(h, 'if(op.new字) 字で写す(', 'if(false) 字で写す(') },
};

const CANVAS_STUB = `(function(){var noop=function(){};var ctx=new Proxy({},{get:function(t,k){if(k==='measureText')return function(){return{width:40};};if(k==='canvas')return{width:800,height:600};if(k==='getImageData')return function(){return{data:[]};};if(k==='createLinearGradient'||k==='createPattern')return function(){return{addColorStop:noop};};return noop;}});HTMLCanvasElement.prototype.getContext=function(){return ctx;};})();`;
function 開く(html, gx) {
  const dom = new JSDOM(html.replace(/<script[\s\S]*?<\/script>/g, ''), {
    runScripts: 'dangerously', url: 'http://localhost/', pretendToBeVisual: true,
    beforeParse(w) {
      w.fetch = () => Promise.reject(new Error('no net')); w.scrollTo = () => {}; w.alert = () => {}; w.confirm = () => true;
      w.matchMedia = w.matchMedia || (() => ({ matches: false, addListener() {}, removeListener() {}, addEventListener() {}, removeEventListener() {} }));
      w.requestAnimationFrame = (cb) => setTimeout(() => cb(Date.now()), 0); w.cancelAnimationFrame = () => {};
      w.console = { log() {}, info() {}, warn() {}, error() {}, debug() {} };
      w.eval(CANVAS_STUB);
    },
  });
  const win = dom.window, doc = win.document;
  const inject = (code) => { const el = doc.createElement('script'); el.textContent = code; doc.body.appendChild(el); };
  for (const src of [...html.matchAll(/<script src="([^"]+)"><\/script>/g)].map((m) => m[1].split('?')[0]).filter((s) => !/^https?:/.test(s))) {
    const p = path.join(ROOT, src);
    if (src === 'exally-formula.js') { inject(元のエンジン); continue; }
    if (src === 'lib/grid-xlsx.js') { inject(gx); continue; }
    if (fs.existsSync(p)) { try { inject(fs.readFileSync(p, 'utf8')); } catch (e) { /* 続ける */ } }
  }
  for (const m of html.matchAll(/<script(?![^>]*\ssrc=)[^>]*>([\s\S]*?)<\/script>/g)) { try { inject(m[1]); } catch (e) { /* 続ける */ } }
  /* ★book-open.js は 後で 読む 道（script src に 無い）＝保存の 決め（C9）の 為に 読む★ */
  if (!win.BookOpen) inject(fs.readFileSync(path.join(ROOT, 'js/book-open.js'), 'utf8'));
  try { doc.dispatchEvent(new win.Event('DOMContentLoaded', { bubbles: true })); } catch (e) { /* 続ける */ }
  try { win.dispatchEvent(new win.Event('load')); } catch (e) { /* 続ける */ }
  return win;
}
const eq = (a, b, m) => { if (String(a) !== String(b)) throw new Error((m ? m + ': ' : '') + '期待=' + JSON.stringify(b) + ' 実際=' + JSON.stringify(a)); };
const マス = (w, r, c) => JSON.parse(w.eval(`JSON.stringify(sheets[0].data['${r},${c}']||{})`));
const 打つ = (w, r, c, v) => w.eval(`switchSheet(0); setCell(${r},${c},${JSON.stringify(v)}); loadSheetIntoEngine(0);`);
const hfv = (w, r, c) => w.eval(`JSON.stringify(hf.getCellValue({sheet:0,row:${r},col:${c}}))`);
/* ファイルから 開いた 字の マス（book-open.js は c.t==='s' に d字 を 付ける）を 置く */
const 置く = (w, cells) => w.eval(`switchSheet(0); sheets[0].data={}; ${cells.map(([r, c, x]) => `sheets[0].data['${r},${c}']=${JSON.stringify(x)};`).join('')} _pushGrid(0, sheets[0]); loadSheetIntoEngine(0); undoStack.length=0; redoStack.length=0;`);
const 字 = (v) => ({ v, f: v, d: v, d字: true });
const 選ぶ = (w, r1, c1, r2, c2) => w.eval(`selR1=${r1};selC1=${c1};selR2=${r2};selC2=${c2};`);
const 字のまま = (w, r, c, v, m) => { const x = マス(w, r, c); eq(x.d, v, m + ' の d'); eq(!!x.d字, true, m + ' の d字'); eq(x.numFmt === undefined || x.numFmt === '@' ? 'ok' : x.numFmt, 'ok', m + ' に 書式を 付けない'); };
const 数 = (w, r, c, v, m) => { const x = マス(w, r, c); eq(x.d, v, m + ' の d'); eq(!!x.d字, false, m + ' の d字'); };

/* 答えを 確かめる＝台（=A2+1・SUM・ISTEXT）と HF（=SORT の 溢れ）の 両方 */
function 計算も字(w, r, c, m) {
  const a = (c === 0 ? 'A' : 'B') + (r + 1);
  打つ(w, 0, 5, `=SUM(${a})`); eq(マス(w, 0, 5).d, '0', m + ' SUM');
  打つ(w, 1, 5, `=ISTEXT(${a})`); eq(マス(w, 1, 5).d, 'TRUE', m + ' ISTEXT');
  打つ(w, 2, 5, `=${a}+1`); eq(マス(w, 2, 5).d, '3', m + ' +1（台）');
  打つ(w, 3, 5, `=SORT(${a}:${a}+1)`); eq(マス(w, 3, 5).d, '3', m + ' +1（HF の 溢れ）');
  eq(hfv(w, r, c), '"002"', m + ' HF の 中身');
}

function 回す(html, gx, 黙る) {
  let pass = 0, fail = 0;
  const T = (n, fn) => {
    try { fn(); pass++; if (!黙る) console.log('  ok   ' + n); }
    catch (e) { fail++; if (!黙る) console.log('  NG   ' + n + '\n       ' + (e && e.message)); }
  };
  const w = 開く(html, gx);

  T('C1 Ctrl+D の 字 \'002\' は 字のまま（General も \'@\' も）・計算も 字（台・HF）', () => {
    置く(w, [[0, 0, 字('002')], [0, 1, 字('002')], [1, 1, { v: '', f: '', d: '', numFmt: '@' }]]);
    選ぶ(w, 0, 0, 1, 1); w.eval(`fillFromEdge('down')`);
    字のまま(w, 1, 0, '002', 'A2'); 字のまま(w, 1, 1, '002', 'B2（@）');
    計算も字(w, 1, 0, 'A2');
  });
  T('C1 Ctrl+R の 字 \'002\' は 字のまま・\'2026/8/1\' の 字も 字のまま（日付に しない）', () => {
    置く(w, [[0, 0, 字('002')], [1, 0, 字('2026/8/1')]]);
    選ぶ(w, 0, 0, 1, 1); w.eval(`fillFromEdge('right')`);
    字のまま(w, 0, 1, '002', 'B1'); 字のまま(w, 1, 1, '2026/8/1', 'B2');
    計算も字(w, 0, 1, 'B1');
  });
  T('C2 貼り付けと 値の 貼り付けの 字は 字のまま（1マス・何マスも）', () => {
    置く(w, [[0, 0, 字('002')], [0, 1, 字('005')], [0, 2, { v: 7, f: '7', d: '7' }]]);
    選ぶ(w, 0, 0, 0, 0); w.eval('ctxCopy()'); 選ぶ(w, 2, 0, 2, 0); w.eval('ctxPaste()');
    字のまま(w, 2, 0, '002', '貼った A3'); 計算も字(w, 2, 0, 'A3');
    選ぶ(w, 3, 0, 3, 0); w.eval('ctxPasteValue()'); 字のまま(w, 3, 0, '002', '値貼り A4');
    選ぶ(w, 0, 0, 0, 2); w.eval('ctxCopy()'); 選ぶ(w, 4, 0, 4, 0); w.eval('ctxPaste()');
    字のまま(w, 4, 0, '002', 'A5'); 字のまま(w, 4, 1, '005', 'B5'); 数(w, 4, 2, '7', 'C5 の 数');
    選ぶ(w, 5, 0, 5, 0); w.eval('ctxPasteValue()');
    字のまま(w, 5, 0, '002', 'A6'); 字のまま(w, 5, 1, '005', 'B6'); 数(w, 5, 2, '7', 'C6 の 数');
  });
  T('C3 引っぱり（drag）は 今のまま（別件 c0b-copy-drag）', () => {
    置く(w, [[0, 0, 字('002')]]);
    const g = w.eval(`JSON.stringify(generateFillValues(['002'],2))`);
    eq(g, '["002","002"]', '引っぱりの 値');
  });
  T('C4 置換＝General の 字は 字のまま・\'@\' は 数（実Excel RP1-4）', () => {
    置く(w, [[0, 0, 字('0x2')], [1, 0, { ...字('0x2'), numFmt: '@' }]]);
    w.eval(`document.getElementById('findWhat').value='x'; document.getElementById('findTo').value='0';`);
    選ぶ(w, 0, 0, 0, 0); w.eval('replaceOne()'); 字のまま(w, 0, 0, '002', 'General 1つ');
    選ぶ(w, 1, 0, 1, 0); w.eval('replaceOne()'); 数(w, 1, 0, '2', "'@' 1つ");
    置く(w, [[0, 0, 字('0x2')], [1, 0, { ...字('0x2'), numFmt: '@' }]]);
    w.eval('replaceAll()'); 字のまま(w, 0, 0, '002', 'General 全部'); 数(w, 1, 0, '2', "'@' 全部");
  });
  T('C5 フォームで 行を 消して 詰めても 字は 字のまま', () => {
    置く(w, [[0, 0, 字('名')], [1, 0, 字('x')], [2, 0, 字('002')], [3, 0, 字('y')]]);
    w.eval(`sel(1,0,1,0); フォームの窓を開く(); フォームで消す(); フォームを閉じる();`);
    字のまま(w, 1, 0, '002', '詰めた A2');
  });
  T('C6 数の マス 7 は どの 道も 数のまま（今と 同じ）', () => {
    置く(w, [[0, 0, { v: 7, f: '7', d: '7' }]]);
    選ぶ(w, 0, 0, 1, 0); w.eval(`fillFromEdge('down')`); 数(w, 1, 0, '7', 'Ctrl+D');
    選ぶ(w, 0, 0, 0, 1); w.eval(`fillFromEdge('right')`); 数(w, 0, 1, '7', 'Ctrl+R');
    選ぶ(w, 0, 0, 0, 0); w.eval('ctxCopy()'); 選ぶ(w, 2, 0, 2, 0); w.eval('ctxPaste()'); 数(w, 2, 0, '7', '貼り付け');
    選ぶ(w, 3, 0, 3, 0); w.eval('ctxPasteValue()'); 数(w, 3, 0, '7', '値貼り');
    eq(hfv(w, 2, 0), '7', 'HF');
  });
  T('C7 Ctrl+Z／Ctrl+Y＝前に 戻り、やり直すと また 字 \'002\'（Ctrl+D・貼り付け・全部置換）', () => {
    置く(w, [[0, 0, 字('002')], [1, 0, { v: 9, f: '9', d: '9' }]]);
    選ぶ(w, 0, 0, 1, 0); w.eval(`fillFromEdge('down')`); 字のまま(w, 1, 0, '002', 'D');
    w.eval('doUndo()'); 数(w, 1, 0, '9', 'D の 取り消し');
    w.eval('doRedo()'); 字のまま(w, 1, 0, '002', 'D の やり直し'); 計算も字(w, 1, 0, 'D の やり直し');
    w.eval('doUndo()'); w.eval('doRedo()'); 字のまま(w, 1, 0, '002', 'Z→Y 2回目');
    置く(w, [[0, 0, 字('002')]]);
    選ぶ(w, 0, 0, 0, 0); w.eval('ctxCopy()'); 選ぶ(w, 2, 0, 2, 0); w.eval('ctxPaste()');
    w.eval('doUndo()'); eq(マス(w, 2, 0).d || '', '', '貼り付けの 取り消し');
    w.eval('doRedo()'); 字のまま(w, 2, 0, '002', '貼り付けの やり直し');
    置く(w, [[0, 0, 字('0x2')]]);
    w.eval(`document.getElementById('findWhat').value='x'; document.getElementById('findTo').value='0'; replaceAll();`);
    字のまま(w, 0, 0, '002', '全部置換');
    w.eval('doUndo()'); 字のまま(w, 0, 0, '0x2', '全部置換の 取り消し');
    w.eval('doRedo()'); 字のまま(w, 0, 0, '002', '全部置換の やり直し');
  });
  T("C8 '=abc' の 字の マスを 写すのは 今のまま（別件 c0b-copy-eq）", () => {
    置く(w, [[0, 0, 字('=abc')]]);
    eq(w.eval(`写せる字か(sheets[0].data['0,0'])`), false, '写せる字か');
  });
  T('C9 .xlsb の 保存＝写した 字の マスは 書かず 1つと 数える（画面と ファイルが 黙って 違わない）', () => {
    置く(w, [[0, 0, 字('002')]]);
    選ぶ(w, 0, 0, 1, 0); w.eval(`fillFromEdge('down')`);
    eq(w.eval(`BookOpen.字のマスか(sheets[0].data['1,0'])`), true, '字のマスか');
    const n = w.eval(`(function(){ var f=function(){ return {'1,0':'002'}; }; f.字のマスか=BookOpen.字のマスか;
      var r=Hairanai.入らない物を数える([sheets[0].name], [sheets[0]], [], 'xlsb', f);
      var n=0; r.中身.forEach(function(x){ n+=x.数||0; }); return n; })()`);
    eq(n, 1, '入らない 数');
  });
  T("C10 新しい 本＝写した 字を .xlsx に 保存すると t:'s' '002'", () => {
    置く(w, [[0, 0, 字('002')]]);
    選ぶ(w, 0, 0, 1, 0); w.eval(`fillFromEdge('down')`);
    const o = JSON.parse(w.eval(`JSON.stringify(GridXlsx.gridToBook([sheets[0]]).sheets[0].cells['A2'])`));
    eq(o.t, 's', 't'); eq(o.v, '002', 'v'); eq(o.z === undefined ? 'なし' : o.z, 'なし', '日付の 書式');
  });
  /* ★KIERU-2b-2（12-21・紙 sadame_exally_kieru2b2 §3）★ 前は 改行の マスで 字s を null に して 位置の ずれを 隠した。今は 表で 貼る＝位置が ずれず 字の 印も 残る（実Excel P1〜P3） */
  T('C11 改行の 在る マスを 含む 何マスの 貼り付け＝位置が ずれず 字の 印も 残る', () => {
    置く(w, [[0, 0, 字('a\nb')], [0, 1, 字('002')], [0, 2, 字('c')]]);
    選ぶ(w, 0, 0, 0, 2); w.eval('ctxCopy()');
    eq(w.eval('copyBuffer.字s === null'), false, '字s は 残る');
    選ぶ(w, 5, 0, 5, 0); w.eval('ctxPaste()');
    字のまま(w, 5, 0, 'a\nb', 'A6'); 字のまま(w, 5, 1, '002', 'B6'); 字のまま(w, 5, 2, 'c', 'C6');
    for (let c = 0; c < 4; c++) eq(JSON.stringify(マス(w, 6, c)), '{}', '7行目 ' + c + ' は 書かない');
  });
  T('C12 改行の 在る マスを 含む 範囲の 値貼り＝\'002\' は 字のまま（前は 数 2）', () => {
    置く(w, [[0, 0, 字('a\nb')], [0, 1, 字('002')], [0, 2, 字('c')]]);
    選ぶ(w, 0, 0, 0, 2); w.eval('ctxCopy()'); 選ぶ(w, 8, 0, 8, 0); w.eval('ctxPasteValue()');
    字のまま(w, 8, 1, '002', '値貼り B9');
  });
  return { pass, fail };
}

if (process.argv.includes('--self-test')) {
  console.log('\n[ji-utsushi --self-test] ★直しを 1つずつ 壊すと 赤になるか★');
  let 空振り = 0;
  for (const [名, 壊] of Object.entries(壊し方)) {
    const h = 壊.html ? 壊.html(元のhtml) : 元のhtml, g = 壊.gx ? 壊.gx(元のgx) : 元のgx;
    if (h === 元のhtml && g === 元のgx) { console.log('  NG   壊し方「' + 名 + '」が 当たらない（形が 変わった）'); 空振り++; continue; }
    const r = 回す(h, g, true);
    if (r.fail > 0) console.log('  ok   「' + 名 + '」を壊すと 赤 ' + r.fail);
    else { console.log('  NG   「' + 名 + '」を壊しても 緑＝空振り'); 空振り++; }
  }
  console.log(空振り ? '\n★空振り ' + 空振り + '★' : '\n全部 赤になった');
  process.exit(空振り ? 1 : 0);
}
console.log('\n[ji-utsushi] 字の マスを 写しても 字のまま（c0b-copy・実Excel truth3/4）');
const r = 回す(元のhtml, 元のgx, false);
console.log('\n' + r.pass + ' ok / ' + r.fail + ' NG');
process.exit(r.fail ? 1 : 0);
