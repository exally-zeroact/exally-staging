/* soto-hari.test.mjs — ★外（Excel など）から 貼った 字を 元の マス通りに 割る★（2026-12-21 KIERU-2b-2x v4）
 *  ★なぜ★ 前は split(/\r?\n/)+'\t' で Alt+Enter の マス 'a\nb' が '"a'/'b"' に 割れ、下の 行を 黙って 上書きした（本番）。
 *  紙 sadame_exally_kieru2b2x_v4_2026-12-21.md。正解＝Excel に COM で 打った マス（ROUND1/2）と Chromium の 本物の html（br.json）。
 *  使い方: node tests/soto-hari.test.mjs ／ --self-test＝直しを 1つずつ 壊して（5通り）赤になるか */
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

const 一つだけ = (s, a, b) => { const n = s.split(a).length - 1; return n === 1 ? s.replace(a, b) : s; };
const 壊し方 = {
  b1_前の割り方: (h) => 一つだけ(h, 'var rows = 外の字を割る(text, _表);', "var rows = text.replace(/\\r?\\n$/, '').split(/\\r?\\n/).map(function(r){ return r.split('\\t'); });"),
  b2_囲みを何でも取る: (h) => 一つだけ(一つだけ(h, "&& /[\\t\\r\\n]/.test(s) && (!h ||", '&& (!h ||'), "&& /[\\t\\r\\n]/.test(s)) return {e:j+1,s:s};", ') return {e:j+1,s:s};'),   /* 厳しく読む と 四角に読む の 両方（片方だけだと もう片方が 拾う） */
  b3_今の読みを先に見ない: (h) => 一つだけ(h, 'var pick = 写しとして正しい(today, text) ? today :', 'var pick ='),
  b4_表を見ない: (h) => 一つだけ(h, "if (html && /<table/i.test(html)) {", 'if (false) {'),
  b5_四角の読み無し: (h) => 一つだけ(h, "(四角に読む(text, 'take') || today)", 'today'),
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
const BR = JSON.parse(fs.readFileSync(path.join(ROOT, 'tests/fixtures/soto-hari-chromium.json'), 'utf8'));

function 回す(html, 黙る) {
  let pass = 0, fail = 0;
  const T = (n, fn) => {
    try { fn(); pass++; if (!黙る) console.log('  ok   ' + n); }
    catch (e) { fail++; if (!黙る) console.log('  NG   ' + n + '\n       ' + (e && e.message)); }
  };
  const w = 開く(html, 元のgx);
  const KEEP = 'keep';
  /* 6x4 を 'keep' で 埋めて A1（または r0,c0）に 貼り、全マスを 読む */
  const 貼る = (字, 表, r0 = 0, c0 = 0) => {
    w.eval(`document.body.classList.remove('exally-locked'); switchSheet(0); sheets[0].data={}; for(var r=0;r<8;r++) for(var c=0;c<5;c++) sheets[0].data[r+','+c]={v:'${KEEP}',f:'${KEEP}',d:'${KEEP}'}; _pushGrid(0, sheets[0]); loadSheetIntoEngine(0); undoStack.length=0; redoStack.length=0; editingCell=null; selR1=${r0};selC1=${c0};selR2=${r0};selC2=${c0};`);
    const ci = w.document.getElementById('cell-input');
    const e = new w.Event('paste', { bubbles: true, cancelable: true });
    Object.defineProperty(e, 'clipboardData', { value: { getData: (t) => (t === 'text/plain' || t === 'text' ? 字 : t === 'text/html' ? (表 || '') : '') } });
    ci.dispatchEvent(e);
    return JSON.parse(w.eval(`JSON.stringify((function(){ var o=[]; for(var r=0;r<8;r++){ var a=[]; for(var c=0;c<5;c++){ var x=sheets[0].data[r+','+c]; a.push(x? (x.f!=null? String(x.f): String(x.v)) : ''); } o.push(a); } return o; })())`));
  };
  /* 期待の 行×列 だけ 書かれ、他は 'keep' のまま */
  const 見る = (got, exp, m, r0 = 0, c0 = 0) => {
    for (let r = 0; r < 8; r++) for (let c = 0; c < 5; c++) {
      const rr = r - r0, cc = c - c0;
      const want = (rr >= 0 && cc >= 0 && exp[rr] && cc < exp[rr].length) ? exp[rr][cc] : KEEP;
      eq(got[r][c], want, m + ' ' + String.fromCharCode(65 + c) + (r + 1));
    }
  };
  const R2 = '"a\nb"\tx\r\n"q"\tx"y\r\n"start\tend"\r\n"a\t\r\nb"x\t""\r\n"c\r\nd"\t"s\t""t"""\r\n"""m\nn"""\tz\r\n lead\t3\r\n';
  const R2exp = [['a\nb', 'x'], ['"q"', 'x"y'], ['"start', 'end"'], ['"a', ''], ['b"x', '""'], ['c\r\nd', 's\t"t"'], ['"m\nn"', 'z'], [' lead', '3']];
  const R1 = '"a\nb"\tx\r\nhe said "hi"\t"t\tu"\r\n"q"\t3\r\n"p\n""r"""\t\r\n"c\r\nd"\t"m\nn"\r\n"start\tend"\r\n';
  const R1exp = [['a\nb', 'x'], ['he said "hi"', 't\tu'], ['"q"', '3'], ['p\n"r"', ''], ['c\r\nd', 'm\nn'], ['"start', 'end"']];
  const tbl = (g) => '<table>' + g.map((r) => '<tr>' + r.map((c) => '<td>' + c + '</td>').join('') + '</tr>').join('') + '</table>';

  T('R1 Excel の 写し（ROUND2・html 無し＝WebKit）→ 元の 8x2', () => 見る(貼る(R2, ''), R2exp, 'R1'));
  T('R1h 同じ 字＋Chromium の 本物の html（br.json）→ 元の 8x2', () => 見る(貼る(BR.plain, BR.html), R2exp, 'R1h'));
  T('R2 ROUND1（"he said "hi""・タブの マス・"p\\n""r"""）→ 元の 6x2', () => 見る(貼る(R1, ''), R1exp, 'R2'));
  T('R3 "start\\tend" html 無し＝今と 同じ 2マス／html 1マス＝1マス／html 2マス＝2マス', () => {
    見る(貼る('"start\tend"\r\n', ''), [['"start', 'end"']], 'R3a');
    見る(貼る('"start\tend"\r\n', tbl(['start end'].map((x) => [x]))), [['start\tend']], 'R3b');
    見る(貼る('"start\tend"\r\n', tbl([['"start', 'end"']])), [['"start', 'end"']], 'R3c');
  });
  T('R4 3x2 の "a\\tb" 行＝html 無しは 今と 同じ 3列／html 2列は 2列', () => {
    const s = '"a\tb"\tc\r\n"g\th"\ti\r\n';
    見る(貼る(s, ''), [['"a', 'b"', 'c'], ['"g', 'h"', 'i']], 'R4a');
    見る(貼る(s, tbl([['a b', 'c'], ['g h', 'i']])), [['a\tb', 'c'], ['g\th', 'i']], 'R4b');
  });
  T('R5 タブの マスが 四角を 作る（"t\\tu"\\tx / y\\tz）→ 2x2', () => 見る(貼る('"t\tu"\tx\r\ny\tz\r\n', ''), [['t\tu', 'x'], ['y', 'z']], 'R5'));
  T('R6 Alt+Enter の マスを 3行目に 貼る＝4行目は keep のまま・元に戻すは 書いた マスの 数', () => {
    const got = 貼る('"a\nb"\tx\r\n', '', 2, 0);
    見る(got, [['a\nb', 'x']], 'R6', 2, 0);
    eq(w.eval('undoStack.length'), 2, 'R6 元に戻すの 数');
    w.eval('doUndo(); doUndo();');
    eq(w.eval("sheets[0].data['2,0'].f"), KEEP, 'R6 戻した A3');
  });
  T('R7 単独の \\r は 今と 同じ（マスの 中）', () => 見る(貼る('a\rb\tc', ''), [['a\rb', 'c']], 'R7'));
  T('R8 閉じない " は 字のまま（今と 同じ）', () => 見る(貼る('"abc\tdef\r\nghi', ''), [['"abc', 'def'], ['ghi']], 'R8'));
  T('R9 " の 無い 字は 今と 同じ・短い 行を 埋めない', () => {
    見る(貼る('1\t2\r\n3\t4\r\n', ''), [['1', '2'], ['3', '4']], 'R9a');
    見る(貼る('a\tb\tc\r\nd\r\n', ''), [['a', 'b', 'c'], ['d']], 'R9b');
  });
  T('R10 1列の Alt+Enter・LF だけの 字（メモ帳・Sheets）は 今と 同じ', () => {
    見る(貼る('"a\nb"\r\n"c"\r\n', ''), [['a\nb'], ['"c"']], 'R10a');
    見る(貼る('"a\nb"\tc\n', ''), [['"a'], ['b"', 'c']], 'R10b');
  });
  T('R11 html の 表と 合わない 時は 表の 外へ 書かない（taiketsu S1）', () => {
    見る(貼る('"\rx"""\t"\r\n "\"\"\tx"a\r\n'.replace(/\\"/g, '"'), tbl([['p', 'q'], ['r', 's']])), null || [['"\rx"""', '"'], [' """', 'x"a']], 'R11');
  });
  T('R12 2万行の Alt+Enter（html 無し）を 2秒 以内', () => {
    let big = ''; for (let r = 0; r < 20000; r++) big += '"x\ny"\t' + r + '\r\n';
    const a = html.indexOf('  function 外の字を割る('), b = html.indexOf('  // 外部クリップボードからの貼り付け対応');
    if (a < 0 || b < a) throw new Error('R12 book.html に 外の字を割る が 無い');
    w.eval(html.slice(a, b) + ';window.__割る=外の字を割る;');
    const t0 = Date.now(); const g = w.__割る(big, ''); const ms = Date.now() - t0;
    eq(g.length + 'x' + g[0].length + ' ' + g[19999][0], '20000x2 x\ny', 'R12 形'); if (ms > 2000) throw new Error('R12 ' + ms + 'ms');
  });
  return { pass, fail };
}

if (process.argv.includes('--self-test')) {
  console.log('\n[soto-hari --self-test] ★直しを 1つずつ 壊すと 赤になるか★');
  let 空振り = 0;
  for (const [名, 壊] of Object.entries(壊し方)) {
    const h = 壊(元のhtml);
    if (h === 元のhtml) { console.log('  ✗ ' + 名 + ': 壊す所が 見つからない（壊せていない）'); 空振り++; continue; }
    const r = 回す(h, true);
    if (r.fail) console.log('  ✓ ' + 名 + ': 赤 ' + r.fail); else { console.log('  ✗ ' + 名 + ': 壊しても 緑＝空振り'); 空振り++; }
  }
  process.exit(空振り ? 1 : 0);
}
console.log('[soto-hari] 外から 貼った 字を 元の マス通りに 割る');
const r = 回す(元のhtml, false);
console.log('  ' + r.pass + ' ok / ' + r.fail + ' NG');
process.exit(r.fail ? 1 : 0);
