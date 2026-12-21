/* apos-hozon.test.mjs — ★打った 頭の ' は Excel と 同じ「字の 印」・外から 貼った "=" と "'001" は 字の まま★（2026-12-21 KIERU-2b-2x-c2）
 *  ★なぜ★ 打った '001 を 保存すると ファイルに "'001" と 書かれ、開き直すと '001 と 出た（Excel は 001）。
 *   外から 貼った "=" は マスが 空に なり、"'001" は 001 に なった（Excel は "=" "'001" の まま）。
 *  ★答え★＝実Excel COM（apos.xlsx の sst・s1.ps1・s4.ps1）。うちの コードを 答えに しない。
 *  印 cell.頭印 は 打つ 道（_打つ）・外の 貼り付け・その やり直し だけが 付ける。他の 道は 今まで 通りに 保存（U1）。
 *  紙 sadame_exally_kieru2b2x_c2 v4 ＋ _shiken v4。
 *  使い方: node tests/apos-hozon.test.mjs ／ --self-test＝直しを 1つずつ 壊して 赤になるか */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createRequire } from 'node:module';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const require_ = createRequire(path.join(ROOT, 'package.json'));
let JSDOM;
try { ({ JSDOM } = require_('jsdom')); }
catch { console.log('★jsdomが入っていません（SKIPを緑と呼ばない）。npm ci してください。'); process.exit(1); }
const XLSX = require_(path.join(ROOT, 'lib/xlsx.full.min.js'));

const 元 = {
  html: fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8'),
  gx: fs.readFileSync(path.join(ROOT, 'lib/grid-xlsx.js'), 'utf8'),
  bo: fs.readFileSync(path.join(ROOT, 'js/book-open.js'), 'utf8'),
};
const エンジン = fs.readFileSync(path.join(ROOT, 'exally-formula.js'), 'utf8');
const 見本 = fs.readFileSync(path.join(ROOT, 'tests/fixtures/apos-hozon/apos-hiraku2.xlsx'));

/* ★壊し方★＝直しを 1つずつ 外す。当たらなければ 壊せていない＝その場で 落とす */
const 一つだけ = (s, a, b, 名) => { const n = s.split(a).length - 1; if (n !== 1) throw new Error('壊し方が 当たらない: ' + 名 + '（' + n + '）'); return s.replace(a, b); };
const 壊し方 = {
  valueOfの外し: { bo: (s) => 一つだけ(s, 'if (頭印のマスか(cell)) return cell.v.slice(1);', '', 'valueOf'), 赤: ['H2'] },
  字のマスかの印: { bo: (s) => 一つだけ(s, '    if (頭印のマスか(cell)) return true;', '', '字のマスか'), 赤: ['H2', 'H6'] },
  字のマスかの順: { bo: (s) => 一つだけ(一つだけ(s, '    if (頭印のマスか(cell)) return true;', '', '順1'),
    "    if (Object.prototype.hasOwnProperty.call(cell, '_元の誤り')) return false;\n    if (cell.d字) return true;",
    "    if (Object.prototype.hasOwnProperty.call(cell, '_元の誤り')) return false;\n    if (頭印のマスか(cell)) return true;\n    if (cell.d字) return true;", '順2'), 赤: ['H6'] },
  新しい本の保存: { gx: (s) => 一つだけ(s, '} else if (頭印のマスか(cell)) {', '} else if (false) {', 'gx'), 赤: ['H1'] },
  setCellの印: { html: (s) => 一つだけ(s, 'if (_頭印) next.頭印 = true; else delete next.頭印;', 'delete next.頭印;', 'setCell'), 赤: ['H1', 'H2', 'U2'] },
  打つの印: { html: (s) => 一つだけ(s, "  if (typeof v === 'string' && (v.charAt(0) === \"'\" || v.charAt(0) === '＇')) 頭印で入れる(r,c,v);\n  else setCell(r,c,v);", '  setCell(r,c,v);', '打つ'), 赤: ['H1', 'H2', 'U2'] },
  やり直しの印: { html: (s) => 一つだけ(s, 'else if(op.new頭印) 頭印で入れる(', 'else if(false) 頭印で入れる(', 'redo'), 赤: ['U1'] },
  やり直しの写し: { html: (s) => 一つだけ(s, ', old頭印:op.old頭印, new頭印:op.new頭印, 列名替え', ', 列名替え', 'redo 写し'), 赤: ['U1'] },
  取り消しの印: { html: (s) => 一つだけ(s, "if(op.old頭印) _戻す.頭印 = true; else delete _戻す.頭印;", '', 'undo'), 赤: ['U1'] },
  貼り付けの決まり: { html: (s) => 一つだけ(s, "s === '=' || s === '＝' || s.charAt(0) === \"'\" || s.charAt(0) === '＇'", 'false', 'paste'), 赤: ['P1', 'P2', 'P3', 'P4'] },
};

const CANVAS_STUB = `(function(){var noop=function(){};var ctx=new Proxy({},{get:function(t,k){if(k==='measureText')return function(){return{width:40};};if(k==='canvas')return{width:800,height:600};if(k==='getImageData')return function(){return{data:[]};};if(k==='createLinearGradient'||k==='createPattern')return function(){return{addColorStop:noop};};return noop;}});HTMLCanvasElement.prototype.getContext=function(){return ctx;};})();`;
function 開く(src) {
  const html = src.html;
  const dom = new JSDOM(html.replace(/<script[\s\S]*?<\/script>/g, ''), {
    runScripts: 'dangerously', url: 'http://localhost/', pretendToBeVisual: true,
    beforeParse(w) {
      w.fetch = () => Promise.reject(new Error('no net')); w.scrollTo = () => {}; w.alert = () => {}; w.confirm = () => true;
      w.matchMedia = w.matchMedia || (() => ({ matches: false, addListener() {}, removeListener() {}, addEventListener() {}, removeEventListener() {} }));
      w.requestAnimationFrame = (cb) => setTimeout(() => cb(Date.now()), 0); w.cancelAnimationFrame = () => {};
      w.console = { log() {}, info() {}, warn() {}, error() {}, debug() {} };
      w.eval(CANVAS_STUB);
      if (globalThis.DecompressionStream) { w.DecompressionStream = globalThis.DecompressionStream; w.CompressionStream = globalThis.CompressionStream; w.Response = globalThis.Response; w.ReadableStream = globalThis.ReadableStream; }
    },
  });
  const win = dom.window, doc = win.document;
  const inject = (code) => { const el = doc.createElement('script'); el.textContent = code; doc.body.appendChild(el); };
  for (const s of [...html.matchAll(/<script src="([^"]+)"><\/script>/g)].map((m) => m[1].split('?')[0]).filter((s) => !/^https?:/.test(s))) {
    const p = path.join(ROOT, s);
    if (s === 'exally-formula.js') { inject(エンジン); continue; }
    if (s === 'lib/grid-xlsx.js') { inject(src.gx); continue; }
    if (s === 'js/book-open.js') continue;
    if (fs.existsSync(p)) { try { inject(fs.readFileSync(p, 'utf8')); } catch (e) { /* 続ける */ } }
  }
  for (const m of html.matchAll(/<script(?![^>]*\ssrc=)[^>]*>([\s\S]*?)<\/script>/g)) { try { inject(m[1]); } catch (e) { /* 続ける */ } }
  try { doc.dispatchEvent(new win.Event('DOMContentLoaded', { bubbles: true })); } catch (e) { /* 続ける */ }
  try { win.dispatchEvent(new win.Event('load')); } catch (e) { /* 続ける */ }
  doc.body.classList.remove('exally-locked');
  for (const f of ['lib/xlsx.full.min.js', 'lib/xlsx-io.js', 'lib/zip-surgeon.js', 'lib/xlsx-edit.js', 'lib/xlsb-edit.js', 'lib/table-refs.js']) {
    const p = path.join(ROOT, f); if (fs.existsSync(p)) inject(fs.readFileSync(p, 'utf8'));
  }
  inject(src.bo);
  return win;
}

const eq = (a, b, m) => { if (String(a) !== String(b)) throw new Error((m ? m + ': ' : '') + '期待=' + JSON.stringify(b) + ' 実際=' + JSON.stringify(a)); };
const fakeFile = (name, b) => ({ name, arrayBuffer: () => Promise.resolve(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)) });
const 読み戻す = (bytes) => { const wb = XLSX.read(bytes, { type: 'array', cellDates: false }); return wb.Sheets[wb.SheetNames[0]]; };

async function 回す(src, 黙る) {
  const w = 開く(src);
  const doc = w.document, ci = doc.getElementById('cell-input');
  const マス = (r, c) => JSON.parse(w.eval(`JSON.stringify(sheets[activeSheet].data['${r},${c}']||null)`));
  const 新しい本 = () => w.eval("if(editingCell) cancelEdit(); BookOpen.reset(); sheets.length=1; sheets[0]={name:'Sheet1',data:{},colW:{},rowH:{}}; activeSheet=0; _pushGrid(0, sheets[0]); loadSheetIntoEngine(0); undoStack.length=0; redoStack.length=0; copyBuffer=null;");
  const 選ぶ = (r1, c1, r2 = r1, c2 = c1) => w.eval(`selR1=${r1};selC1=${c1};selR2=${r2};selC2=${c2};`);
  const 打って確定 = (r, c, 字) => { 選ぶ(r, c); w.startEdit(r, c); ci.value = 字; w.commitEdit(); };
  const 貼る = (r, c, 字) => { 選ぶ(r, c); const e = new w.Event('paste', { bubbles: true, cancelable: true }); Object.defineProperty(e, 'clipboardData', { value: { getData: (t) => (t === 'text/plain' || t === 'text' ? 字 : '') } }); ci.dispatchEvent(e); };
  const 答え = (r, c) => w.eval(`(function(){ loadSheetIntoEngine(activeSheet); var x=hf.getCellValue({sheet:_hfSid(activeSheet),row:${r},col:${c}}); return typeof x==='object'&&x?String(x.value||x.type):String(x); })()`);
  const 保存 = () => JSON.parse(w.eval(`JSON.stringify(GridXlsx.gridToBook([sheets[0]]).sheets[0].cells)`));
  const 開いた本 = async (bytes) => {
    w.eval('BookOpen.reset();');
    const r = await w.BookOpen.openFile(fakeFile('a.xlsx', bytes));
    w.sheets = r.sheets; w.activeSheet = 0; w._engineLoaded = {}; w._editedCells = {};
    w.initFormulaEngine(r.sheets.map((s) => s.name));
    for (let i = 0; i < r.sheets.length; i++) w.loadSheetIntoEngine(i);
    w.eval('undoStack.length=0; redoStack.length=0;');
  };
  const 開いて保存 = async () => { const res = await w.BookOpen.saveOpened(w.sheets); return 読み戻す(res.bytes || res); };

  let pass = 0, fail = 0; const 赤 = new Set();
  async function T(名, fn) {
    try { await fn(); pass++; if (!黙る) console.log('  ✓ ' + 名); }
    catch (e) { fail++; 赤.add(名.split(' ')[0]); if (!黙る) console.log('  ✗ ' + 名 + '\n      ' + e.message); }
  }

  await T('P1 外から "=" を "x" の 上に 貼る ⇒ "=" の まま（空に ならない・LEN 1）＝Excel s4', async () => {
    新しい本(); 打って確定(0, 0, 'x'); 貼る(0, 0, '=');
    eq(マス(0, 0).d, '=', 'd'); eq(マス(0, 0).頭印, true, '印');
    打って確定(0, 2, '=LEN(A1)'); eq(マス(0, 2).d, '1', 'LEN');
    const o = 保存(); eq(o.A1.t, 's', '型'); eq(o.A1.v, '=', '保存');
  });
  await T("P2 外から \"'001\" を 貼る ⇒ \"'001\" の まま（保存も \"'001\"）", async () => {
    新しい本(); 貼る(0, 0, "'001");
    eq(マス(0, 0).d, "'001", 'd'); const o = 保存(); eq(o.A1.t, 's', '型'); eq(o.A1.v, "'001", '保存');
  });
  await T("P3 外から \"'\" を 貼る ⇒ \"'\" の まま", async () => {
    新しい本(); 貼る(0, 0, "'");
    eq(マス(0, 0).d, "'", 'd'); const o = 保存(); eq(o.A1.v, "'", '保存');
  });
  await T("P4 外から 1行 \"=\\t'001\\tabc\" ⇒ A1 \"=\"・B1 \"'001\"・C1 abc", async () => {
    新しい本(); 貼る(0, 0, "=\t'001\tabc");
    eq(マス(0, 0).d, '=', 'A1'); eq(マス(0, 1).d, "'001", 'B1'); eq(マス(0, 2).d, 'abc', 'C1'); eq(!!マス(0, 2).頭印, false, 'C1 印なし');
    const o = 保存(); eq(o.A1.v, '=', 'A1 保存'); eq(o.B1.v, "'001", 'B1 保存'); eq(o.C1.v, 'abc', 'C1 保存');
  });
  await T('P5 P1 を 取り消す ⇒ "x"・やり直す ⇒ "="', async () => {
    新しい本(); 打って確定(0, 0, 'x'); 貼る(0, 0, '=');
    w.doUndo(); eq(マス(0, 0).d, 'x', '取り消し'); eq(!!マス(0, 0).頭印, false, '取り消しの 印');
    w.doRedo(); eq(マス(0, 0).d, '=', 'やり直し'); eq(マス(0, 0).頭印, true, 'やり直しの 印'); eq(保存().A1.v, '=', '保存');
  });
  await T('P6 外から "=1+2" は 式（3）・"001" は 数 1（今の まま）', async () => {
    新しい本(); 貼る(0, 0, '=1+2'); 貼る(1, 0, '001');
    eq(マス(0, 0).d, '3', '=1+2'); eq(マス(1, 0).d, '1', '001'); eq(!!マス(0, 0).頭印 || !!マス(1, 0).頭印, false, '印なし');
  });

  await T("U1 写す・値貼り・置換・並べ替え・取り消し／やり直し と 印（写す 道は 印を 付けない＝今まで 通り）", async () => {
    新しい本();
    w.eval(`setCell(0,0,"'abc");`);   /* 印の 無い 書き手（レシピ等）＝今まで 通り */
    選ぶ(0, 0, 1, 0); w.fillFromEdge('down'); eq(!!マス(1, 0).頭印, false, 'Ctrl+D の 印');
    選ぶ(0, 0); w.eval('ctxCopy()'); 選ぶ(2, 0); w.eval('ctxPaste()'); eq(!!マス(2, 0).頭印, false, '貼り付けの 印');
    選ぶ(3, 0); w.eval('ctxPasteValue()'); eq(!!マス(3, 0).頭印, false, '値貼りの 印');
    打って確定(4, 0, `="'"&"abc"`); 選ぶ(4, 0); w.eval('ctxCopy()'); 選ぶ(5, 0); w.eval('ctxPasteValue()'); eq(!!マス(5, 0).頭印, false, '式の 答えの 値貼り');
    w.eval(`setCell(6,0,"zz");`); w.eval(`document.getElementById('findWhat').value='zz'; document.getElementById('findTo').value="'q"; replaceAll();`);
    eq(!!マス(6, 0).頭印, false, '置換の 印');
    const o = 保存();
    for (const a of ['A1', 'A2', 'A3']) { eq(o[a].t, 's', a + ' 型'); eq(o[a].v, "'abc", a + ' 今の まま'); }
    eq(o.A4.v, 'abc', 'A4 値貼りは 画面の 字（今の まま・414c38ac も 同じ）');
    /* 打った '001 を 写す ⇒ 写し先は 印なし（今の まま "'001"） */
    打って確定(0, 1, "'001"); 選ぶ(0, 1); w.eval('ctxCopy()'); 選ぶ(1, 1); w.eval('ctxPaste()');
    eq(!!マス(1, 1).頭印, false, '打った 物の 写し'); eq(保存().B2.v, "'001", 'B2 今の まま'); eq(保存().B1.v, '001', 'B1 打った 物');
    /* 取り消し・やり直し（11553 の やり直しの 写しが old頭印/new頭印 を 載せる） */
    新しい本(); 打って確定(0, 0, "'001");
    w.doUndo(); eq(マス(0, 0), null, '取り消し');
    w.doRedo(); eq(マス(0, 0).頭印, true, 'やり直しの 印'); eq(保存().A1.v, '001', 'やり直しの 保存');
    eq(w.eval('undoStack[undoStack.length-1].new頭印'), true, 'やり直しの 写しの new頭印');
    w.doUndo(); w.doRedo(); eq(マス(0, 0).頭印, true, '↩↪ 2回目');
    /* 上書きの 取り消しは 前の 印に 戻す */
    打って確定(0, 0, 'abc'); eq(!!マス(0, 0).頭印, false, '上書きで 印が 消える');
    w.doUndo(); eq(マス(0, 0).頭印, true, '取り消しで 印が 戻る'); eq(保存().A1.v, '001', '戻した 保存');
    /* 並べ替え＝マスごと 動く（印も） */
    新しい本(); 打って確定(0, 0, 'b'); 打って確定(1, 0, "'001"); 選ぶ(0, 0, 1, 0); w.sortRange('desc');
    const 印のある行 = [0, 1].filter((r) => マス(r, 0) && マス(r, 0).頭印);
    eq(印のある行.length, 1, '印は 1つ'); eq(マス(印のある行[0], 0).v, "'001", '印は 打った マスと 一緒');
  });
  await T("U2 _打つ（commitEdit）は 印を 付け・setCell だけ では 付けない", async () => {
    新しい本(); 打って確定(0, 0, "'001"); eq(マス(0, 0).頭印, true, 'commitEdit');
    w.eval(`setCell(1,0,"'001");`); eq(!!マス(1, 0).頭印, false, 'setCell');
    打って確定(2, 0, '＇001'); eq(マス(2, 0).頭印, true, '全角の ＇');
  });

  /* 答え＝実Excel の 打って 保存（apos.xlsx の sst・全部 t:s） */
  const 打つ字 = ["'001", "''001", "'=", "'=1+2", "'123", "'1,234", "'2026/1/2", "'TRUE"];
  const Excel = ['001', "'001", '=', '=1+2', '123', '1,234', '2026/1/2', 'TRUE'];
  await T('H1 新しい 本に 8通り 打って 保存 ⇒ Excel の 字（全部 t:s）', async () => {
    新しい本(); 打つ字.forEach((s, i) => 打って確定(i, 0, s));
    const o = 保存();
    Excel.forEach((x, i) => { const a = 'A' + (i + 1); eq(o[a] && o[a].t, 's', a + ' 型'); eq(o[a].v, x, a + ' ' + 打つ字[i]); });
  });
  await T('H2 開いた 本（apos-hiraku2.xlsx）の A5〜A12 に 8通り 打って 保存 ⇒ 8つ 全部 書かれ Excel の 字（数・日付に ならない）', async () => {
    await 開いた本(見本);
    打つ字.forEach((s, i) => 打って確定(4 + i, 0, s));
    const ch = w.BookOpen.changedCells(w.sheets[0]);
    eq(打つ字.filter((_, i) => Object.prototype.hasOwnProperty.call(ch, (4 + i) + ',0')).length, 8, '変わった 鍵 ' + JSON.stringify(ch));
    const ws = await 開いて保存();
    Excel.forEach((x, i) => { const a = 'A' + (5 + i); eq(ws[a] && ws[a].t, 's', a + ' 型 ' + 打つ字[i]); eq(ws[a].v, x, a + ' ' + 打つ字[i]); });
  });
  await T("H3 開いた 本の A2 abc に ' だけ 打つ ⇒ 空（abc が 残らない）", async () => {
    await 開いた本(見本); 打って確定(1, 0, "'");
    const ws = await 開いて保存(); eq(ws.A2 === undefined || ws.A2.v === '' || ws.A2.v === undefined ? 'empty' : JSON.stringify(ws.A2), 'empty', 'A2');
  });
  await T("H4 開いた 本の A3（ファイルの 字 'abc）は 触らない ⇒ \"'abc\" の まま", async () => {
    await 開いた本(見本); 打って確定(0, 0, 'y');
    const ws = await 開いて保存(); eq(ws.A3.t, 's', '型'); eq(ws.A3.v, "'abc", 'A3'); eq(ws.A1.v, 'y', 'A1');
  });
  await T('H5 打った 1,234・2026/1/2・001 は 今の まま 数', async () => {
    await 開いた本(見本); 打って確定(0, 2, '1,234'); 打って確定(1, 2, '2026/1/2'); 打って確定(2, 2, '001');
    const ws = await 開いて保存();
    eq(ws.C1.t, 'n', 'C1 型'); eq(ws.C1.v, 1234, 'C1'); eq(ws.C2.t, 'n', 'C2 型'); eq(ws.C2.v, 46024, 'C2'); eq(ws.C3.t, 'n', 'C3 型'); eq(ws.C3.v, 1, 'C3');
  });
  await T("H6 開いた 一覧外の 誤り（#GETTING_DATA）に '123 を 打つ ⇒ 字 \"123\"（数で 書かない・T1）", async () => {
    const ws0 = { '!ref': 'A1:A2', A1: { t: 'e', v: 43, w: '#GETTING_DATA' }, A2: { t: 'n', v: 5 } };
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws0, 'S');
    await 開いた本(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })));
    eq(マス(0, 0)._元の誤り, '#GETTING_DATA', '元の誤り');
    打って確定(0, 0, "'123");
    const ws = await 開いて保存(); eq(ws.A1.t, 's', 'A1 型'); eq(ws.A1.v, '123', 'A1'); eq(ws.A2.v, 5, 'A2');
  });
  return { pass, fail, 赤 };
}

if (process.argv.includes('--self-test')) {
  console.log('\n[apos-hozon --self-test] ★直しを 1つずつ 壊すと 名指しの 場合が 赤になるか★');
  let bad = 0;
  for (const [名, b] of Object.entries(壊し方)) {
    const src = { html: b.html ? b.html(元.html) : 元.html, gx: b.gx ? b.gx(元.gx) : 元.gx, bo: b.bo ? b.bo(元.bo) : 元.bo };
    const r = await 回す(src, true);
    const 抜け = b.赤.filter((x) => !r.赤.has(x));
    if (抜け.length) { bad++; console.log('  ✗ ' + 名 + ' を 壊しても 赤に ならない: ' + 抜け.join(' ') + '（赤=' + [...r.赤].join(' ') + '）'); }
    else console.log('  ✓ ' + 名 + ' ⇒ 赤 ' + [...r.赤].join(' '));
  }
  console.log(bad ? `\n★self-test ${bad} 件 壊せていない★` : '\nself-test 全部 赤になった');
  process.exit(bad ? 1 : 0);
}
console.log('[apos-hozon] 打った 頭の \' と 外の 貼り付け（実Excel COM が 答え）');
const r = await 回す(元, false);
console.log(`\n${r.pass} 通り / ${r.fail} 落ち`);
process.exit(r.fail ? 1 : 0);
