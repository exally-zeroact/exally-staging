/* zenkaku-all.test.mjs — ★全角の 字は Excel と 同じ★（2026-12-22 ZENKAKU-ALL・紙 sadame_exally_zenkaku_all_a / _b v2 ＋ _a_shiken）
 *  ★なぜ★ 前は 打った・貼った 字を 全部 半角へ 直した（ＡＢＣ商事 → ABC商事・＝ＳＨ！Ａ１ → =SH!A1 で #REF!）。
 *  ★答え★＝実Excel COM の 出力 tests/fixtures/zenkaku-all/out*.tsv の ★全行★（m*.ps1 / m*.src が 作った）。うちの コードを 答えに しない。
 *   飛ばす 行は 下の 飛ばす に 訳つきで 並べる。分かっている 違いは 違いとして 確かめる。
 *  使い方: node tests/zenkaku-all.test.mjs ／ --self-test＝直しを 1つずつ 壊して 赤になるか */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createRequire } from 'node:module';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const require_ = createRequire(path.join(ROOT, 'package.json'));
let JSDOM;
try { ({ JSDOM } = require_('jsdom')); }
catch { console.log('★jsdomが入っていません（SKIPを緑と呼ばない）。npm ci してください。'); process.exit(1); }

const 元 = {
  html: fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8'),
  sk: fs.readFileSync(path.join(ROOT, 'lib/shiki-hyou.js'), 'utf8'),
  sh: fs.readFileSync(path.join(ROOT, 'lib/shoshiki.js'), 'utf8'),
};
const エンジン = fs.readFileSync(path.join(ROOT, 'exally-formula.js'), 'utf8');
const 表 = (f) => fs.readFileSync(path.join(ROOT, 'tests/fixtures/zenkaku-all', f), 'utf8').split(/\r?\n/).filter((l) => l !== '').map((l) => l.split('\t'));

const 一つだけ = (s, a, b, 名) => { const n = s.split(a).length - 1; if (n !== 1) throw new Error('壊し方が 当たらない: ' + 名 + '（' + n + '）'); return s.replace(a, b); };
/* ★壊し方★（紙 _a_shiken の Self-test）＝赤 は 最初の 回しで 数えた 行の 名 */
const 壊し方 = {
  '§1 字の まま を 外す': { html: (s) => 一つだけ(s, 'return _全角は値か(h) ? h : v;', 'return h;', '§1'), 赤: ['O1', 'O10', 'E27'] },
  '読み手(3) を 外す': { html: (s) => 一つだけ(s, 'if(ShikiKeisan.字を数に(h, { 字を日付に: 台.字を日付に }) !== null) return true;', '', '(3)'), 赤: ['R2'] },
  '読み手(4) を 外す': { html: (s) => 一つだけ(s, "return t.indexOf('NUMBER') === 0 || t === 'BOOLEAN';", 'return false;', '(4)'), 赤: ['O14', 'O17'] },
  '字の 中を 飛ばさない': { html: (s) => 一つだけ(s, "if(c === '\\uE000'){ 出 += '\"' + 字ら[字の番++].replace(/\"/g, '\"\"') + '\"'; i++; continue; }", "if(c === '\\uE000'){ 出 += '\"' + _半角に(字ら[字の番++]).replace(/\"/g, '\"\"') + '\"'; i++; continue; }", 'quote'), 赤: ['O9'] },
  '§3 ＼ を 外す': { sh: (s) => 一つだけ(s, "if (c === '\\\\' || c === '＼')", "if (false)", '§3'), 赤: ['Q6', 'Q7'] },
  'B2 折らない': { html: (s) => 一つだけ(s, "if(sheets[i] && _名の折り(sheets[i].name) === 折){", "if(sheets[i] && sheets[i].name === 折){", 'B2'), 赤: ['S10', 'Q9'] },
  'B2 1つだけ を 見ない': { html: (s) => 一つだけ(s, 'return 数 === 1 ? 当たり : null;', 'return 当たり;', 'B2u'), 赤: ['U1'] },
  'B5 を 外す': { html: (s) => 一つだけ(s, 'if(/[［］]/.test(外) && 頭全) return v;', '', 'B5'), 赤: ['C1'] },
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
    },
  });
  const win = dom.window, doc = win.document;
  const inject = (code) => { const el = doc.createElement('script'); el.textContent = code; doc.body.appendChild(el); };
  for (const s of [...html.matchAll(/<script src="([^"]+)"><\/script>/g)].map((m) => m[1].split('?')[0]).filter((s) => !/^https?:/.test(s))) {
    const p = path.join(ROOT, s);
    if (s === 'exally-formula.js') { inject(エンジン); continue; }
    if (s === 'lib/shiki-hyou.js') { inject(src.sk); continue; }
    if (s === 'lib/shoshiki.js') { inject(src.sh); continue; }
    if (s === "js/book-open.js") continue;
    if (fs.existsSync(p)) { try { inject(fs.readFileSync(p, 'utf8')); } catch (e) { /* 続ける */ } }
  }
  for (const m of html.matchAll(/<script(?![^>]*\ssrc=)[^>]*>([\s\S]*?)<\/script>/g)) { try { inject(m[1]); } catch (e) { /* 続ける */ } }
  try { doc.dispatchEvent(new win.Event('DOMContentLoaded', { bubbles: true })); } catch (e) { /* 続ける */ }
  try { win.dispatchEvent(new win.Event('load')); } catch (e) { /* 続ける */ }
  doc.body.classList.remove('exally-locked');
  for (const f of ['lib/xlsx.full.min.js', 'lib/xlsx-io.js', 'lib/zip-surgeon.js', 'lib/xlsx-edit.js', 'lib/xlsb-edit.js', 'lib/table-refs.js', 'js/book-open.js']) {
    const p = path.join(ROOT, f); if (fs.existsSync(p)) inject(fs.readFileSync(p, 'utf8'));
  }
  return win;
}

/* ★今の 道で HF が 字に する 値の 形★（半角で 打っても 同じ・この 件の 外）＝持つ 字が 半角か だけ 見る */
const 今の道の字 = { '（１２３）': '(123) は 台は -123・HF は 字（今と 同じ）' };
const 大 = (s) => String(s).replace(/[a-z]/g, (c) => c.toUpperCase());
const 誤りの番号 = { '-2146826259': '#NAME?', '-2146826265': '#REF!', '-2146826273': '#VALUE!', '-2146826281': '#DIV/0!', '-2146826246': '#N/A' };
/* ★飛ばす★（紙 _a_shiken の SKIP・訳つき） */
const 全角の名前 = 'Exally の 名前は 全角を 断る（named-ranges 名前を確かめる）＝在り得ない 形';
const 飛ばす = {
  'out3.tsv|＝ＮＭ': 全角の名前, 'out5.tsv|＝ＳＵＭ（ＮＭ，１）': 全角の名前, 'out5.tsv|=NM': 全角の名前, 'out5.tsv|=nm': 全角の名前,
  'out5.tsv|＝ＮＭ＆"ａ"': 全角の名前, 'out6.tsv|＝ｘ': 全角の名前, 'out6.tsv|=x': 全角の名前,
  'out4.tsv|＝＂Ａ＂＂Ｂ＂': '引用の 幅だけ 違う（Excel Ａ＂Ｂ・うち Ａ"Ｂ）＝下の K1 で 確かめる',
  'out5.tsv|＝ＳＨ！Ａ１：Ｂ２': '#VALUE! は 暗黙の 交差（この 件では ない）',
  'out5.tsv|=SUM(テーブル１[金額])': 'Excel は 入れさせない・うちは 今の まま＝K4 で 確かめる',
  'out5.tsv|=SUM(テーブル1［金額］)': 'Excel は 入れさせない・うちは 今の まま＝K4 で 確かめる',
  'out8.tsv|=A1&"＂"': 'Excel は 入れさせない・うちは 打った まま＝K5 で 確かめる',
  'out8.tsv|=TEXT(5,"0＂円＂")': 'Excel は 入れさせない・うちは 打った まま＝K5 で 確かめる',
  'out9.tsv|=TEXT(5,"0＂円＂")': 'Excel は 入れさせない・うちは 打った まま＝K5 で 確かめる',
  'out8.tsv|FIND_default_ABCfull': '検索（setCell で ない・grid-find ④ は 幅を 分ける）',
  'out8.tsv|FIND_whole_default': '検索（setCell で ない・grid-find ④ は 幅を 分ける）',
  'out4.tsv|１．２．３': '分かっている 違い（今の HF は 日付・Excel は 字）＝K2',
  'out4.tsv|＄１，０００': '分かっている 違い（今の 読み手は 字・Excel は 数）＝別件 ZK-VALUE・K3',
  'out4.tsv|１／２': '分かっている 違い ZK-VALUE・K3', 'out4.tsv|１２月２２日': '分かっている 違い ZK-VALUE・K3',
  'out7.tsv|=LET(y,1,y＋1)': '分かっている 違い（B6 で 打った まま＝誤り・Excel は #NAME?）＝K6',
};
/* ★行の 名★（self-test の 赤 に 使う）＝表と 行の 番 */
const 行の名 = { 'out.tsv': 'O', 'out2.tsv': 'E', 'out3.tsv': 'C', 'out4.tsv': 'F', 'out5.tsv': 'S', 'out6.tsv': 'L', 'out7.tsv': 'M', 'out8.tsv': 'Q', 'out9.tsv': 'N' };

async function 回す(src, 黙る) {
  const w = 開く(src);
  const doc = w.document, ci = doc.getElementById('cell-input');
  const マス = (r, c) => JSON.parse(w.eval(`JSON.stringify(sheets[activeSheet].data['${r},${c}']||null)`));
  const 本 = (板ら, 名前ら, 表ら) => {
    w.eval("if(editingCell) cancelEdit(); BookOpen.reset(); undoStack.length=0; redoStack.length=0; copyBuffer=null; if(名前の箱) 名前の箱.空にする();");
    w.eval(`sheets.length=0; ${JSON.stringify(板ら.map((x) => x[0]))}.forEach(function(n){ sheets.push({name:n,data:{},colW:{},rowH:{}}); }); activeSheet=0; _engineLoaded={}; initFormulaEngine(sheets.map(function(s){return s.name;})); for(var i=0;i<sheets.length;i++){ _pushGrid(i, sheets[i]); loadSheetIntoEngine(i); }`);
    板ら.forEach(([, マスら], i) => { w.eval(`activeSheet=${i};`); for (const [r, c, v] of マスら) w.eval(`setCell(${r},${c},${JSON.stringify(v)},true);`); });
    w.eval('activeSheet=0;');
    for (const [n, x] of 名前ら || []) w.eval(`名前の箱.足す(${JSON.stringify(n)}, ${JSON.stringify(x)}, null);`);
    if (表ら) w.eval(`sheets[0].tables = ${JSON.stringify(表ら)};`);
  };
  const 選ぶ = (r, c) => w.eval(`selR1=${r};selC1=${c};selR2=${r};selC2=${c};`);
  const 打って確定 = (r, c, 字) => { 選ぶ(r, c); w.startEdit(r, c); ci.value = 字; w.commitEdit(); };
  const 貼る = (r, c, 字) => { 選ぶ(r, c); const e = new w.Event('paste', { bubbles: true, cancelable: true }); Object.defineProperty(e, 'clipboardData', { value: { getData: (t) => (t === 'text/plain' || t === 'text' ? 字 : '') } }); ci.dispatchEvent(e); };
  const 答え = (r, c) => JSON.parse(w.eval(`(function(){ var x=hf.getCellValue({sheet:_hfSid(activeSheet),row:${r},col:${c}}); return JSON.stringify(typeof x==='object'&&x?{e:String(x.value||x.type)}:x); })()`));

  let pass = 0, fail = 0, 飛 = 0; const 赤 = new Set();
  async function T(名, fn) {
    try { await fn(); pass++; if (!黙る) console.log('  ✓ ' + 名); }
    catch (e) { fail++; 赤.add(名.split(' ')[0]); if (!黙る) console.log('  ✗ ' + 名 + '\n      ' + e.message); }
  }
  const eq = (a, b, m) => { if (String(a) !== String(b)) throw new Error((m ? m + ': ' : '') + '期待=' + JSON.stringify(b) + ' 実際=' + JSON.stringify(a)); };
  /* ★1行を 確かめる★ 打った 物（f）・答え（値）を Excel と 比べる。式の 字は 関数・番地の 大小を 見ない */
  const 比べる = (r, c, 入, 型, 値, 式) => {
    const m = マス(r, c), 答 = 答え(r, c), f = m ? String(m.f) : '';
    if (/^ERR /.test(値 || '')) throw new Error('ERR 行は 飛ばす に 入れる');
    if (型 === 'String' && 入.charAt(0) === '＇') { eq(f, "'" + 入.slice(1), '頭の 印＋打った まま'); eq(m.d, 値, '見た目'); return; }
    if (型 === 'String') { eq(f, 式, '打った まま'); eq(m.d, 値, '見た目'); return; }
    if (型 === 'Boolean') { eq(大(String(答)), 大(値), '真偽'); if (式.charAt(0) === '=') eq(大(f), 大(式), '式'); else eq(f, f.replace(/[！-～\u3000]/g, ''), '半角'); return; }
    /* Double */
    if (式.charAt(0) === '=') eq(大(f), 大(式), '式'); else if (/[！-～\u3000]/.test(f)) throw new Error('値は 半角で 持つ: ' + f);
    /* 今の 道が 数に しない 形（(123) は 台だけ 数・HF は 字）は 今と 同じ＝数かどうかを この 件で 変えない（紙 A §1） */
    if (typeof 答 !== 'number' && 今の道の字[入]) return;
    if (typeof 答 !== 'number' || Math.abs(答 - Number(値)) > 1e-9) throw new Error('数: 期待=' + 値 + ' 実際=' + JSON.stringify(答) + '（f=' + f + '）');
  };
  /* ★式の 行（値, 式）★ 値は 数・字・誤り番号・True/False */
  const 比べる式 = (r, c, 値, 式) => {
    const m = マス(r, c), f = m ? String(m.f) : '', d = m ? String(m.d) : '';
    if (式.charAt(0) !== '=') { eq(f, 式, '字の まま'); eq(d, 値, '見た目'); return; }
    eq(大(f), 大(式), '式');
    if (誤りの番号[値]) { if (!/^#/.test(d)) throw new Error('誤り: 期待=' + 誤りの番号[値] + ' 実際=' + d); return; }
    if (/^(True|False)$/.test(値)) { eq(大(d), 大(値), '真偽'); return; }
    if (値 !== '' && !isNaN(Number(値))) { if (Math.abs(Number(String(d).replace(/,/g, '')) - Number(値)) > 1e-9 || d === '') throw new Error('数: 期待=' + 値 + ' 実際=' + d); return; }
    eq(d, 値, '字の 答え');
  };
  const 行ら = (file, fn) => 表(file).forEach((row, i) => {
    const 鍵 = file + '|' + (file === 'out2.tsv' ? row[1] + '|' + row[0] : row[0]);
    if (飛ばす[file + '|' + row[0]]) { 飛++; return; }
    fn(row, 行の名[file] + (i + 1), i);
  });

  /* ══ out / out4: 値の 道（Sheet1!A1=5・B列 に 打つ）══ */
  const 本A = () => 本([['Sheet1', [[0, 0, 5]]]]);
  const 一行ら = [];
  行ら('out.tsv', (row, 名, i) => 一行ら.push([名, row, 'out.tsv']));
  行ら('out4.tsv', (row, 名, i) => 一行ら.push([名, [row[0], row[1], row[2], row[4], row[3]], 'out4.tsv']));
  for (const [名, row, file] of 一行ら) {
    await T(`${名} ${file} 打つ ${row[0]} ⇒ ${row[1]} ${row[2]}`, () => { 本A(); 打って確定(1, 1, row[0]); 比べる(1, 1, row[0], row[1], row[2], row[4]); });
  }
  /* ══ out2: TEXT の 書式（= で 打つ）・貼り付け ══ */
  for (const [row, 名] of 表('out2.tsv').map((r, i) => [r, 'E' + (i + 1)])) {
    if (row[0] === 'NFL') { 飛++; continue; }       /* セルの 書式（画面）は この 件で 変えない（紙 A §3） */
    if (row[0] === 'TEXT') await T(`${名} TEXT 書式 ${row[1]} ⇒ ${row[2]}`, () => { 本([['Sheet1', []]]); 打って確定(0, 0, row[3]); eq(マス(0, 0).d, row[2], 'TEXT'); });
    if (row[0] === 'PASTE') await T(`${名} 貼る ${row[1]} ⇒ ${row[2]} ${row[3]}`, () => { 本([['Sheet1', [[0, 0, 5]]]]); 貼る(1, 3, row[1]); 比べる(1, 3, row[1], row[2], row[3], row[4]); });
  }
  /* ══ out3 / out5: シート・名前・表（m5 と 同じ 本）══ */
  const 本S = () => 本([['Sheet1', [[0, 0, 'ＡＢＣ'], [0, 1, '金額'], [1, 0, 1], [1, 1, 2], [2, 0, 3], [2, 1, 4]]], ['ＳＨ', [[0, 0, 7], [1, 1, 1]]], ['SX', [[0, 0, 9]]], ['売上 1', [[0, 0, 5]]]],
    [['nmx', '=20']], [{ 名: 'テーブル1', r1: 0, c1: 0, r2: 2, c2: 1, 見出し行: true, 列名: ['ＡＢＣ', '金額'] }]);
  for (const f of ['out3.tsv', 'out5.tsv']) {
    const 並 = []; 行ら(f, (row, 名) => 並.push([row, 名]));
    for (const [row, 名] of 並) await T(`${名} ${f} ${row[0]} ⇒ ${row[2]}`, () => { 本S(); 打って確定(4, 4, row[0]); 比べる式(4, 4, row[1], row[2]); });
  }
  /* ══ out6 / out7 / out9: 関数・番地・LET（A1=1 A2=2・SX!A1=9）══ */
  const 本L = () => 本([['Sheet1', [[0, 0, 1], [1, 0, 2]]], ['SX', [[0, 0, 9]]]]);
  for (const f of ['out6.tsv', 'out7.tsv', 'out9.tsv']) {
    const 並 = []; 行ら(f, (row, 名) => 並.push([row, 名]));
    for (const [row, 名] of 並) await T(`${名} ${f} ${row[0]} ⇒ ${row[2]}`, () => { 本L(); 打って確定(4, 4, row[0]); 比べる式(4, 4, row[1], row[2]); });
  }
  /* ══ out8: 引用・＼・半角カナの シート ══ */
  {
    const 並 = []; 行ら('out8.tsv', (row, 名) => 並.push([row, 名]));
    for (const [row, 名] of 並) await T(`${名} out8 ${row[0]} ⇒ ${row[2]}`, () => { 本([['Sheet1', [[0, 0, 'ABC'], [1, 0, 'ＡＢＣ']]], ['ｶﾅ', [[0, 0, 3]]]]); 打って確定(4, 4, row[0]); 比べる式(4, 4, row[1], row[2]); });
  }

  /* ══ 分かっている 違い（紙 _a_shiken）══ */
  await T('K1 ＝＂Ａ＂＂Ｂ＂ ⇒ ="Ａ""Ｂ"（Ａ"Ｂ・Excel は Ａ＂Ｂ＝引用の 幅だけ）', () => { 本A(); 打って確定(1, 1, '＝＂Ａ＂＂Ｂ＂'); eq(マス(1, 1).f, '="Ａ""Ｂ"', '式'); eq(マス(1, 1).d, 'Ａ"Ｂ', '答え'); });
  await T('K2 １．２．３ ⇒ 今と 同じ（1.2.3 の 道・数か字かを 変えない）', () => { 本A(); 打って確定(1, 1, '１．２．３'); 打って確定(2, 1, '1.2.3'); eq(マス(1, 1).f, マス(2, 1).f, 'f'); eq(JSON.stringify(答え(1, 1)), JSON.stringify(答え(2, 1)), '答え'); });
  await T('K3 ＄１，０００ / １／２ / １２月２２日 ⇒ 全角の 字の まま（今の 読み手は 字）', () => { 本A(); for (const [i, s] of ['＄１，０００', '１／２', '１２月２２日'].entries()) { 打って確定(1 + i, 1, s); eq(マス(1 + i, 1).f, s, s); } });
  await T('K4 半角 =SUM(テーブル１[金額]) / =SUM(テーブル1［金額］) ⇒ 今と 同じ 6', () => { for (const s of ['=SUM(テーブル１[金額])', '=SUM(テーブル1［金額］)']) { 本S(); 打って確定(4, 4, s); eq(マス(4, 4).f, '=SUM(テーブル1[金額])', s); eq(答え(4, 4), 6, s); } });
  await T('K5 =A1&"＂" / =TEXT(5,"0＂円＂") ⇒ 打った まま', () => { for (const s of ['=A1&"＂"', '=TEXT(5,"0＂円＂")']) { 本L(); 打って確定(4, 4, s); eq(マス(4, 4).f, s, s); } });
  await T('K6 =LET(y,1,y＋1) ⇒ 打った まま（誤り・2 に しない）', () => { 本L(); 打って確定(4, 4, '=LET(y,1,y＋1)'); eq(マス(4, 4).f, '=LET(y,1,y＋1)', 'f'); const a = 答え(4, 4); if (a === 2) throw new Error('2 に なった'); });

  /* ══ 読み手・B の 端（naoshi の 任意 を 取った 行）══ */
  await T('R1 読み手の 行（紙 _a_shiken＋naoshi の 任意）⇒ 値＝半角で 持つ・ｔｒｕｅ＿ は 字', () => {
    本A();
    const 値ら = ['（１，２３４）', '（１２．５％）', '（１Ｅ３）', '１，２３４％', '１２：３０：４５', '２２／１２／２０２６', '１２：３０ ＰＭ', '＄５', '１０％', 'ＴＲＵＥ', '１２３　', '＋５', '－５', '（１２３）'];
    const 半 = (s) => s.replace(/[！-～]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0)).replace(/\u3000/g, ' ');
    値ら.forEach((s, i) => { 打って確定(1 + i, 1, s); eq(マス(1 + i, 1).f, 半(s), s + ' は 値＝半角'); });
    打って確定(30, 1, 'ｔｒｕｅ　'); eq(マス(30, 1).f, 'ｔｒｕｅ　', 'ｔｒｕｅ＿ は 字');
  });
  await T('R2 １，２３４％（台の 字を数に だけが 値と 読む） ⇒ 半角', () => { 本A(); 打って確定(1, 1, '１，２３４％'); eq(マス(1, 1).f, '1,234%', 'f'); });
  await T('R3 HF の 読み手は 1回 作って 使い回す', () => { 本A(); 打って確定(1, 1, 'ＡＢＣ'); const a = w.eval('_全角の読み手'); 打って確定(2, 1, 'ＤＥＦ'); if (!a || a !== w.eval('_全角の読み手')) throw new Error('作られて いない か 作り直した'); });
  await T('U1 シート SH と ＳＨ の 両方 ⇒ 同じ 名前が 勝つ・折って 2つ ⇒ 打った まま', () => {
    本([['Sheet1', []], ['SH', [[0, 0, 1]]], ['ＳＨ', [[0, 0, 7]]]]);
    打って確定(0, 0, '=SH!A1'); eq(マス(0, 0).f, '=SH!A1', 'exact'); 打って確定(1, 0, '=sh!A1'); eq(マス(1, 0).f, '=sh!A1', '2つ');
  });
  await T('U2 ="LET("&ＡＢＣ の LET は 字の 中＝字に しない', () => { 本L(); 打って確定(4, 4, '＝"LET("＆"ｘ"'); eq(マス(4, 4).f, '="LET("&"ｘ"', 'f'); eq(マス(4, 4).d, 'LET(ｘ', 'd'); });
  await T('U3 ＝"ａ"＆＂ｂ＂ の 混ぜ（P2）・=LET(ｘ,5,ｘ*2) は 字の まま', () => { 本L(); 打って確定(4, 4, '＝"ａ"＆＂ｂ＂'); eq(マス(4, 4).f, '="ａ"&"ｂ"', 'P2'); 打って確定(5, 4, '=LET(ｘ,5,ｘ*2)'); eq(マス(5, 4).f, '=LET(ｘ,5,ｘ*2)', 'LET'); });
  await T('U4 取り消すと 前・やり直すと 決めた 字（ＡＢＣ商事）', () => { 本A(); 打って確定(1, 1, 'x'); 打って確定(1, 1, 'ＡＢＣ商事'); w.doUndo(); eq(マス(1, 1).f, 'x', 'undo'); w.doRedo(); eq(マス(1, 1).f, 'ＡＢＣ商事', 'redo'); });
  await T('U5 1000 マス 貼り付け ＜ 1秒', () => { 本A(); const 字 = Array.from({ length: 100 }, (_, r) => Array.from({ length: 10 }, (_, c) => (c % 2 ? 'ＡＢＣ' + r : '１２３')).join('\t')).join('\n'); const t0 = Date.now(); 貼る(0, 3, 字); const ms = Date.now() - t0; if (ms > 1000) throw new Error(ms + 'ms'); eq(マス(5, 4).f, 'ＡＢＣ5', '字'); eq(マス(5, 3).f, '123', '数'); });

  if (!黙る) console.log(`  （飛ばした 行 ${飛}・訳は 飛ばす に 在る）`);
  return { pass, fail, 赤 };
}

if (process.argv.includes('--self-test')) {
  console.log('\n[zenkaku-all --self-test] ★直しを 1つずつ 壊すと 名指しの 場合が 赤になるか★');
  let bad = 0;
  for (const [名, b] of Object.entries(壊し方)) {
    const src = { html: b.html ? b.html(元.html) : 元.html, sk: 元.sk, sh: b.sh ? b.sh(元.sh) : 元.sh };
    const r = await 回す(src, true);
    const 抜け = b.赤.filter((x) => !r.赤.has(x));
    if (抜け.length) { bad++; console.log('  ✗ ' + 名 + ' を 壊しても 赤に ならない: ' + 抜け.join(' ') + '（赤=' + [...r.赤].join(' ') + '）'); }
    else console.log('  ✓ ' + 名 + ' ⇒ 赤 ' + [...r.赤].join(' '));
  }
  console.log(bad ? `\n★self-test ${bad} 件 壊せていない★` : '\nself-test 全部 赤になった');
  process.exit(bad ? 1 : 0);
}
console.log('[zenkaku-all] 全角の 字は Excel と 同じ（実Excel COM が 答え）');
const r = await 回す(元, false);
console.log(`\n${r.pass} 通り / ${r.fail} 落ち`);
process.exit(r.fail ? 1 : 0);
