/* ayamari-teisuu-keisan.test.mjs — ★誤りの 定数（#N/A などを 値で 持つ マス）は 計算でも 誤り★（2026-12-18 b1-keisan）
 *
 * ★前に 起きて いた 事（テスト線 61ff771e＝本番と 同じ）★
 *   開いた {t:'e',v:42,w:'#N/A'} を js/book-open.js が {v:42,d:'#N/A'} で 持ち、計算は 数の 42 を 見た
 *   ⇒ =A1+1 43・SUM 54・ISNA FALSE・COUNT 3・IFERROR(A1,"x") 42・TYPE 1（Excel は #N/A・#N/A・TRUE・1・x・16）＝黙って 違う。
 * ★答え（Excel COM で 測った・2026-12-18 新しい Excel を 立てて）★
 *   A1 #N/A・A2 #DIV/0!・A3 5 ⇒ 下の 期待値。'#n/a' '#div/0!' は 打つと 誤り／'#N/A ' '#NA' '#SPILL!' は 字（TYPE 2）。
 *   D系: D1:E4 = k,v / 1,#N/A / 1,5 / 2,7 ・条件 k=1 ⇒ DSUM #N/A・DCOUNT 1・DCOUNTA 2・DAVERAGE/DMAX/DMIN/DPRODUCT/DSTDEV #N/A・DGET #NUM!（2件）
 *   ★#GETTING_DATA は 一覧の 外★（lib/ayamari-teisuu.js）＝開くと 字（d字）・計算は 字
 *
 * 使い方: node tests/ayamari-teisuu-keisan.test.mjs [--self-test]
 *   --self-test ＝ 決め（1 開く・2 台・3 HF・5 JS層・6 レシピ）を 1つずつ 戻した 写しで 赤に なるかを 見る
 */
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
let JSDOM;
try { ({ JSDOM } = require(path.join(ROOT, 'node_modules/jsdom'))); }
catch { console.log('★jsdomが入っていません（SKIPを緑と呼ばない）。npm ci してください。'); process.exit(1); }
const XLSX = require(path.join(ROOT, 'lib/xlsx.full.min.js'));
const AT = require(path.join(ROOT, 'lib/ayamari-teisuu.js'));

const 元 = (f) => fs.readFileSync(path.join(ROOT, f), 'utf8');
/* ★壊し★ { ファイル: [[前, 後] など] }＝前が ちょうど 1か所 でなければ その場で 落とす（空振りを 緑と 呼ばない） */
function 読む(file, 壊し) {
  let s = 元(file);
  for (const [a, b] of (壊し && 壊し[file]) || []) {
    const n = s.split(a).length - 1;
    if (n !== 1) throw new Error('壊す所が ' + n + '個: ' + file + ' :: ' + a.slice(0, 60));
    s = s.replace(a, b);
  }
  return s;
}

/* ── 開く（js/book-open.js sheetToGrid）── */
function 開く道(壊し) {
  const box = { XLSX, AyamariTeisuu: AT };
  new Function('self', 'window', 読む('js/book-open.js', 壊し) + '\n;self.__BookOpen = self.BookOpen;')(box, box);
  return box.__BookOpen;
}

/* ── 画面（book.html を jsdom で）── */
const CANVAS_STUB = `(function(){var noop=function(){};var ctx=new Proxy({},{get:function(t,k){if(k==='measureText')return function(){return{width:40};};if(k==='canvas')return{width:800,height:600};if(k==='getImageData')return function(){return{data:[]};};if(k==='createLinearGradient'||k==='createPattern')return function(){return{addColorStop:noop};};return noop;}});HTMLCanvasElement.prototype.getContext=function(){return ctx;};})();`;
function 画面(壊し) {
  const html = 読む('book.html', 壊し);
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
    if (fs.existsSync(p)) { try { inject(読む(src, 壊し)); } catch (e) { /* 続ける */ } }
  }
  for (const m of html.matchAll(/<script(?![^>]*\ssrc=)[^>]*>([\s\S]*?)<\/script>/g)) { try { inject(m[1]); } catch (e) { /* 続ける */ } }
  try { doc.dispatchEvent(new win.Event('DOMContentLoaded', { bubbles: true })); } catch (e) { /* 続ける */ }
  try { win.dispatchEvent(new win.Event('load')); } catch (e) { /* 続ける */ }
  return win;
}
const 打つ = (w, r, c, v) => w.eval(`switchSheet(0); setCell(${r},${c},${JSON.stringify(v)});`);
const 画 = (w, r, c) => w.eval(`(sheets[0].data['${r},${c}']||{}).d`);
const 番 = (a) => { const m = /^([A-Z]+)(\d+)$/.exec(a); let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64; return [Number(m[2]) - 1, c - 1]; };

/* 開いた 本の 形（決め1 の 後）＝{v:'#N/A', f:'', d:'#N/A'} */
const 板を置く = (w, 開いた形) => {
  const 置 = {
    A1: '#N/A', A2: '#DIV/0!', A3: 5,
    D1: 'k', E1: 'v', D2: 1, E2: '#N/A', D3: 1, E3: 5, D4: 2, E4: 7,
    G1: 'k', G2: 1, H1: 'k', H2: 2,
  };
  const data = {};
  for (const [a, v] of Object.entries(置)) {
    const [r, c] = 番(a);
    data[r + ',' + c] = (typeof v === 'string' && v[0] === '#') ? 開いた形(v) : { v, f: '', d: String(v), ...(typeof v === 'string' ? { d字: true } : {}) };
  }
  w.eval(`sheets[0].data = ${JSON.stringify(data)}; _pushGrid(0, sheets[0]);`);
};
/* ★期待値は COM★（上の 頭書き） */
const 式たち = [
  ['=A1+1', '#N/A'], ['=ISNA(A1)', 'TRUE'], ['=ISERROR(A2)', 'TRUE'], ['=SUM(A1:A3)', '#N/A'],
  ['=COUNT(A1:A3)', '1'], ['=COUNTA(A1:A3)', '3'], ['=IFERROR(A1,"x")', 'x'], ['=ERROR.TYPE(A2)', '2'],
  ['=TYPE(A1)', '16'], ['=N(A1)', '#N/A'], ['=N(A3)', '5'], ['=PERCENTILE(A1:A3,0.5)', '#N/A'],
  ['=QUARTILE(A1:A3,1)', '#N/A'], ['=MEDIAN(A1:A3)', '#N/A'], ['=PERCENTILE(A2:A3,0.5)', '#DIV/0!'],
  ['=DSUM(D1:E4,"v",G1:G2)', '#N/A'], ['=DCOUNT(D1:E4,"v",G1:G2)', '1'], ['=DCOUNTA(D1:E4,"v",G1:G2)', '2'],
  ['=DAVERAGE(D1:E4,"v",G1:G2)', '#N/A'], ['=DMAX(D1:E4,"v",G1:G2)', '#N/A'], ['=DMIN(D1:E4,"v",G1:G2)', '#N/A'],
  ['=DPRODUCT(D1:E4,"v",G1:G2)', '#N/A'], ['=DSTDEV(D1:E4,"v",G1:G2)', '#N/A'], ['=DGET(D1:E4,"v",G1:G2)', '#NUM!'],
  ['=DSUM(D1:E4,"v",H1:H2)', '7'], ['=DGET(D1:E4,"v",H1:H2)', '7'],
];

async function 回す(壊し, 黙る) {
  let pass = 0, fail = 0;
  const T = (n, fn) => {
    try { fn(); pass++; if (!黙る) console.log('  ok   ' + n); }
    catch (e) { fail++; if (!黙る) console.log('  NG   ' + n + '\n       ' + (e && e.message)); }
  };
  const eq = (a, b, m) => { if (String(a) !== String(b)) throw new Error((m ? m + ': ' : '') + '期待=' + JSON.stringify(b) + ' 実際=' + JSON.stringify(a)); };

  /* ── 決め1 開く ── */
  const BO = 開く道(壊し);
  const 開いて = (c) => BO.sheetToGrid({ '!ref': 'A1:A1', A1: c }, 'S').data['0,0'];
  T('開く: {t:e,v:42,w:#N/A} ⇒ v も d も 誤りの 字（数の 42 を 持たない）・d字 なし', () => {
    const x = 開いて({ t: 'e', v: 42, w: '#N/A' });
    eq(x.v, '#N/A', 'v'); eq(x.d, '#N/A', 'd'); eq(!!x.d字, false, 'd字');
  });
  T('開く: {t:e,v:7}（w 無し）⇒ #DIV/0!', () => { const x = 開いて({ t: 'e', v: 7 }); eq(x.v, '#DIV/0!'); eq(x.d, '#DIV/0!'); });
  T('開く: 一覧の 外（v:43 #GETTING_DATA・w #CALC!）⇒ 字の マス（d字）＝数に しない', () => {
    const x = 開いて({ t: 'e', v: 43 }); eq(x.v, '#GETTING_DATA'); eq(x.d字, true, 'd字');
    const y = 開いて({ t: 'e', v: 15, w: '#CALC!' }); eq(y.v, '#CALC!'); eq(y.d字, true, 'd字');
  });
  T('開く: 字の #N/A（t:s）は 字のまま（d字）', () => { const x = 開いて({ t: 's', v: '#N/A' }); eq(x.v, '#N/A'); eq(x.d字, true); });

  /* ── 決め2・3・5 計算（台あり／台なし＝HF と JS層）── */
  const 開いた形 = (s) => ({ v: s, f: '', d: s });
  for (const 台 of [true, false]) {
    const w = 画面(壊し);
    if (!台) w.eval('window.ShikiHyou = undefined;');
    板を置く(w, 開いた形);
    式たち.forEach(([f], i) => 打つ(w, 20 + i, 0, f));
    式たち.forEach(([f, 期待], i) => {
      T('計算（台' + (台 ? 'あり' : 'なし') + '）: ' + f + ' ＝ ' + 期待, () => eq(画(w, 20 + i, 0), 期待));
    });
    /* 打った 誤り（決め4）と 一覧の 外の 字 */
    const 打ち = [['#n/a', '16', '#N/A'], ['#div/0!', '16', '#DIV/0!'], ['#N/A ', '2'], ['#NA', '2'], ['#SPILL!', '2'], ['#GETTING_DATA', '2'], ['#CALC!', '2']];
    打ち.forEach(([s], i) => 打つ(w, 60 + i, 5, s));
    打ち.forEach(([s], i) => 打つ(w, 60 + i, 6, '=TYPE(F' + (61 + i) + ')'));
    打ち.forEach(([s, 型, 見え], i) => {
      T('打つ（台' + (台 ? 'あり' : 'なし') + '）: ' + JSON.stringify(s) + ' ⇒ TYPE ' + 型 + (見え ? '・画面 ' + 見え : ''), () => {
        eq(画(w, 60 + i, 6), 型, 'TYPE');
        if (見え) eq(画(w, 60 + i, 5), 見え, '画面');
      });
    });
    T('打つ（台' + (台 ? 'あり' : 'なし') + '）: #n/a を 足すと #N/A・ISNA TRUE', () => {
      打つ(w, 80, 5, '=F61+1'); eq(画(w, 80, 5), '#N/A');
      打つ(w, 81, 5, '=ISNA(F61)'); eq(画(w, 81, 5), 'TRUE');
    });
    T('字の マス（d字 の #N/A）は 字（TYPE 2・ISNA FALSE）（台' + (台 ? 'あり' : 'なし') + '）', () => {
      w.eval(`sheets[0].data['90,0'] = { v:'#N/A', f:'', d:'#N/A', d字:true }; _pushGrid(0, sheets[0]);`);
      打つ(w, 90, 1, '=TYPE(A91)'); eq(画(w, 90, 1), '2');
      打つ(w, 90, 2, '=ISNA(A91)'); eq(画(w, 90, 2), 'FALSE');
    });
  }

  /* ── 決め6 レシピ（値だけ写す）── */
  const Recipe = (() => {
    const m = { exports: {} };
    const req = (p) => require(path.join(ROOT, 'lib', path.basename(p)));
    new Function('module', 'require', 'self', 'exports', 読む('lib/recipe.js', 壊し))(m, req, {}, m.exports);
    return m.exports;
  })();
  const 写す = (cell) => Recipe.手順を当てる({ name: 'あ', data: { '0,0': { v: '名', f: '名', d: '名' }, '1,0': cell } }, [{ 種類: '写す', 元: 'A2', 先: 'C2', 値だけ: true }]);
  T('レシピ: 開いた #N/A（値）を 値だけ写す ⇒ 写す（Excel の 値貼りも 誤りを 写す）', () => {
    const o = 写す(開いた形('#N/A')); eq(!!o.止めた, false, '止めた'); eq(o.変える['1,2'].v, '#N/A');
  });
  T('レシピ: 打った #n/a ⇒ 写す（大文字で）', () => {
    const o = 写す({ v: '#n/a', f: '#n/a', d: '#N/A' }); eq(!!o.止めた, false, '止めた'); eq(o.変える['1,2'].v, '#N/A');
  });
  T('レシピ: 打った 字 #SPILL! ⇒ 字として 写す', () => {
    const o = 写す({ v: '#SPILL!', f: '#SPILL!', d: '#SPILL!' }); eq(!!o.止めた, false, '止めた'); eq(o.変える['1,2'].v, '#SPILL!');
  });
  T('レシピ: 式の 答えの #N/A は 今まで通り 止める', () => {
    const o = 写す({ v: '', f: '=NA()', d: '#N/A' }); eq(!!o.止めた, true, '止めた');
  });
  T('レシピ: 字の マス（d字）の #N/A は 止める（写すと 誤りに 化ける）', () => {
    const o = 写す({ v: '#N/A', f: '', d: '#N/A', d字: true }); eq(!!o.止めた, true, '止めた');
  });
  return { pass, fail };
}

/* ★壊し方★＝決めを 1つずつ 前の 形へ */
const 壊し方 = {
  '決め1 開く': { 'js/book-open.js': [["if (誤りの定数 !== null) { cell.v = cell.d = 誤りの定数; }", 'if (false) {}']] },
  '決め2 台': { 'lib/shiki-hyou.js': [['if (誤りの定数を見る && 誤りの定数を見る.誤りの定数か(s)) 中身[n] = { 打った字: s, 形: null, 値: 計.誤(誤りの定数を見る.字(s)) };\n          else ', '']] },
  '決め3 HF': { 'book.html': [["if(typeof v==='string'&&v[0]==='#'){", "if(false){"]] },
  '決め5 JS層 N': { 'exally-formula.js': [["function _jsN(v){if(_jsErrOf(v))return _jsErrOf(v);", 'function _jsN(v){']] },
  '決め5 JS層 範囲': { 'exally-formula.js': [["if(typeof v==='number') vals.push(v);\n      else if(_jsErrOf(v)) return _jsErrOf(v);", "if(typeof v==='number') vals.push(v);"]] },
  '決め5 JS層 D系': { 'exally-formula.js': [["var 誤=_jsDbErr(func,results);if(誤)return 誤;", '']] },
  '古い 計算の 再試行（evalFormula）': { 'book.html': [['_見た誤り = AyamariTeisuu.字(getCell(r, c).v);', '_見た誤り = null;']] },
  '決め6 レシピ': { 'lib/recipe.js': [["if (!式か && !cell.d字 && AT && AT.誤りの定数か(値)) return { 値: AT.字(値) };", '']] },
};

if (process.argv.includes('--self-test')) {
  console.log('\n[ayamari-teisuu-keisan --self-test] ★決めを 1つずつ 戻すと 赤に なるか★');
  let 空振り = 0;
  for (const [名, 壊し] of Object.entries(壊し方)) {
    let r;
    try { r = await 回す(壊し, true); }
    catch (e) { console.log('  NG   「' + 名 + '」 ' + e.message); 空振り++; continue; }
    if (r.fail > 0) console.log('  ok   「' + 名 + '」を戻すと 赤 ' + r.fail);
    else { console.log('  NG   「' + 名 + '」を戻しても 緑＝空振り'); 空振り++; }
  }
  console.log(空振り ? '\n★空振り ' + 空振り + '★' : '\n全部 赤になった（' + Object.keys(壊し方).length + '/' + Object.keys(壊し方).length + '）');
  process.exit(空振り ? 1 : 0);
}
console.log('\n[ayamari-teisuu-keisan] 誤りの 定数は 計算でも 誤り（Excel COM の 答え）');
const r = await 回す(null, false);
console.log('\n' + r.pass + ' ok / ' + r.fail + ' NG');
process.exit(r.fail ? 1 : 0);
