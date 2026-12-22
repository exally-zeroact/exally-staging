/* xlsx-hayasa.test.mjs — ★開いた .xlsx に 何万マス 書いても 速く、出る 字は 前と 1バイトも 違わない★（2026-12-22 c0g-2 速さ・紙 sadame_exally_c0g2_hayasa_v2）
 *
 * 前は マス1つ 書く度に 板 全部を 探して 作り直した（3万マス＝数 25秒・字 19秒）。
 * ★期待は 直す 前の lib（076c6e79）の 出した 物の 指紋★＝tests/fixtures/xlsx-hayasa.json。新しい コードから 作らない。
 *   作り直し: node tests/xlsx-hayasa.test.mjs --moto <076c6e79 の lib/xlsx-edit.js>（git show 076c6e79:lib/xlsx-edit.js）
 *
 * 使い方: node tests/xlsx-hayasa.test.mjs [--self-test]
 */
import { createRequire } from 'node:module';
import { createHash } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const XLSX = require(path.join(ROOT, 'lib/xlsx.full.min.js'));
const ZipSurgeon = require(path.join(ROOT, 'lib/zip-surgeon.js'));
const 元紙 = path.join(ROOT, 'tests/fixtures/xlsx-hayasa.json');
const 本たち = ['vba-sample.xlsm', 'table-head/b2-2-src.xlsx', 'table-refs-sample.xlsx', 'sheetname/t1.xlsx', 'book-open-sample.xlsx', 'c0i/hyou.xlsx', 'c0i/t3.xlsx',
  'ketsugou-2026-09-11.xlsx', 'kata-de-kaku/fmts.xlsx', 'kata-de-kaku/d1904.xlsx', 'apos-hozon/apos-hiraku2.xlsx', 'rels-order/op3-hyou.xlsx', 'rels-order/op3-shukei.xlsx'];
const よい = { 足してよい: () => true };

/* 数えた 回数を 見る 為の 差し込み（書き方は 変えない） */
const 見る = [
  ['var 片たち = 片に分ける(', 'var 片たち = self.__片(片に分ける)('],
  ['当たり.length && !式が残るか(xml, w.addr)', '当たり.length && !self.__式(式が残るか)(xml, w.addr)'],
];
function 組む(壊す, 道) {
  let s = fs.readFileSync(道 || path.join(ROOT, 'lib/xlsx-edit.js'), 'utf8');
  const 替える = (a, b) => { const n = s.split(a).length - 1; if (n !== 1) throw new Error('壊す所が ' + n + '個: ' + a); s = s.replace(a, () => b); };
  if (壊す) 替える(壊す[0], 壊す[1]);
  const 数 = { 速い: 0, 前の道: 0, 式: 0 };
  const self = {
    __片: (f) => (x, a) => { const r = f(x, a); if (r) 数.速い++; else 数.前の道++; return r; },
    __式: (f) => (x, a) => { 数.式++; return f(x, a); },
  };
  /* 壊し方が 同じ 所を 触った 時は 差し込みが 当たらない＝その時は その 数だけ 見えない */
  if (!道) for (const [a, b] of 見る) if (s.split(a).length === 2) s = s.replace(a, () => b); else if (!壊す) throw new Error('差し込む 所が 無い: ' + a);
  const m = { exports: {} };
  new Function('module', 'require', 'self', s)(m, (p) => p.includes('zip-surgeon') ? ZipSurgeon : require(p), self);
  m.exports.__数 = 数;
  return m.exports;
}

const 指紋 = (o) => createHash('sha256').update(typeof o === 'string' ? o : JSON.stringify(o)).digest('hex').slice(0, 24);
const 札 = (b) => [b.dirty, b.書いた数, b.式を書いた数, b.書けなかった, b.c0i守り, b.書式を書いた所, b.書式を書けなかった, b.型を直せなかった, b.式を消した, b.sst && b.sst.added];
const 読む = (f) => new Uint8Array(fs.readFileSync(path.join(ROOT, 'tests/fixtures', f)));
const 列 = (i) => { let s = ''; i++; while (i) { s = String.fromCharCode(65 + (i - 1) % 26) + s; i = Math.floor((i - 1) / 26); } return s; };

/* 書いて 保存し、書いた 直後と 保存の 後の 中身・数・断りの 言葉を 返す（zip の バイトは 時刻が 混じる ので 見ない） */
async function 走る(XE, bytes, 板, 組, opts) {
  try {
    const b = await XE.open(bytes.slice());
    if (XE.書式を読む) await XE.書式を読む(b);
    for (const c of 組) await XE.setValues(b, 板 === undefined ? b.sheets[0].name : 板, JSON.parse(JSON.stringify(c)), opts || よい);
    const 前 = JSON.stringify(札(b));
    let 後; try { await XE.save(b); 後 = JSON.stringify(札(b)); } catch (e) { 後 = 'SAVE ' + e.message; }
    return { 前, 後, b };
  } catch (e) { return { 前: 'ERR ' + e.message, 後: '' }; }
}
const 印 = (r) => 指紋(r.前 + '\n' + r.後);

/* H1 でたらめな 書き込み（種は 決め打ち＝毎回 同じ） */
function 乱(種) { let s = 種; return (k) => { s = (s * 1103515245 + 12345) % 2147483648; return Math.floor(s / 65536) % k; }; }
function 値(r) {
  return [{ v: r(999), t: 'n' }, { v: '字' + r(99) + '<&', t: 's' }, { v: true, t: 'b' }, { v: '#N/A', t: 'e' }, { 消す: true }, { v: r(99), t: 'n', 答え: true },
    { v: r(99), t: 'n', 式: 'A1*2' }, { v: 'x', t: 's', 式: '"x"&A1' }, { v: r(9), t: 'n', 式を外す: true }, { v: r(9), t: 'n', 溢れ: true, 答え: true },
    { v: '2026/8/1', t: 's', 数なら: { n: 46235, fmt: 'yyyy/m/d' } }, { v: 3, t: 'n', 書式: '0.00' }][r(12)];
}
async function H1列(XE) {
  const 出 = [];
  for (let i = 0; i < 本たち.length; i++) {
    const bytes = 読む(本たち[i]), 名 = (await XE.open(bytes.slice())).sheets.map((s) => s.name), r = 乱(i + 1);
    for (let k = 0; k < 8; k++) {
      const 板 = 名[r(名.length)], 組 = [{}, {}];
      for (const c of 組) for (let j = 0; j < (k % 4 === 3 ? 200 : 25); j++) { const a = 列(r(14)) + (1 + r(40)); c[a] = 値(r); }
      const x = await 走る(XE, bytes, 板, 組, k % 4 === 2 ? { 足してよい: () => false } : よい);
      出.push([本たち[i] + ' ' + 板 + ' ' + k, 印(x), x.前.startsWith('ERR ') ? x.前 : '']);
    }
  }
  return 出;
}

/* 手で 書いた 板の 本 */
async function 本(sheetData) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([[1]]), 'S');
  const z = ZipSurgeon.read(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', bookSST: true })));
  const part = z.names().find((n) => /worksheets\/sheet1\.xml$/.test(n));
  z.replaceText(part, (await z.text(part)).replace(/<sheetData>[\s\S]*<\/sheetData>|<sheetData\/>/, () => '<sheetData>' + sheetData + '</sheetData>'));
  const b = await z.build();
  return b.bytes || b;
}
const n = (v) => ({ v, t: 'n' });
/* H2 無い マスを 混ぜた 順で（数だけ＝字は 共有文字列の 順が 変わる） */
const H2番地 = (() => { const a = []; for (let r = 1; r <= 30; r++) for (const c of ['C', 'G', 'AA']) a.push(c + (r * 7 % 31 + 1) + '|' + r); const r = 乱(77); for (let i = a.length - 1; i > 0; i--) { const j = r(i + 1); [a[i], a[j]] = [a[j], a[i]]; } return a.map((x) => x.split('|')); })();
const H2まとめ = () => { const o = {}; H2番地.forEach(([a, v]) => { o[a] = n(+v); }); return o; };
const 逆行 = '<row r="5"><c r="A5"><v>5</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>';
const 重複 = '<row r="1"><c r="A1"><v>1</v></c><c r="A1"><v>2</v></c><c r="B1"><v>3</v></c></row>';
const 入れ子 = '<row r="1"><c r="A1"><is><c r="Z9"/></is><v>1</v></c><c r="B1"><v>3</v></c></row>';
async function 手の本たち(XE) {
  return {
    H2: 印(await 走る(XE, 読む('c0i/t3.xlsx'), undefined, [H2まとめ()])),
    重複: 印(await 走る(XE, await 本(重複), 'S', [{ A1: n(9), B1: n(8) }])),
    /* 2つ 在る 番地と 見つからない 番地（小文字）が 1つずつ＝数だけ 数えると 合って しまう */
    重複と小文字: 印(await 走る(XE, await 本(重複), 'S', [{ A1: n(9), b1: n(8) }])),
    入れ子: 印(await 走る(XE, await 本(入れ子), 'S', [{ A1: n(9), B1: n(8) }])),
    H5: 印(await 走る(XE, await 本(逆行), 'S', [{ A4: n(4) }])),
  };
}

if (process.argv.includes('--moto')) {
  const 道 = process.argv[process.argv.indexOf('--moto') + 1];
  const sha = createHash('sha1').update(fs.readFileSync(道)).digest('hex');
  if (sha !== 'd5c9b86576eb7c4e3b8bff63aa8be3a7444ab293') throw new Error('076c6e79 の lib では ない: ' + sha);
  const XE = 組む(null, 道), H1 = await H1列(XE), 手 = await 手の本たち(XE);
  /* 前の lib でも まとめて と 1つずつ が 同じ＝H2 の 期待が 確か */
  const x1 = await 走る(XE, 読む('c0i/t3.xlsx'), undefined, Object.entries(H2まとめ()).map(([a, v]) => ({ [a]: v })));
  const x2 = await 走る(XE, 読む('c0i/t3.xlsx'), undefined, [H2まとめ()]);
  if (JSON.stringify(x1.b.dirty) !== JSON.stringify(x2.b.dirty)) throw new Error('前の lib で まとめて と 1つずつ が 違う');
  const h5 = await 走る(XE, await 本(逆行), 'S', [{ A4: n(4) }]);
  if (h5.前.startsWith('ERR')) throw new Error(h5.前);
  fs.writeFileSync(元紙, JSON.stringify({ 元: '076c6e79 lib/xlsx-edit.js', H1, 手 }, null, 1) + '\n');
  console.log('書いた H1 ' + H1.length + '本・断り ' + H1.filter((x) => x[2]).length + '本／' + JSON.stringify(手));
  process.exit(0);
}
const 元 = JSON.parse(fs.readFileSync(元紙, 'utf8'));

const 試験 = {
  async H1(XE) {
    const 今 = await H1列(XE);
    if (今.length !== 元.H1.length || 今.length < 100) return '本数 ' + 今.length;
    const 違 = 今.filter((x, i) => x[0] !== 元.H1[i][0] || x[1] !== 元.H1[i][1] || x[2] !== 元.H1[i][2]);
    return 違.length ? '前と 違う ' + 違.length + '本: ' + 違[0][0] + ' ' + 違[0][2] : '';
  },
  async H2(XE) {
    const x = await 走る(XE, 読む('c0i/t3.xlsx'), undefined, [H2まとめ()]);
    if (印(x) !== 元.手.H2) return 'まとめて 足すと 前と 違う ' + x.前.slice(0, 80);
    const y = await 走る(XE, 読む('c0i/t3.xlsx'), undefined, Object.entries(H2まとめ()).map(([a, v]) => ({ [a]: v })));
    return JSON.stringify(y.b && y.b.dirty) === JSON.stringify(x.b.dirty) ? '' : '1つずつ と 違う';
  },
  async H3(XE) {
    XE.__数.速い = XE.__数.前の道 = 0;
    await 走る(XE, 読む('c0i/t3.xlsx'), undefined, [H2まとめ()]);
    if (XE.__数.速い !== 1 || XE.__数.前の道 !== 0) return '速い 道を 通らない ' + JSON.stringify(XE.__数);
    for (const [名, sd, 二] of [['重複', 重複, 'B1'], ['重複と小文字', 重複, 'b1'], ['入れ子', 入れ子, 'B1']]) {
      XE.__数.速い = XE.__数.前の道 = 0;
      const x = await 走る(XE, await 本(sd), 'S', [{ A1: n(9), [二]: n(8) }]);
      if (XE.__数.速い !== 0 || XE.__数.前の道 !== 1) return 名 + ' で 前の 道へ 戻らない ' + JSON.stringify(XE.__数);
      if (印(x) !== 元.手[名]) return 名 + ' が 前と 違う';
    }
    return '';
  },
  async H4(XE) {
    const 種 = { 数: (r) => n(r), 字: (r) => ({ v: 'x' + r, t: 's' }), 日付: (r) => ({ v: 46000 + r % 900, t: 'n', 書式: 'yyyy/m/d' }) };
    for (const 名 of Object.keys(種)) {
      const c = {}; for (let r = 1; r <= 20000; r++) c['G' + r] = 種[名](r);
      const b = await XE.open(読む('c0i/t3.xlsx'));
      if (XE.書式を読む) await XE.書式を読む(b);
      XE.__数.式 = 0;
      const t = Date.now(); await XE.setValues(b, b.sheets[0].name, c, よい); const ms = Date.now() - t;
      if (ms > 5000) return 名 + ' 2万マス ' + ms + 'ms（上限 5000）';
      if (XE.__数.式) return 名 + ' で 板を 探した ' + XE.__数.式 + '回';
    }
    return '';
  },
  async H5(XE) {
    const x = await 走る(XE, await 本(逆行), 'S', [{ A4: n(4) }]);
    return 印(x) === 元.手.H5 ? '' : '行 5,3 に A4 を 足すと 前と 違う ' + x.前.slice(0, 200);
  },
  async H6(XE) {
    const bytes = await 本('<row r="1"><c r="A1"><v>1</v></c></row>');
    for (const a of ['XFE1', 'A1048577']) {
      const b = await XE.open(bytes.slice());
      let e = ''; try { await XE.setValues(b, 'S', { B1: n(2), [a]: n(1) }, よい); } catch (x) { e = x.message; }
      if (!e.includes('シートの 端を こえる マス（' + a + '）')) return a + ' が 止まらない ' + e;
      /* 数え札が 0・[] で 用意されるのは よい＝書いた 物が 無い 事を 見る */
      if (Object.keys(b.dirty).length || b.書いた数 || (b.書けなかった || []).length || (b.sst && (b.sst.added || []).length)) return a + ' を 断ったのに 残った';
    }
    const ok = await 走る(XE, bytes, 'S', [{ XFD1: n(1), A1048576: n(2) }]);
    return ok.前.startsWith('ERR') || !/r="XFD1"/.test(ok.前.replace(/\\/g, '')) || !/r="A1048576"/.test(ok.前.replace(/\\/g, '')) ? '端の マスが 書けない ' + ok.前.slice(0, 100) : '';
  },
  /* 集計行の 字は 表の 部品の 札も 替わる・ほかの 所の 字は 表を 触らない */
  async H7(XE) {
    const z = ZipSurgeon.read(読む('table-refs-sample.xlsx'));
    let 見た = 0;
    const b0 = await XE.open(読む('table-refs-sample.xlsx'));
    for (const sh of b0.sheets) {
      const rels = sh.part.replace(/([^/]+)$/, '_rels/$1.rels');
      if (!z.names().includes(rels)) continue;
      for (const m of (await z.text(rels)).matchAll(/Target="[^"]*(tables\/[^"]+)"/g)) {
        const 部 = 'xl/' + m[1], t = await z.text(部), q = t.match(/<table\b[^>]*>/)[0];
        const ref = q.match(/\sref="([A-Z]+)\d+:[A-Z]+(\d+)"/);
        if (!/totalsRowCount="1"/.test(q)) continue;
        見た++;
        const 書く = async (a) => { const b = await XE.open(読む('table-refs-sample.xlsx')); await XE.setValues(b, sh.name, { [a]: { v: '合計の札', t: 's' } }, よい); await XE.save(b); return (b.dirty[部] || ''); };
        if (!(await 書く(ref[1] + ref[2])).includes('totalsRowLabel="合計の札"')) return '集計行の 字が 表に 入らない ' + ref[0];
        if ((await 書く(ref[1] + (+ref[2] + 30))).includes('合計の札')) return '外の 字が 表に 入った';
      }
    }
    return 見た ? '' : '集計行の 在る 表が 見本に 無い';
  },
};

const 壊し方 = [
  ['片の 番号を 1つ ずらす', ['片[m[2]] = { 所: 並び.length };', '片[m[2]] = { 所: 並び.length + 1 };'], 'H1'],
  ['同じ 番地が 2つでも 進む', ['if (片[m[2]]) return null;', ''], 'H3'],
  ['片の 中の 別の マスを 見ない', ["if (/<c[\\s\\/>]/.test(m[4] || '')) return null;", ''], 'H3'],
  ['足した 行を 表に 載せない', ["行の表[p.r] = 行;\n", '\n'], 'H2'],
  ['集計の 行を 先に 選ばない', ['if (当たり.length && !式が残るか(xml, w.addr))', 'if (!self.__式(式が残るか)(xml, w.addr))'], 'H4'],
  ['集計の 行を いつも 外す', ['if (当たり.length && !式が残るか(xml, w.addr))', 'if (false)'], 'H7'],
  ['最後の 行だけ 見て 足す', ['if (p.r > 大行) 大行 = p.r; else for', 'if (p.r > 行たち[行たち.length - 1].r) 大行 = p.r; else for'], 'H5'],
  ['シートの 端を 見ない', ['if (p.r < 1 || p.r > 1048576 || p.c < 1 || p.c > 16384) throw', 'if (false) throw'], 'H6'],
  ['速い 道を 使わない', ['if (数 !== Object.keys(要る).length) return null;', 'return null;'], 'H3'],
];

async function 一つ(名, XE) { try { return await 試験[名](XE); } catch (e) { return '投げた: ' + e.message; } }
let 悪い = 0;
if (process.argv.includes('--self-test')) {
  for (const [名, 壊す, t] of 壊し方) {
    const 赤 = await 一つ(t, 組む(壊す));
    if (!赤) 悪い++;
    console.log((赤 ? '✓ 赤に なる ' : '✗ 気づかない ') + t + ' ' + 名 + (赤 ? ' ／ ' + 赤.slice(0, 120) : ''));
  }
  console.log(悪い ? '✗ ' + 悪い + '本 気づかない' : '✓ ' + 壊し方.length + '本 全部 赤に なる');
} else {
  const XE = 組む();
  for (const 名 of Object.keys(試験)) { const t = Date.now(), 赤 = await 一つ(名, XE); if (赤) 悪い++; console.log((赤 ? '✗ ' : '✓ ') + 名 + (赤 ? ' ' + 赤 : '') + ' ' + (Date.now() - t) + 'ms'); }
  console.log(悪い ? '赤 ' + 悪い : '緑 ' + Object.keys(試験).length + '/' + Object.keys(試験).length);
}
process.exit(悪い ? 1 : 0);
