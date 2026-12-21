/* sheetname.test.mjs — ★シート名に & ' " < > 等が 在る .xlsx を 開いて 保存できる★（2026-12-22 SHEETNAME v5 紙 T2〜T6）
 *
 * 紙＝memory/sadame_exally_sheetname_v5_2026-12-22.md。本物の js/book-open.js・lib/xlsx-edit.js・lib/c0i-mon.js・lib/xlsx-kazari.js を 通す。
 * T2 の 正しさは ★中身で 決める★＝板ごとに A1 を 違う 数に して、名で 結んだ 板の 部品の A1 が SheetJS の ws[名].A1 と 同じか を 見る（名の 字の 戻し方を 信じない）。
 *
 * T1＝実 Excel：tests/fixtures/sheetname/t1.xlsx（mk-t1.ps1 で Excel が 作った）を 開いて 直して 保存 → check-t1.ps1 で Excel が 開いた 記し com-t1.json。
 *   取り直し: node tests/sheetname.test.mjs --make-com <dir>（<dir>/t1-out.xlsx と 指紋）→ powershell -File tests/fixtures/sheetname/check-t1.ps1 <dir>/t1-out.xlsx tests/fixtures/sheetname/com-t1.json → 指紋を com-t1.json の "指紋" に 足す。
 *   ふだんは 今の 部品で 同じ 手を 打った 出力の 指紋が 記しと 同じか を 見る（違えば 取り直す）
 * 使い方: node tests/sheetname.test.mjs [--self-test]   （--self-test＝わざと 壊して 赤くなるかを 見る。T2 の 結びを ずらす 技も 入る）
 */
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const XLSX = require(path.join(ROOT, 'lib/xlsx.full.min.js'));
const ZipSurgeon = require(path.join(ROOT, 'lib/zip-surgeon.js'));
const HFns = require(path.join(ROOT, 'hyperformula.full.min.js'));
const HF = HFns.HyperFormula || HFns;

function 読む(file, 壊す) {
  let s = fs.readFileSync(path.join(ROOT, file), 'utf8');
  for (const b of (壊す || [])) {
    if ((b[2] || 'lib/xlsx-edit.js') !== file) continue;
    const n = s.split(b[0]).length - 1;
    if (n !== 1) throw new Error('壊す所が ' + n + '個: ' + b[0]);
    s = s.replace(b[0], b[1]);
  }
  return s;
}
function 載せる(file, 壊す) {
  const m = { exports: {} };
  new Function('module', 'require', 'self', 読む(file, 壊す))(m, (p) => p.includes('zip-surgeon') ? ZipSurgeon : p.startsWith('./') ? 載せる('lib/' + p.slice(2), 壊す) : require(p), {});
  return m.exports;
}
function 組む(opts = {}) {
  const 壊す = opts.壊す || [];
  const XE = 載せる('lib/xlsx-edit.js', 壊す);
  const box = { XLSX, ZipSurgeon, XlsxEdit: XE, AyamariTeisuu: 載せる('lib/ayamari-teisuu.js', 壊す), C0iMon: 載せる('lib/c0i-mon.js', 壊す),
    XlsxKazari: require(path.join(ROOT, 'lib/xlsx-kazari.js')) };
  const hf = HF.buildEmpty({ licenseKey: 'gpl-v3' });
  for (const nm of ['R&D', "O'Brien", 'a"b', 'x<y>z', '普通', 'Q&A"1']) hf.addSheet(nm);
  box.hf = hf;
  new Function('self', 'window', 読む('js/book-open.js', 壊す) + '\n;self.__BookOpen = self.BookOpen;')(box, box);
  return { XE, BO: box.__BookOpen, box };
}

/* ── 本を 作る：SheetJS で S0..Sn を 書いて、workbook.xml の 名の 属を 生の 字に 差し替える ── */
/* 板: { raw: 属の 生の 字, a1: 数, zero?: 真なら showZeros="0" } ／ 形: { xr, 逆, 並べ替え, rid番, 空白 } */
async function 本(板たち, 形 = {}) {
  const wb = XLSX.utils.book_new();
  板たち.forEach((b, i) => XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([[b.a1]]), 'S' + i));
  const z = ZipSurgeon.read(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })));
  let wx = await z.text('xl/workbook.xml'), rels = await z.text('xl/_rels/workbook.xml.rels');
  const n = 板たち.length;
  /* rId を 付け替える（rels と workbook の 両方 同じ 写し） */
  const rid新 = 形.rid番 || 板たち.map((_, i) => i);
  const 古rid = [];
  wx = wx.replace(/<sheet\b[^>]*\/>/g, (t) => { 古rid.push((t.match(/r:id="([^"]*)"/) || [])[1]); return t; });
  const 写し = {}; 古rid.forEach((r, i) => { 写し[r] = 'rIdX' + (rid新[i] + 7); });
  wx = wx.replace(/r:id="([^"]*)"/g, (a, r) => 写し[r] ? 'r:id="' + 写し[r] + '"' : a);
  rels = rels.replace(/Id="([^"]*)"/g, (a, r) => 写し[r] ? 'Id="' + 写し[r] + '"' : a);
  if (形.並べ替え) {
    const 行 = rels.match(/<Relationship\b[^>]*\/>/g);
    const 組 = 行.slice().reverse();
    let k = 0; rels = rels.replace(/<Relationship\b[^>]*\/>/g, () => 組[k++]);
  }
  let i = 0;
  wx = wx.replace(/<sheet\b[^>]*\/>/g, (t) => {
    const b = 板たち[i++];
    const id = (t.match(/sheetId="([^"]*)"/) || [])[1], rid = (t.match(/r:id="([^"]*)"/) || [])[1];
    const sp = 形.空白 ? '\n  ' : ' ';
    const 名 = 'name="' + b.raw + '"';
    let 属 = 形.逆 ? ['r:id="' + rid + '"', 'sheetId="' + id + '"', 名] : [名, 'sheetId="' + id + '"', 'r:id="' + rid + '"'];
    if (形.xr) 属 = ['xr:name="zz' + i + '"'].concat(属);
    return '<sheet' + sp + 属.join(sp) + '/>';
  });
  if (形.xr && !/xmlns:xr=/.test(wx)) wx = wx.replace('<workbook ', '<workbook xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" ');
  z.replaceText('xl/workbook.xml', wx);
  z.replaceText('xl/_rels/workbook.xml.rels', rels);
  for (let j = 0; j < n; j++) {
    if (!板たち[j].zero) continue;
    const p = 'xl/worksheets/sheet' + (j + 1) + '.xml';
    let t = await z.text(p);
    t = /<sheetView\b/.test(t) ? t.replace(/<sheetView\b/, '<sheetView showZeros="0"') : t.replace(/<sheetData/, '<sheetViews><sheetView showZeros="0" workbookViewId="0"/></sheetViews><sheetData');
    z.replaceText(p, t);
  }
  const b = await z.build();
  return new Uint8Array(b.bytes || b);
}
const A1を読む = (t) => ((t.match(/<c r="A1"[^>]*>(?:<f>[^<]*<\/f>)?<v>([^<]*)<\/v>/) || [])[1]);

/* ── T2：結びの 正しさ（中身で） ── */
async function 結びを確かめる(G, bytes) {
  let wb;
  try { wb = XLSX.read(bytes, { type: 'array' }); } catch (e) { return { 型: '読めない' }; }
  let book;
  try { book = await G.XE.open(bytes); } catch (e) { return { 型: '開けない' }; }
  const 前 = book.sheets.map((s) => s.name);
  const ids = (wb.Workbook && wb.Workbook.Sheets || []).map((x) => x && typeof x.id === 'string' ? x.id : '');
  const ok = G.XE.名を合わせる(book, wb.SheetNames, ids);
  if (!ok) {
    const 今 = book.sheets.map((s) => s.name);
    return { 型: '今日', 赤: 今.join('\u0001') === 前.join('\u0001') ? '' : '結ばないのに 名が 変わった ' + JSON.stringify(今) };
  }
  for (const s of book.sheets) {
    const ws = wb.Sheets[s.name];
    if (!ws) return { 型: '結んだ', 赤: 'SheetJS に 無い 名 ' + JSON.stringify(s.name) };
    const 部品 = A1を読む(await book.zip.text(s.part));
    const 見る = ws.A1 ? String(ws.A1.v) : undefined;
    if (部品 !== 見る) return { 型: '結んだ', 赤: JSON.stringify(s.name) + ' 部品 A1=' + 部品 + ' SheetJS A1=' + 見る };
  }
  return { 型: '結んだ', 赤: '' };
}
const 名の種 = ['R&amp;D', '&#38;x', '&#x26;y', "O'Brien", 'a&quot;b', 'x&lt;y&gt;z', '&AMP;Q', '&lt;![CDATA[c]]&gt;', '普通', 'Plain', '&amp;amp;', 'Sheet1', 'sheet1', '表 2', '&apos;q'];
function 乱(seed) { return () => { seed |= 0; seed = seed + 0x6D2B79F5 | 0; let t = Math.imul(seed ^ seed >>> 15, 1 | seed); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296; }; }
/* 必ず 結ぶ 本（結ばなければ 赤） */
const 結ぶ本 = [
  ['R&D と 普通', [{ raw: 'R&amp;D' }, { raw: '普通' }], {}],
  ['5種', [{ raw: 'R&amp;D' }, { raw: "O'Brien" }, { raw: 'a&quot;b' }, { raw: 'x&lt;y&gt;z' }, { raw: '普通' }], {}],
  ['数の 参照 &#38;', [{ raw: '&#38;x' }, { raw: '&#x26;y' }, { raw: 'P' }], {}],
  ['rId を 逆に', [{ raw: 'R&amp;D' }, { raw: 'B' }, { raw: 'C' }], { rid番: [2, 1, 0] }],
  ['rels を 逆に 並べる', [{ raw: 'R&amp;D' }, { raw: 'B' }, { raw: 'C' }], { 並べ替え: true, rid番: [1, 2, 0] }],
  ['xr:name が 前に 在る', [{ raw: 'R&amp;D' }, { raw: 'B' }], { xr: true }],
  ['属の 並びが 逆・改行', [{ raw: 'R&amp;D' }, { raw: 'B' }], { 逆: true, 空白: true }],
  ['CDATA の 字', [{ raw: '&lt;![CDATA[c]]&gt;' }, { raw: 'B' }], {}],
];

const T1 = path.join(ROOT, 'tests/fixtures/sheetname/t1.xlsx'), T1記し = path.join(ROOT, 'tests/fixtures/sheetname/com-t1.json');
const 普 = '\u666E\u901A';
async function 中身の指紋(b) {
  const z = ZipSurgeon.read(b), h = crypto.createHash('sha256');
  for (const n of z.names()) { h.update(n + '\0'); h.update(await z.bytes(n)); h.update('\0'); }
  return h.digest('hex').slice(0, 16);
}
/* T1 の 手：R&D A2=7・普通 A2=8・R&D B1 =A1*2・板 Q&A"1（A1=66）と A$&B（A1=77）を 足す */
async function T1を打つ(G) {
  const r = await 開く(G, new Uint8Array(fs.readFileSync(T1)));
  const rd = r.sheets.find((x) => x.name === 'R&D'), fu = r.sheets.find((x) => x.name === 普);
  if (!rd || !fu) throw new Error('板が 無い ' + JSON.stringify(r.sheets.map((x) => x.name)));
  打つ(G.BO, rd, '1,0', '7', '7'); 打つ(G.BO, fu, '1,0', '8', '8'); 打つ(G.BO, rd, '0,1', '=A1*2', '22');
  r.sheets.push({ name: 'Q&A"1', data: { '0,0': { v: '66', f: '66', d: '66' } } });
  r.sheets.push({ name: 'A$&B', data: { '0,0': { v: '77', f: '77', d: '77' } } });
  return { r, out: await 出す(G, r) };
}

const 試験 = [
  ['T1o 実 Excel の R&D を 開く＝A1 の 塗り と 隠した 行3 が 見える', async (G) => {
    const r = await 開く(G, new Uint8Array(fs.readFileSync(T1)));
    const rd = r.sheets.find((x) => x.name === 'R&D');
    if (!rd) return 'R&D が 無い';
    const bg = rd.data['0,0'] && rd.data['0,0'].bgColor;
    if (!bg || !/^#?ffff00$/i.test(String(bg))) return 'A1 の 塗り=' + bg;
    if (!rd.hiddenRows || !rd.hiddenRows[2]) return '行3 が 隠れない ' + JSON.stringify(rd.hiddenRows);
    return '';
  }],
  ['T1c 実 Excel が 開いた 記し（直しなし・7枚・値・B1 は 式・触らない 板は 同じ 中身）＋今の 出力が 記しと 同じ', async (G) => {
    const { out } = await T1を打つ(G);
    let 記;
    try { 記 = JSON.parse(fs.readFileSync(T1記し, 'utf8').replace(/^\uFEFF/, '')); } catch (e) { return '記しが 無い（--make-com で 取る）'; }
    const 今 = await 中身の指紋(out);
    if (記.指紋 !== 今) return '今の 出力が 記しと 違う ' + 今 + '≠' + 記.指紋 + '（取り直す）';
    if (!記.opened || 記.repaired || 記.err) return 'Excel：' + JSON.stringify({ opened: 記.opened, repaired: 記.repaired, err: 記.err });
    const 名 = 記.sheets.map((x) => x.name);
    const 期待 = ['R&D', "O'Brien", 'a"b', 'x<y>z', 普, 'Q&A"1', 'A$&B'];
    if (JSON.stringify(名) !== JSON.stringify(期待)) return '名 ' + JSON.stringify(名);
    const A1 = [11, 22, 33, 44, 55, 66, 77];
    for (let i = 0; i < 7; i++) if (記.sheets[i].A1 !== A1[i]) return 期待[i] + ' A1=' + 記.sheets[i].A1;
    const rd = 記.sheets[0];
    if (rd.A2 !== 7 || 記.sheets[4].A2 !== 8) return 'A2 ' + rd.A2 + '/' + 記.sheets[4].A2;
    if (!rd.B1f || rd.B1 !== 22 || rd.B1formula !== '=A1*2') return 'R&D B1 ' + JSON.stringify([rd.B1f, rd.B1, rd.B1formula]);
    if (rd.A1color !== 65535 || !rd.row3hidden) return 'R&D の 塗り・隠しが 消えた ' + JSON.stringify([rd.A1color, rd.row3hidden]);
    /* 触らない 板（O'Brien・a"b・x<y>z）の 部品は 同じ 中身 */
    const a = ZipSurgeon.read(new Uint8Array(fs.readFileSync(T1))), b = ZipSurgeon.read(out);
    for (const p of ['xl/worksheets/sheet2.xml', 'xl/worksheets/sheet3.xml', 'xl/worksheets/sheet4.xml']) if (Buffer.compare(Buffer.from(await a.bytes(p)), Buffer.from(await b.bytes(p))) !== 0) return '触らない 部品が 違う ' + p;
    return '';
  }],
  ['T2 結び（決めた 本＋300 の 乱れ）', async (G) => {
    let 作った = 0, 読めた = 0, 結んだ = 0, 今日 = 0;
    for (const [名, 板, 形] of 結ぶ本) {
      const r = await 結びを確かめる(G, await 本(板.map((b, i) => Object.assign({ a1: 1000 + i }, b)), 形));
      作った++;
      if (r.型 !== '結んだ') return 名 + '：結ばない（' + r.型 + '）';
      if (r.赤) return 名 + '：' + r.赤;
      読めた++; 結んだ++;
    }
    const R = 乱(20261222);
    for (let k = 0; k < 300; k++) {
      const n = 1 + Math.floor(R() * 5);
      const 板 = Array.from({ length: n }, (_, i) => ({ raw: 名の種[Math.floor(R() * 名の種.length)], a1: 2000 + k * 10 + i }));
      const rid番 = Array.from({ length: n }, (_, i) => i).sort(() => R() - 0.5);
      const 形 = { rid番, 並べ替え: R() < 0.5, xr: R() < 0.3, 逆: R() < 0.3, 空白: R() < 0.3 };
      const r = await 結びを確かめる(G, await 本(板, 形));
      作った++;
      if (r.型 === '読めない' || r.型 === '開けない') continue;
      読めた++;
      if (r.赤) return '乱れ ' + k + ' ' + JSON.stringify(板.map((b) => b.raw)) + ' ' + JSON.stringify(形) + '：' + r.赤;
      if (r.型 === '結んだ') 結んだ++; else 今日++;
    }
    console.log('  T2 作った ' + 作った + '・読めた ' + 読めた + '・結んだ ' + 結んだ + '・今日の まま ' + 今日);
    if (結んだ < 100) return '結んだ 数が 少なすぎる ' + 結んだ;
    return '';
  }],
  ['T2u 結ばない 形＝false・名は 1つも 変えない', async (G) => {
    const 板 = () => ({ sheets: [{ name: 'R&amp;D', rid: 'rId1' }, { name: 'B', rid: 'rId2' }] });
    const 形 = [
      ['id が 重なる', ['R&D', 'B'], ['rId1', 'rId1']],
      ['数が 違う', ['R&D'], ['rId1']],
      ['id が 空', ['R&D', 'B'], ['rId1', '']],
      ['id が 板に 無い', ['R&D', 'B'], ['rId1', 'rId9']],
      ['名が 大小 だけ 違う 2枚', ['Q', 'q'], ['rId1', 'rId2']],
      ['名が 空', ['R&D', ''], ['rId1', 'rId2']],
    ];
    for (const [名, names, ids] of 形) {
      const b = 板();
      if (G.XE.名を合わせる(b, names, ids) !== false) return 名 + '：結んだ';
      if (b.sheets[0].name !== 'R&amp;D' || b.sheets[1].name !== 'B') return 名 + '：名が 変わった';
    }
    const b = 板();
    if (!G.XE.名を合わせる(b, ['B', 'R&D'], ['rId2', 'rId1']) || b.sheets[0].name !== 'R&D' || b.sheets[1].name !== 'B') return 'id で 結ばない（並びを 信じた）';
    return '';
  }],
  ['T2o 開いた 時の 表＝R&D の ゼロを 隠す が 効く', async (G) => {
    const r = await 開く(G, await 本([{ raw: 'R&amp;D', a1: 1, zero: true }, { raw: '普通', a1: 2, zero: true }]));
    const s = r.sheets.find((x) => x.name === 'R&D');
    if (!s) return 'R&D が 無い ' + JSON.stringify(r.sheets.map((x) => x.name));
    if (s.ゼロを隠す !== true) return 'R&D の ゼロを隠す=' + s.ゼロを隠す;
    return '';
  }],
  ['T3 元の 板に 何も 書かない 保存（空の 板を 足すだけ）＝書いた数 0・元の 部品は 同じ 中身', async (G) => {
    const 元 = await 本([{ raw: 'R&amp;D', a1: 1 }, { raw: "O'Brien", a1: 2 }, { raw: '普通', a1: 3 }]);
    const r = await 開く(G, 元);
    r.sheets.push({ name: '空', data: {} });
    const res = await G.BO.saveOpened(r.sheets);
    if (res.log && res.log.noChange) return '変わっていない 扱い（saveXlsxLike を 通らない）';
    if (res.書いた数 !== 0) return '書いた数=' + res.書いた数;
    const out = new Uint8Array(res.bytes || res);
    const a = ZipSurgeon.read(元), b = ZipSurgeon.read(out);
    for (const n of a.names()) if (!/^(xl\/workbook\.xml|xl\/_rels\/workbook\.xml\.rels|\[Content_Types\]\.xml)$/.test(n) && Buffer.compare(Buffer.from(await a.bytes(n)), Buffer.from(await b.bytes(n))) !== 0) return '部品が 違う ' + n;
    return '';
  }],
  ['T3b R&D と 普通 の マスを 直して 保存できる', async (G) => {
    const r = await 開く(G, await 本([{ raw: 'R&amp;D', a1: 1 }, { raw: '普通', a1: 2 }]));
    for (const nm of ['R&D', '普通']) 打つ(G.BO, r.sheets.find((x) => x.name === nm), '1,0', '55', '55');
    let res;
    try { res = await G.BO.saveOpened(r.sheets); } catch (e) { return '保存が 断られた ' + (e && e.message); }
    const wb = XLSX.read(new Uint8Array(res.bytes || res), { type: 'array' });
    for (const nm of ['R&D', '普通']) if (!wb.Sheets[nm] || !wb.Sheets[nm].A2 || wb.Sheets[nm].A2.v !== 55) return nm + ' A2 が 入らない';
    if (res.書いた数 !== 2) return '書いた数=' + res.書いた数;
    return '';
  }],
  ['T4a 元の 板 R&D に 打った 新しい 式 → <f>（守りが 名で 引ける）', async (G) => {
    const r = await 開く(G, await 本([{ raw: 'R&amp;D', a1: 1 }, { raw: '普通', a1: 2 }]));
    打つ(G.BO, r.sheets.find((x) => x.name === 'R&D'), '0,2', '=1+2', '3');
    const out = await 出す(G, r);
    const t = await 板の部品(out, 'R&D');
    if (!/<c r="C1"[^>]*><f>1\+2<\/f><v>3<\/v><\/c>/.test(t)) return 'C1 ' + (t.match(/<c r="C1"[\s\S]*?<\/c>/) || ['無い'])[0];
    return '';
  }],
  ['T4b 元の 板で 守りが 引けない → <f> を 書かない（値だけ）', async (G) => {
    const r = await 開く(G, await 本([{ raw: 'R&amp;D', a1: 1 }, { raw: '普通', a1: 2 }]));
    delete G.BO.current().c0i守り['R&D'];
    打つ(G.BO, r.sheets.find((x) => x.name === 'R&D'), '0,2', '=1+2', '3');
    const t = await 板の部品(await 出す(G, r), 'R&D');
    if (/<c r="C1"[^>]*><f>/.test(t)) return '守りが 無いのに <f> を 書いた';
    if (!/<c r="C1"[^>]*><v>3<\/v><\/c>/.test(t)) return 'C1 の 値が 無い ' + (t.match(/<c r="C1"[\s\S]*?<\/c>/) || ['無い'])[0];
    return '';
  }],
  ['T4c 足した 板 Q&A"1 の 式 → <f>（守りは 要らない）', async (G) => {
    const r = await 開く(G, await 本([{ raw: 'R&amp;D', a1: 1 }]));
    r.sheets.push({ name: 'Q&A"1', data: { '0,0': { v: '=1+2', f: '=1+2', d: '3' } } });
    const out = await 出す(G, r);
    const t = await 板の部品(out, 'Q&A"1');
    if (!/<c r="A1"[^>]*><f>1\+2<\/f><v>3<\/v><\/c>/.test(t)) return 'A1 ' + (t.match(/<c r="A1"[\s\S]*?<\/c>/) || ['無い'])[0];
    return '';
  }],
  ['T5 U+0001 の 名は 断る（ファイルを 出さない）・タブは 今日の まま 出る', async (G) => {
    const r = await 開く(G, await 本([{ raw: '普通', a1: 1 }]));
    r.sheets.push({ name: 'a\u0001b', data: { '0,0': { v: '1', f: '1', d: '1' } } });
    let 出た = null, 言葉 = '';
    try { 出た = await G.BO.saveOpened(r.sheets); } catch (e) { 言葉 = String(e && e.message); }
    if (出た) return 'U+0001 で ファイルが 出た';
    if (!/このシート名は Excel に書けません/.test(言葉)) return '断りの 言葉が 違う ' + 言葉;
    const r2 = await 開く(G, await 本([{ raw: '普通', a1: 1 }]));
    r2.sheets.push({ name: 'a\tb', data: { '0,0': { v: '1', f: '1', d: '1' } } });
    const wb = XLSX.read(await 出す(G, r2), { type: 'array' });
    if (wb.SheetNames.indexOf('a\tb') < 0) return 'タブの 名が 出ない ' + JSON.stringify(wb.SheetNames);
    return '';
  }],
  ['T6 足した 板の 名 $& $\' " < & が その まま', async (G) => {
    const 名たち = ['A$&B', "C$'D", 'E$`F', 'a"b2', 'x<y>&z', 'G$$H'];
    const r = await 開く(G, await 本([{ raw: '普通', a1: 1 }]));
    名たち.forEach((nm, i) => r.sheets.push({ name: nm, data: { '0,0': { v: String(i + 10), f: String(i + 10), d: String(i + 10) } } }));
    const out = await 出す(G, r);
    const wb = XLSX.read(out, { type: 'array' });
    const 期待 = ['普通'].concat(名たち);
    if (JSON.stringify(wb.SheetNames) !== JSON.stringify(期待)) return '名 ' + JSON.stringify(wb.SheetNames);
    for (let i = 0; i < 名たち.length; i++) if (!wb.Sheets[名たち[i]].A1 || wb.Sheets[名たち[i]].A1.v !== i + 10) return 名たち[i] + ' A1';
    const wx = await ZipSurgeon.read(out).text('xl/workbook.xml');
    if (wx.indexOf('name="a&quot;b2"') < 0) return '" が &quot; に ならない';
    return '';
  }],
  ['T7 大文字 小文字 だけ 違う 名は 足さない', async (G) => {
    const book = await G.XE.open(await 本([{ raw: 'R&amp;D', a1: 1 }]));
    const wb = XLSX.read(await 本([{ raw: 'R&amp;D', a1: 1 }]), { type: 'array' });
    G.XE.名を合わせる(book, wb.SheetNames, wb.Workbook.Sheets.map((x) => x.id));
    try { G.XE.板を足す(book, 'r&d', {}); } catch (e) { return /もう在る板/.test(e.message) ? '' : '言葉 ' + e.message; }
    return 'r&d を 足した';
  }],
];

/* ── 道具 ── */
const 偽 = (b) => ({ name: 's.xlsx', arrayBuffer: () => Promise.resolve(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)) });
function 打つ(BO, sh, key, v, d) {
  const 前 = sh.data[key];
  sh.data[key] = Object.assign({}, 前 || {}, { v: String(v), f: String(v), d: d === undefined ? String(v) : d });
  if (sh.data[key] !== 前) BO.打った(sh, key);
}
async function 開く(G, bytes) {
  G.BO.reset();
  const r = await G.BO.openFile(偽(bytes));
  if (G.BO.c0i守りを待つ) await G.BO.c0i守りを待つ();
  return r;
}
async function 出す(G, r) { const res = await G.BO.saveOpened(r.sheets); return new Uint8Array(res.bytes || res); }
async function 板の部品(out, 名) {
  const book = await 組む().XE.open(out);
  const wb = XLSX.read(out, { type: 'array' });
  組む().XE.名を合わせる(book, wb.SheetNames, wb.Workbook.Sheets.map((x) => x.id));
  const s = book.sheets.find((x) => x.name === 名);
  return s ? book.zip.text(s.part) : '';
}

async function 回す(作る) {
  const 赤 = [];
  for (const [名, f] of 試験) {
    let r;
    try { r = await f(作る({})); } catch (e) { r = '投げた: ' + (e && e.stack || e); }
    if (r) 赤.push(名 + '：' + r);
  }
  return 赤;
}

/* わざと 壊す（[名, [探す, 替える, ファイル], 赤くなる 試験]） */
const 壊し方 = [
  ['★技★ 結びを 1つ ずらす', ['for (i = 0; i < n; i++) book.sheets[先[ids[i]]].name = names[i];', 'for (i = 0; i < n; i++) book.sheets[先[ids[(i + 1) % n]]].name = names[i];'], 'T2 '],
  ['id の 重なりを 見ない', ["Object.prototype.hasOwnProperty.call(先, ids[i])) return false;", "false) return false;"], 'T2u'],
  ['開いた 時に 結ばない', ['名を合わせる(book, wb.SheetNames, 板のid(wb));', ';', 'js/book-open.js'], 'T2o'],
  ['保存で 結ばない', ['名を合わせる(book, opened.sheetNames, opened.sheetIds);   /* ★SHEETNAME R2★ */', ';', 'js/book-open.js'], 'T3b'],
  ['守りで 結ばない', ['名を合わせる(book, op.sheetNames, op.sheetIds); return XE.c0iの守り(book);', 'return XE.c0iの守り(book);', 'js/book-open.js'], 'T4a'],
  /* R3 の 書いた数 0 始め は 壊しても 赤に ならない（測った：変わった 元の 板は 必ず setValues が 0 から 数える・足した 板の 道も 0 から 足す）＝今は 届かない 守り。技に 入れない */
  ['守りが 無ければ 通す（fail-open）', ['if (opened.sheetNames.indexOf(sh.name) >= 0) { if (!守 || 守(a1)) return null; }', 'if (守 && 守(a1)) return null;', 'js/book-open.js'], 'T4b'],
  ['足した 板にも 守りを 求める', ['if (opened.sheetNames.indexOf(sh.name) >= 0) { if (!守 || 守(a1)) return null; }', 'if (!守 || 守(a1)) return null;', 'js/book-open.js'], 'T4c'],
  ['XML に 書けない 字を 断らない', ["throw new Error('このシート名は Excel に書けません: '", "void ('このシート名は Excel に書けません: '"], 'T5'],
  ['置き換えを 字で 渡す', ["book.workbookXml = book.workbookXml.replace('</sheets>', function () { return 足す行; });", "book.workbookXml = book.workbookXml.replace('</sheets>', 足す行);"], 'T6'],
  ['" を 戻さない', ["'<sheet name=\"' + 属の字(name) + '\"", "'<sheet name=\"' + esc(name) + '\""], 'T6'],
  ['名の 重なりを 見ない', ['if (Object.prototype.hasOwnProperty.call(名の先, 小)) return false;', ''], 'T2u'],
  ['並びで 結ぶ', ['for (i = 0; i < n; i++) book.sheets[先[ids[i]]].name = names[i];', 'for (i = 0; i < n; i++) book.sheets[i].name = names[i];'], 'T2u'],
  ['大文字 小文字を 見る', ['if (String(book.sheets[i].name).toLowerCase() === String(name).toLowerCase())', 'if (book.sheets[i].name === name)'], 'T7'],
];

const 作り = process.argv.indexOf('--make-com');
if (作り > 0) {
  const dir = process.argv[作り + 1];
  if (!dir) { console.log('--make-com <dir>'); process.exit(2); }
  fs.mkdirSync(dir, { recursive: true });
  const { out } = await T1を打つ(組む());
  fs.writeFileSync(path.join(dir, 't1-out.xlsx'), out);
  console.log('wrote ' + path.join(dir, 't1-out.xlsx') + ' 指紋 ' + await 中身の指紋(out));
} else if (process.argv.includes('--self-test')) {
  let 空振り = 0;
  for (const [名, 壊す, 赤くなる] of 壊し方) {
    const 赤 = await 回す((o) => 組む(Object.assign({}, o, { 壊す: [壊す] })));
    const ok = 赤.some((x) => x.startsWith(赤くなる));
    console.log((ok ? 'ok   ' : 'NG   ') + 名 + ' → ' + (ok ? 赤くなる.trim() + ' 赤' : '赤くならない ' + JSON.stringify(赤.map((x) => x.slice(0, 40)))));
    if (!ok) 空振り++;
  }
  if (空振り) { console.log('self-test: 空振り ' + 空振り); process.exit(1); }
  console.log('self-test: ' + 壊し方.length + '/' + 壊し方.length);
} else {
  const 赤 = await 回す(組む);
  for (const x of 赤) console.log('NG  ' + x);
  console.log(赤.length ? '赤 ' + 赤.length + '/' + 試験.length : '緑 ' + 試験.length + '/' + 試験.length);
  process.exit(赤.length ? 1 : 0);
}
