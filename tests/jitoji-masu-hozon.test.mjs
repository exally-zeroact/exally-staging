/* jitoji-masu-hozon.test.mjs — ★開いた .xlsx の 書式だけの 空きマス（自己閉じ <c r s/>）に 打って 保存しても 壊れた ファイルに ならない★（2026-12-19 c0k）
 *
 * ★前に 起きて いた 事（本番 9061a64b）★
 *   lib/xlsx-edit.js setCell の 正規表現 `<c\b([^>]*\br="A2"[^>]*)(/>|>([\s\S]*?)</c>)` が
 *   `<c r="A2" s="0"/>` の '/' まで 食い、★次の マスの </c> まで★ 取った。
 *   出た 物＝`<c r="A2" s="0"/><v>9</v></c>`＋次の マスが 消える＝Excel が 開けない ファイル。
 * ★決め（紙 sadame_exally_c0k_jitoji_masu_2026-12-19.md v2）★
 *   R1 自己閉じの マスは そのマス だけ 替える（s= は 残す・'/' を 残さない）。
 *   R3 取った 範囲の 中に 別の <c が 在れば 投げる（rich text の <color> 等 では 投げない）。
 *   期待する sheetData は ★手で 書いた★。
 *
 * 使い方: node tests/jitoji-masu-hozon.test.mjs [--self-test]
 */
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const XLSX = require(path.join(ROOT, 'lib/xlsx.full.min.js'));
const ZipSurgeon = require(path.join(ROOT, 'lib/zip-surgeon.js'));

function 組む(壊す) {
  let s = fs.readFileSync(path.join(ROOT, 'lib/xlsx-edit.js'), 'utf8');
  for (const [前, 後] of 壊す || []) {
    const n = s.split(前).length - 1;
    if (n !== 1) throw new Error('壊す所が ' + n + '個');
    s = s.replace(前, () => 後);
  }
  const m = { exports: {} };
  new Function('module', 'require', 'self', s)(m, (p) => p.includes('zip-surgeon') ? ZipSurgeon : require(p), {});
  return m.exports;
}

const 行1 = '<row r="1"><c r="A1" t="s"><v>0</v></c></row>';
/* 行2 を 手で 書いた 本（sharedStrings に 'x' が 1つ） */
async function 本(行2) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['x']]), 'S');
  const z = ZipSurgeon.read(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', bookSST: true })));
  const part = z.names().find((n) => /worksheets\/sheet1\.xml$/.test(n));
  let t = await z.text(part);
  t = t.replace(/<sheetData>[\s\S]*<\/sheetData>|<sheetData\/>/, '<sheetData>' + 行1 + '<row r="2">' + 行2 + '</row></sheetData>');
  z.replaceText(part, t);
  const b = await z.build();
  return { bytes: b.bytes || b, part };
}
async function 打って保存(XE, 行2, cells) {
  const { bytes, part } = await 本(行2);
  const book = await XE.open(bytes);
  await XE.setValues(book, 'S', cells);
  const o = await XE.save(book);
  const z = ZipSurgeon.read(o.bytes || o);
  const t = await z.text(part);
  const sst = z.has('xl/sharedStrings.xml') ? await z.text('xl/sharedStrings.xml') : '';
  return { row2: t.match(/<row r="2"[^>]*>([\s\S]*?)<\/row>/)[1], row1: t.match(/<row r="1"[^>]*>([\s\S]*?)<\/row>/)[1], sst, bytes: o.bytes || o };
}

const 試験 = [
  ['T1 自己閉じ s=0 の後ろに B2', async (XE) => {
    const r = await 打って保存(XE, '<c r="A2" s="0"/><c r="B2"><v>5</v></c>', { A2: { v: 9, t: 'n' } });
    return r.row2 === '<c r="A2" s="0"><v>9</v></c><c r="B2"><v>5</v></c>' || r.row2;
  }],
  ['T2 自己閉じ3つの真ん中', async (XE) => {
    const r = await 打って保存(XE, '<c r="A2" s="1"/><c r="B2" s="1"/><c r="C2" s="1"/><c r="D2"><v>5</v></c>', { B2: { v: 7, t: 'n' } });
    return r.row2 === '<c r="A2" s="1"/><c r="B2" s="1"><v>7</v></c><c r="C2" s="1"/><c r="D2"><v>5</v></c>' || r.row2;
  }],
  ['T4a s 無しの自己閉じ', async (XE) => {
    const r = await 打って保存(XE, '<c r="A2"/><c r="B2"><v>5</v></c>', { A2: { v: 9, t: 'n' } });
    return r.row2 === '<c r="A2"><v>9</v></c><c r="B2"><v>5</v></c>' || r.row2;
  }],
  ['T4b s が先・空白付き', async (XE) => {
    const r = await 打って保存(XE, '<c s="3" r="A2" /><c r="B2"><v>5</v></c>', { A2: { v: 9, t: 'n' } });
    return r.row2 === '<c s="3" r="A2"><v>9</v></c><c r="B2"><v>5</v></c>' || r.row2;
  }],
  ['T4c t="s" の自己閉じに字', async (XE) => {
    const r = await 打って保存(XE, '<c r="A2" s="3" t="s"/><c r="B2"><v>5</v></c>', { A2: { v: 'あ', t: 's' } });
    const si = (r.sst.match(/<si>/g) || []).length;
    if (si !== 2 || !/<si><t[^>]*>あ<\/t><\/si>/.test(r.sst)) return 'sst: ' + r.sst;
    return r.row2 === '<c r="A2" s="3" t="s"><v>1</v></c><c r="B2"><v>5</v></c>' || r.row2;
  }],
  ['T5 A2 と AA2（A2 に打つ）', async (XE) => {
    const r = await 打って保存(XE, '<c r="A2" s="1"/><c r="AA2"><v>5</v></c>', { A2: { v: 9, t: 'n' } });
    return r.row2 === '<c r="A2" s="1"><v>9</v></c><c r="AA2"><v>5</v></c>' || r.row2;
  }],
  ['T5b A2 と AA2（AA2 に打つ）', async (XE) => {
    const r = await 打って保存(XE, '<c r="A2" s="1"/><c r="AA2"><v>5</v></c>', { AA2: { v: 8, t: 'n' } });
    return r.row2 === '<c r="A2" s="1"/><c r="AA2"><v>8</v></c>' || r.row2;
  }],
  ['T3 シートの最後が自己閉じ（見張り）', async (XE) => {
    const r = await 打って保存(XE, '<c r="A2" s="1"/>', { A2: { v: 9, t: 'n' } });
    return (r.row2 === '<c r="A2" s="1"><v>9</v></c>' && r.row1 === '<c r="A1" t="s"><v>0</v></c>') || r.row2;
  }],
  ['T6 壊れた元は投げる', async (XE) => {
    try {
      await 打って保存(XE, '<c r="A2"><v>1</v><c r="B2"><v>5</v></c>', { A2: { v: 9, t: 'n' } });
      return '投げなかった';
    } catch (e) {
      const m = String(e && e.message);
      return (m.includes('A2') && m.includes('Excel で一度開いて保存し直して') && m.includes('「S」')) || ('字: ' + m);
    }
  }],
  ['T6b rich text では投げない', async (XE) => {
    const rich = '<c r="A2" t="inlineStr"><is><r><rPr><color rgb="FFFF0000"/><charset val="128"/></rPr><t>赤</t></r></is></c>';
    const r = await 打って保存(XE, rich + '<c r="B2"><v>5</v></c>', { A2: { v: 9, t: 'n' } });
    return r.row2 === '<c r="A2"><v>9</v></c><c r="B2"><v>5</v></c>' || r.row2;
  }],
];

async function 回す(XE) {
  const 落ち = [];
  for (const [名, f] of 試験) {
    let r;
    try { r = await f(XE); } catch (e) { r = '例外: ' + (e && e.message); }
    if (r !== true) 落ち.push(名 + ' → ' + r);
  }
  return 落ち;
}

const 本番の形 = 'var re = new RegExp(\'<c\\\\b([^>]*\\\\br="\' + rx(addr) + \'"[^>]*)(/>|>([\\\\s\\\\S]*?)</c>)\');';

if (process.argv.includes('--self-test')) {
  /* わざと 壊して 赤に なるか */
  const 今 = fs.readFileSync(path.join(ROOT, 'lib/xlsx-edit.js'), 'utf8');
  const 今の形 = 今.match(/var re = new RegExp\('<c\\\\b[^\n]*/)[0];
  /* ★速い 道（片に分ける）は 1マスの 片だけを setCell に 渡す＝次の マスまで 食う 壊れが 見えない★
       前の 道（板 全部を 渡す）は 片に 分けられない 時に 今も 通る＝その 道で 壊して 見る */
  const 前の道だけ = ['var 片たち = 片に分ける(', 'var 片たち = (function () { return null; })('];
  const 壊し方 = [
    ['正規表現を本番の形に戻す（前の道）', [前の道だけ, [今の形, 本番の形]], 'T1 '],
    ['R3 を外す', [['/*R3*/if (/<c[\\s\\/>]/.test(inner))', '/*R3*/if (false)']], 'T6 '],
    ['R3 を <c だけにする', [['/*R3*/if (/<c[\\s\\/>]/.test(inner))', '/*R3*/if (/<c/.test(inner))']], 'T6b '],
  ];
  let 悪 = 0;
  const 素 = await 回す(組む([前の道だけ]));
  console.log((素.length ? 'NG   ' : 'ok   ') + '前の道だけ（壊さない）は 全部 緑 ' + 素.join(' / '));
  if (素.length) 悪++;
  for (const [名, 壊す, 頭] of 壊し方) {
    const 落ち = await 回す(組む(壊す));
    const 赤 = 落ち.some((l) => l.startsWith(頭));
    console.log((赤 ? 'ok   ' : 'NG   ') + 名 + ' → ' + 頭.trim() + (赤 ? ' 赤' : ' 緑のまま'));
    if (!赤) 悪++;
  }
  if (悪) { console.log('self-test 失敗 ' + 悪); process.exit(1); }
  console.log('self-test 全部 赤になった');
} else {
  const 落ち = await 回す(組む());
  for (const l of 落ち) console.log('NG ' + l);
  console.log((試験.length - 落ち.length) + '/' + 試験.length + ' 通過');
  if (落ち.length) process.exit(1);
}
