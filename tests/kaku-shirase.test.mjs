/* kaku-shirase.test.mjs — ★開いた ファイルの 保存で 入らない 書式の 変更を 数えて 言う★（2026-12-20 c0h-L）
 *
 * ★前に 起きて いた 事（f38e73ce）★
 *   開いた .xlsx/.xlsb で 太字・色・罫線を 付けて 保存すると、ファイルには 入らないのに 何も 言わなかった
 *   （値を 変えて いなければ「変える所はありません」とだけ 出た）。.xlsb に 打った 日付の 表示形式も 黙って 消えた。
 * ★決め（紙 sadame_exally_c0h_L_v2_2026-12-20.md）★
 *   §1 開いた 時に 書式の 印を 控える／§2 鍵は 1つの 一覧（14）／§3 印は 正規化（{}・none・既定の 字は 落とす）
 *   §4 打った 時に 自動で 付いた 表示形式は _自動書式＝A に 入れない／§5 A＝印が 違う マス（表示形式だけの 違いで 書いた マスは 除く）
 *   §6 B＝自動の 表示形式を 書けなかった マス（xlsb 全部・xlsx は 書けなかった 時だけ）／§7 言葉は 1か所
 *   §8 窓は 保存の 前の A／§9 値を 変えない 道も 言う（バイトは 同じ）／§10 数えが 投げたら「数えられません」（0と 言わない）
 *   期待は ★手で 書いた 数★（うちの 作りから 作らない）。
 * 使い方: node tests/kaku-shirase.test.mjs [--self-test]
 */
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const XLSX = require(path.join(ROOT, 'lib/xlsx.full.min.js'));
const ZipSurgeon = require(path.join(ROOT, 'lib/zip-surgeon.js'));
const XlsbEdit = require(path.join(ROOT, 'lib/xlsb-edit.js'));
const XlsbJitai = require(path.join(ROOT, 'lib/xlsb-jitai.js'));
const AT = require(path.join(ROOT, 'lib/ayamari-teisuu.js'));

function 読む(file, 壊す) {
  let s = fs.readFileSync(path.join(ROOT, file), 'utf8');
  if (壊す) { const n = s.split(壊す[0]).length - 1; if (n !== 1) throw new Error('壊す所が ' + n + '個: ' + file + ' / ' + 壊す[0].slice(0, 50)); s = s.replace(壊す[0], 壊す[1]); }
  return s;
}
function 組む(壊し = {}) {
  const XlsxEdit = (() => {
    const m = { exports: {} };
    new Function('module', 'require', 'self', 読む('lib/xlsx-edit.js', 壊し.xlsxEdit))(m, (p) => p.includes('zip-surgeon') ? ZipSurgeon : require(p), { XLSX });
    return m.exports;
  })();
  const box = { XLSX, ZipSurgeon, XlsxEdit, XlsbEdit, XlsbJitai, AyamariTeisuu: AT };
  new Function('self', 'window', 読む('js/book-open.js', 壊し.bookOpen) + '\n;self.__BookOpen = self.BookOpen;')(box, box);
  return { XlsxEdit, BookOpen: box.__BookOpen };
}
const fakeFile = (name, b) => ({ name, arrayBuffer: () => Promise.resolve(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)) });

/* ★手で 書いた styles★ cellXfs: 0 標準／1 0.00%（10）／2 日付14 */
const STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
  + '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
  + '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
  + '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
  + '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
  + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
  + '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
  + '<xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
  + '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'
  + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
/* A1 B1 C1 標準 1・J1 0.00% 1・K1 日付14 の 空き（sheetStubs） */
const 行1 = '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>1</v></c><c r="C1"><v>1</v></c><c r="J1" s="1"><v>1</v></c><c r="K1" s="2"/></row>';

async function 手本({ styles = 'ok' } = {}) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([[1]]), 'S');
  const z = ZipSurgeon.read(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', bookSST: false })));
  const part = 'xl/worksheets/sheet1.xml';
  let t = await z.text(part);
  t = t.replace(/<sheetData>[\s\S]*<\/sheetData>|<sheetData\/>/, '<sheetData>' + 行1 + '</sheetData>').replace(/<dimension ref="[^"]*"\/>/, '');
  z.replaceText(part, t);
  if (styles === 'ok') z.replaceText('xl/styles.xml', STYLES);
  else {   /* 読めない styles（styles の 部品を 外す） */
    let rels = await z.text('xl/_rels/workbook.xml.rels');
    rels = rels.replace(/<Relationship\b[^>]*\/styles"[^>]*\/>/, '');
    z.replaceText('xl/_rels/workbook.xml.rels', rels);
  }
  return (await z.build()).bytes;
}
function xlsb手本() {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([[1, 1, 1]]), 'S');
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsb' }));
}

/* ★book.html の _打つ と 同じ 形★。auto＝setCell が 自動で 付けた 表示形式（_自動書式） */
function 打つ(BO, sh, key, v, d, { numFmt, auto } = {}) {
  const 前 = sh.data[key];
  sh.data[key] = Object.assign({}, 前 || {}, { v: String(v), f: String(v), d: String(d === undefined ? v : d) });
  if (numFmt !== undefined && !(前 && 前.numFmt)) { sh.data[key].numFmt = numFmt; if (auto) sh.data[key]._自動書式 = true; }
  BO.打った(sh, key);
}
const 書式 = (sh, key, o) => { sh.data[key] = Object.assign(sh.data[key] || { v: '', f: '', d: '' }, o); };

const A_句 = (n) => n + 'か所の 書式（表示形式・太字・色・罫線など）の 変更は この ファイルに 保存できません';
const B_句 = (n) => n + 'か所は 打った 日付・%などの 表示形式を 書けません（Excel では ファイルの 表示形式で 出ます）';
const 失敗の句 = '書式の 変更を 数えられませんでした（保存されて いない かも しれません）';

async function 試す(壊し) {
  const { BookOpen } = 組む(壊し);
  const 失敗 = [];
  const T = async (名, f) => { try { await f(); console.log('  ok  ' + 名); } catch (e) { 失敗.push(名); console.log('  NG  ' + 名 + ' ： ' + e.message); } };
  const eq = (a, b, w) => { if (a !== b) throw new Error(w + ': ' + JSON.stringify(a) + ' ≠ ' + JSON.stringify(b)); };
  const 開く = async (bytes, name = 'x.xlsx') => { BookOpen.reset(); return BookOpen.openFile(fakeFile(name, bytes)); };
  const 同じ = (a, b) => a.length === b.length && a.every((x, i) => x === b[i]);

  await T('L1 xlsx で A1 を 太字だけ ⇒ 値は 変えない 道・バイトは 元の まま・A=1・黄の 帯と 句', async () => {
    const 元 = await 手本();
    const r = await 開く(元);
    書式(r.sheets[0], '0,0', { bold: true });
    const res = await BookOpen.saveOpened(r.sheets);
    eq(同じ(Array.from(res.bytes), Array.from(元)), true, 'バイトは 同じ');
    eq(res.書式が入らない数, 1, 'A'); eq(res.表示形式を書けない数, 0, 'B');
    const 言 = BookOpen.変えない時の言葉(res);
    eq(言.種, 'warn', '黄'); eq(言.文.includes('1か所の 書式の 変更は この ファイルに 保存できません'), true, '文 ' + 言.文);
    eq(言.文.includes('1バイトも変えていません'), false, '「1バイトも」と 言わない');
    eq(言.ms >= 8000, true, '長さ ' + 言.ms);
  });

  await T('L2 xlsx の 標準 A1・空き L1 に 日付（自動 yyyy/m/d）⇒ 書ける＝A0 B0・句 無し', async () => {
    const r = await 開く(await 手本());
    打つ(BookOpen, r.sheets[0], '0,0', 46235, '2026/8/1', { numFmt: 'yyyy/m/d', auto: true });
    打つ(BookOpen, r.sheets[0], '0,11', 46235, '2026/8/1', { numFmt: 'yyyy/m/d', auto: true });
    const res = await BookOpen.saveOpened(r.sheets);
    eq(res.書式が入らない数, 0, 'A'); eq(res.表示形式を書けない数, 0, 'B');
    eq(BookOpen.保存の言葉(res, 2).種, '', '黄に しない');
  });

  await T('L3 ファイルの 0.00% の J1 に 日付 ⇒ 表示形式は ファイルの まま（自動で 付かない）＝A0 B0', async () => {
    const r = await 開く(await 手本());
    eq(r.sheets[0].data['0,9'].numFmt, '0.00%', '開いた J1 の 表示形式');
    打つ(BookOpen, r.sheets[0], '0,9', 46235, '2026/8/1', { numFmt: 'yyyy/m/d', auto: true });
    const res = await BookOpen.saveOpened(r.sheets);
    eq(res.書式が入らない数, 0, 'A'); eq(res.表示形式を書けない数, 0, 'B');
  });

  await T('L4 A1 に 値＋色 ⇒ 値は 書く・色は 入らない＝A1・帯に A の 句（黄）・「値は書きました」と 言わない', async () => {
    const r = await 開く(await 手本());
    打つ(BookOpen, r.sheets[0], '0,0', 5);
    書式(r.sheets[0], '0,0', { color: '#FF0000' });
    const res = await BookOpen.saveOpened(r.sheets);
    eq(XLSX.read(res.bytes, { type: 'array' }).Sheets.S.A1.v, 5, '値は 書いた');
    eq(res.書式が入らない数, 1, 'A');
    const 言 = BookOpen.保存の言葉(res, 1);
    eq(言.文.includes(A_句(1)), true, '文 ' + 言.文); eq(言.種, 'warn', '黄');
    eq(言.文.includes('値は 書きました'), false, '値は書きました');
  });

  /* ★開いた 値の マスは numFmt 'General' を 持つ＝setCell は 自動で 付けない★（xlsb・styles の 無い xlsx）⇒ 自動は 空きの マス（A2）で 試す */
  await T('L5 xlsb の 空き A2 に 日付（自動）⇒ B1 A0／人が 選んだ 0% の B1 ⇒ A に 1（xlsb は 書式を 書かない）', async () => {
    const r = await 開く(xlsb手本(), 'x.xlsb');
    eq(r.sheets[0].data['0,0'].numFmt, 'General', '開いた A1 は General');
    打つ(BookOpen, r.sheets[0], '1,0', 46235, '2026/8/1', { numFmt: 'yyyy/m/d', auto: true });
    let res = await BookOpen.saveOpened(r.sheets);
    eq(res.表示形式を書けない数, 1, 'B'); eq(res.書式が入らない数, 0, 'A');
    eq(BookOpen.保存の言葉(res, 1).文.includes(B_句(1)), true, 'B の 句');
    打つ(BookOpen, r.sheets[0], '0,1', 0.1, '10%');
    書式(r.sheets[0], '0,1', { numFmt: '0%' });   /* 釦 % ＝applyFormat（人が 決めた） */
    res = await BookOpen.saveOpened(r.sheets);
    eq(res.書式が入らない数, 1, 'A（人の 0%）'); eq(res.表示形式を書けない数, 1, 'B');
  });

  await T('L6 罫線を 付けて 消した（{}）・線 0 の 罫線を 線の 無い マスに ⇒ A0', async () => {
    const 元 = await 手本();
    const r = await 開く(元);
    書式(r.sheets[0], '0,0', { border: { top: 1, bottom: 1, left: 1, right: 1 } });
    書式(r.sheets[0], '0,0', { border: {} });
    書式(r.sheets[0], '0,1', { border: { top: 0, bottom: 0, left: 0, right: 0 } });
    const res = await BookOpen.saveOpened(r.sheets);
    eq(res.書式が入らない数, 0, 'A'); eq(同じ(Array.from(res.bytes), Array.from(元)), true, 'バイト');
    eq(BookOpen.変えない時の言葉(res).種, '', '黄に しない');
  });

  await T('L7 マスに 入れる 鍵は 全部 一覧の 中（§2・知らない 鍵が 在れば 赤）・book.html の FMT と 書式のキー・貼り付けの 写しも', async () => {
    const 一覧 = new Set(BookOpen.書式の鍵.concat(BookOpen.書式の外の鍵));
    eq(BookOpen.書式の鍵.length, 14, '14 鍵');
    /* ★値・計算・印の 鍵（書式で ない）★＝手で 書いた 表。増えたら ここに 足すか 書式の 一覧に 足す */
    const 値の鍵 = new Set(['v', 'f', 'd', 'd字', '頭印', 't', '_自動書式', '_元の誤り', 'spill', 'spillFrom', 'spillOwner', 'spillParent',
      '書式前の数', '開いた式', 'merged', 'mergeEnd', 'link', 'comment', 'note', 'cf', 'validation', 'lock', 'locked', 'hidden', 'arr', 'merge', '入力規則', 'メモ', 'error', 'err', 'r', 'w', 'z']);
    const 字 = ['book.html', 'js/book-open.js'].map((f) => fs.readFileSync(path.join(ROOT, f), 'utf8')).join('\n');
    const 見た = new Set();
    for (const m of 字.matchAll(/\b(?:cell2?|jc|next|keep|existing|dst|dest|箱)\.([A-Za-z_\u3040-\u9fff][\w\u3040-\u9fff]*)\s*=(?!=)/g)) 見た.add(m[1]);
    for (const m of 字.matchAll(/\.data\[[^\]]+\]\.([A-Za-z_\u3040-\u9fff][\w\u3040-\u9fff]*)\s*=(?!=)/g)) 見た.add(m[1]);
    for (const m of 字.matchAll(/\.data\[[^\]]+\]\[\s*'([^']+)'\s*\]\s*=(?!=)/g)) 見た.add(m[1]);
    const 知らない = [...見た].filter((k) => !一覧.has(k) && !値の鍵.has(k));
    eq(知らない.join(','), '', '知らない 鍵（書式なら 一覧へ・値なら 値の鍵へ）');
    /* O-b 動く 鍵（cell[key]=）は 鍵の 一覧で 決まる＝その 一覧が 全部 中に 在る */
    const bh = fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8');
    const 書式のキー = [...bh.match(/var 書式のキー = \[[\s\S]*?\];/)[0].matchAll(/'([^']+)'/g)].map((m) => m[1]);
    eq(書式のキー.filter((k) => !一覧.has(k)).join(','), '', '書式のキー');
    const 写し = eval('(' + bh.match(/var styleKeyMap = (\{[\s\S]*?\});/)[1] + ')');
    eq(Object.values(写し).filter((k) => !一覧.has(k)).join(','), '', 'styleKeyMap');
    const FMT = eval(bh.match(/  var FMT = (\[[^\]]*\]);/)[1]);
    eq(JSON.stringify(FMT), JSON.stringify(BookOpen.書式の鍵), 'fillFromEdge の FMT は 数える 側と 同じ 一覧');
  });

  await T('L8 styles が 読めない 本の 空き A2 に 日付（自動）⇒ B1 A0', async () => {
    const r = await 開く(await 手本({ styles: 'none' }));
    打つ(BookOpen, r.sheets[0], '1,0', 46235, '2026/8/1', { numFmt: 'yyyy/m/d', auto: true });
    const res = await BookOpen.saveOpened(r.sheets);
    eq(res.表示形式を書けない数, 1, 'B'); eq(res.書式が入らない数, 0, 'A');
    const 言 = BookOpen.保存の言葉(res, 1);
    eq(言.文.includes(B_句(1)), true, '文 ' + 言.文);
  });

  await T('L9 型の 在る 空き K1（日付14・sheetStubs）に 日付 ⇒ A0 B0（ファイルの 書式で Excel は 出す）', async () => {
    const r = await 開く(await 手本());
    打つ(BookOpen, r.sheets[0], '0,10', 46235, '2026/8/1', { numFmt: 'yyyy/m/d', auto: true });
    const res = await BookOpen.saveOpened(r.sheets);
    eq(res.書式が入らない数, 0, 'A'); eq(res.表示形式を書けない数, 0, 'B');
  });

  await T('L10 数えが 投げる（控えが 無い）⇒ 保存は 続ける・帯は 数えられません（黄）・窓も 言う・0と 言わない', async () => {
    const r = await 開く(await 手本());
    BookOpen.current().書式の控え = null;
    打つ(BookOpen, r.sheets[0], '0,0', 5);
    const res = await BookOpen.saveOpened(r.sheets);
    eq(XLSX.read(res.bytes, { type: 'array' }).Sheets.S.A1.v, 5, '値は 書いた');
    eq(res.書式を数えられなかった, true, '印'); eq(res.書式が入らない数, undefined, 'A を 0と しない');
    const 言 = BookOpen.保存の言葉(res, 1);
    eq(言.文.includes(失敗の句), true, '文'); eq(言.種, 'warn', '黄');
    eq(BookOpen.書式の窓の行(r.sheets), '書式の 変更を 数えられませんでした', '窓');
    const r0 = await 開く(await 手本());
    BookOpen.current().書式の控え = null;
    const 言0 = BookOpen.変えない時の言葉(await BookOpen.saveOpened(r0.sheets));
    eq(言0.文.includes(失敗の句), true, '値を 変えない 道も');
  });

  await T('L11 窓（保存の 前）：人が 選んだ 表示形式だけ（書けるかも）は 数えない・太字は 数える', async () => {
    const r = await 開く(await 手本());
    打つ(BookOpen, r.sheets[0], '0,0', 0.1, '10%');
    書式(r.sheets[0], '0,0', { numFmt: '0%' });
    eq(BookOpen.書式の窓の行(r.sheets), '', '表示形式だけ');
    書式(r.sheets[0], '0,2', { bold: true });
    eq(BookOpen.書式の窓の行(r.sheets), '1か所の 書式（太字・色・罫線など）の 変更は 入りません', '太字');
  });

  await T('L12 字の 大きさ：既定（11）を 書いただけ（字の 大きさ 欄を 離れた）⇒ A0／14 ⇒ A1', async () => {
    const r = await 開く(await 手本());
    書式(r.sheets[0], '0,0', { fontSize: 11 });
    let res = await BookOpen.saveOpened(r.sheets);
    eq(res.書式が入らない数, 0, '11');
    書式(r.sheets[0], '0,0', { fontSize: 14 });
    res = await BookOpen.saveOpened(r.sheets);
    eq(res.書式が入らない数, 1, '14');
  });

  await T('L13 人が 選んだ 0% を 値と 一緒に 標準 A1 へ ⇒ 書いた（書いた所）＝A0／値を 変えない C1 の 0% ⇒ 書けない＝A1', async () => {
    const r = await 開く(await 手本());
    打つ(BookOpen, r.sheets[0], '0,0', 0.1, '10%');
    書式(r.sheets[0], '0,0', { numFmt: '0%' });
    書式(r.sheets[0], '0,2', { numFmt: '0%' });
    const res = await BookOpen.saveOpened(r.sheets);
    eq(res.書式が入らない数, 1, 'A（C1 だけ）');
  });

  await T('L14 人が 表示形式を 決めたら 自動の 印を 外す・元に戻す で 戻す（O-a）＝book.html の 字で 数える', async () => {
    const bh = fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8');
    const 外す = (c, sp) => "if(" + sp + ".prop==='numFmt'){ " + sp + ".oldAuto = " + c + "._自動書式 === true; delete " + c + "._自動書式; }";
    eq(bh.includes(外す('sheets[activeSheet].data[k]', '_sp')), true, 'applyFormat');
    eq(bh.includes(外す('cell', '_sp2')), true, '書式を消す');
    eq(bh.includes(外す('cell2', '_sp3')), true, '書式を貼る');
    eq(bh.includes("if(s.prop==='numFmt' && s.oldAuto!==undefined){ if(s.oldAuto) sheets[activeSheet].data[s.key]._自動書式 = true; else delete sheets[activeSheet].data[s.key]._自動書式; }"), true, '元に戻す');
    eq(bh.includes("if(s.prop==='numFmt' && s.oldAuto!==undefined) delete sheets[activeSheet].data[s.key]._自動書式;"), true, 'やり直し');
    eq(/if\(cell\)\{ cell\.numFmt = fmt; delete cell\._自動書式; \}/.test(bh), true, 'Ctrl+;');
    eq(/if\(next\.numFmt && next\.numFmt !== _付ける前\) next\._自動書式 = true;/.test(bh), true, 'setCell');
  });

  return 失敗;
}

if (process.argv.includes('--self-test')) {
  const 壊し = [
    ['§1 控えを 取らない', { bookOpen: ['書式の控え: 書式の控えを取る(out),', '書式の控え: {},'] }, 'L3'],
    ['§2 一覧から 太字が 抜ける', { bookOpen: ["var FMT_KEYS = ['numFmt', 'bold', ", "var FMT_KEYS = ['numFmt', "] }, 'L1'],
    ['§3 罫線の {} を 落とさない', { bookOpen: ['if (!Object.keys(b).length) continue;', ''] }, 'L6'],
    ['§3 既定の 字の 大きさを 落とさない', { bookOpen: ["if (k === 'fontSize' && +x === +((板 && 板.既定の字大) || 11)) continue;", ''] }, 'L12'],
    ['§4 自動の 印を 見ない', { bookOpen: [" || cell._自動書式 === true) continue; }", ") continue; }"] }, 'L5'],
    ['§5 書いた所を 見ない', { bookOpen: ["if (書いた所[sh.name + '|' + a1]) continue;", ''] }, 'L13'],
    ['§5 xlsx-edit が 書いた所を 積まない', { xlsxEdit: ["(book.書式を書いた所 = book.書式を書いた所 || []).push(sheet + '|' + addr);", ''] }, 'L13'],
    ['§6 xlsb の B を 数えない', { bookOpen: ['if (xlsb) { B++; return; }', 'if (xlsb) return;'] }, 'L5'],
    ['§6 書けなかった 所を 見ない', { bookOpen: ["if (書けなかった所[sh.name + '|' + a1]) B++;", ''] }, 'L8'],
    ['§7 A の 句を 言わない', { bookOpen: ["if (r.書式が入らない数 > 0) 句.push(", "if (false) 句.push("] }, 'L4'],
    ['§8 窓で 表示形式だけを 数える', { bookOpen: ['if (opt.前 && !xlsb) continue;', ''] }, 'L11'],
    ['§9 値を 変えない 道で 数えない', { bookOpen: ["return Promise.resolve(書式の数えを添える({ bytes: opened.bytes, 式を書けなかった数: 書けない新式の数(sheets), 表を書けなかった数: 書けない表の数(sheets), log: { compressed: 0, stored: 0, why: '', noChange: true } }, sheets, { kind: opened.kind }));", "return Promise.resolve({ bytes: opened.bytes, 式を書けなかった数: 書けない新式の数(sheets), 表を書けなかった数: 書けない表の数(sheets), log: { compressed: 0, stored: 0, why: '', noChange: true } });"] }, 'L1'],
    ['§10 投げたら 0と 言う', { bookOpen: ['} catch (e) { 出.書式を数えられなかった = true; }', '} catch (e) { 出.書式が入らない数 = 0; }'] }, 'L10'],
  ];
  let 悪 = 0;
  for (const [名, 壊, 頭] of 壊し) {
    const 落ち = await 試す(壊);
    const 赤 = 落ち.some((l) => l.startsWith(頭 + ' '));
    console.log((赤 ? 'ok   ' : 'NG   ') + 名 + ' → ' + 頭 + (赤 ? ' 赤' : ' 緑のまま'));
    if (!赤) 悪++;
  }
  console.log('kaku-shirase self-test: ' + (壊し.length - 悪) + '/' + 壊し.length);
  process.exit(悪 ? 1 : 0);
} else {
  const 落ち = await 試す();
  console.log('kaku-shirase: ' + (14 - 落ち.length) + ' 緑 / ' + 落ち.length + ' 赤');
  process.exit(落ち.length ? 1 : 0);
}
