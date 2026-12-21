/* table-head-b2-1.test.mjs — ★表の 見出しの 名前を 替える ための 関数（名の 鍵・式の 中の 表[列]）★（2026-12-22 TABLE-HEAD-B2-1・まだ 誰も 呼ばない）
 *
 * 紙＝memory/sadame_exally_tablehead_b2_1_v3_2026-12-22.md。
 * ★期待は 実Excel★：T2＝Excel が 見出しを 替えて 書いた 式（fixtures/table-head/b2-1.json）・T3＝Excel が「同じ 名」と 見て 番号を 付けた 一覧（b2-1-kagi.json.gz）・T1＝手で 書いた 表
 * 使い方: node tests/table-head-b2-1.test.mjs [--self-test]
 */
import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import { ROOT, 載せる } from '../scripts/_book-dai.mjs';

const X = 'lib/xlsx-edit.js';
const 置 = (n) => path.join(ROOT, 'tests/fixtures/table-head', n);
const 式本 = JSON.parse(fs.readFileSync(置('b2-1.json'), 'utf8')), 鍵本 = JSON.parse(zlib.gunzipSync(fs.readFileSync(置('b2-1-kagi.json.gz'))));
const 見る = (ok, 言) => { if (!ok) throw new Error(言); };
const 出す = (赤) => 見る(!赤.length, 赤.length + '件 ' + 赤.slice(0, 4).join(' ／ '));

/* 0 T1_・1 T2_・2 テーブル1・3 売上.2026・4 X.T1_・5 a\b・6 a?b・7 W（変な 列名）。替え＝kin は Z＋表の 番号・W の 列は w＋列の 番号 */
const 並 = ['name', 'kin', 'calc'];
const 表たち = [...['T1_', 'T2_', 'テーブル1', '売上.2026', 'X.T1_', 'a\\b', 'a?b'].map((名) => ({ 名, 列名たち: 並 })), { 名: 'W', 列名たち: ['#x', "'", ']', '[', 'a\nb', ' a ', '2026', '@x', "a'b", 'S1', 'a[b'] }];
const 替え = { 7: {} }; for (let i = 0; i < 7; i++) 替え[i] = { 1: 'Z' + i }; for (let i = 0; i < 11; i++) 替え[7][i] = 'w' + i;
const 同 = {};   /* 替わらない＝同じ 字 */
const T1表 = [
  /* 本の 頭 */
  ['[0]!T1_[kin]', -1, '[0]!T1_[Z0]'], ['[1]!T1_[kin]', -1, 同], ['[1]S!T1_[kin]', -1, 同], ["'[1]S'!T1_[kin]", -1, 同], ["'S1'!T1_[kin]", -1, "'S1'!T1_[Z0]"], ["'[0]S'!T1_[kin]", -1, "'[0]S'!T1_[Z0]"],
  ['S1!T1_[kin]', -1, 'S1!T1_[Z0]'], ["'a''b'!T1_[kin]", -1, "'a''b'!T1_[Z0]"], ['[1]!T9_[[#All],[a\']b]]+T1_[kin]', -1, "[1]!T9_[[#All],[a']b]]+T1_[Z0]"], ['[1]!T1_[[kin]', -1, null], ["[1]!T1_[kin']", -1, null],
  ['[1]S1:S2!A1+T1_[kin]', -1, '[1]S1:S2!A1+T1_[Z0]'], ['[1]!A1+T1_[kin]', -1, '[1]!A1+T1_[Z0]'], ['[12]!T1_[kin]', -1, 同],
  /* 数字の 列と 本の 番号 */
  ['[2026]', 7, '[w6]'], ['[2026]*2', 7, '[w6]*2'], ['[2026]*2', -1, null], ['[2026]:S1!A1', 7, '[w6]:S1!A1'], ['[2026]S1!A1', 7, 同], ['W[2026]', -1, 'W[w6]'],
  /* 語の 全体が 表の 名 */
  ['テーブル1[kin]', -1, 'テーブル1[Z2]'], ['売上T1_[kin]', -1, null], ['T.1[kin]', -1, null], ['売上.2026[kin]', -1, '売上.2026[Z3]'], ['X.T1_[kin]+T1_[kin]', -1, 'X.T1_[Z4]+T1_[Z0]'], ['a\\b[kin]', -1, 'a\\b[Z5]'], ['a?b[kin]', -1, 'a?b[Z6]'],
  ['t1_[KIN]', -1, 't1_[Z0]'], ['T9_[kin]', -1, null], ['T9_[]', -1, null],
  /* 裸の 角 */
  ['SUM([kin])', -1, null], ['SUM([kin])', 1, 'SUM([Z1])'], ['[[#This Row],[kin]]*2', -1, null], ['[[#This Row],[kin]]*2', 1, '[[#This Row],[Z1]]*2'], ['S1![kin]', 0, null], ['T1_[kin]+[kin]', 1, 'T1_[Z0]+[Z1]'], ['[kin]', 99, null],
  /* 角の 中 */
  ["W['#x]", -1, 'W[w0]'], ['W[#x]', -1, null], ["W['']", -1, 'W[w1]'], ["W[']]", -1, 'W[w2]'], ["W['[]", -1, 'W[w3]'], ['W[a\nb]', -1, 'W[w4]'], ['W[a\r\nb]', -1, 'W[w4]'], ['W[ a ]', -1, 'W[w5]'], ['W[a]', -1, null], ['W[@x]', -1, 'W[w7]'], ["W[a''b]", -1, 'W[w8]'], ["W[a'b]", -1, null], ["W[a'[b]", -1, 'W[w10]'], ['W[a[b]', -1, null], ['W[[a[b]]', -1, null],
  ['T1_[]', -1, 同], ['T1_[#All]', -1, 同], ['T1_[#this row]', -1, 同], ['T1_[#Al]', -1, null], ['T1_[@kin]', -1, null], ['T1_[@[kin]]', -1, null], ['T1_[ kin]', -1, null], ['T1_[nai]', -1, null],
  ['T1_[[#Headers],[#Data],[kin]]', -1, 'T1_[[#Headers],[#Data],[Z0]]'], ['T1_[[kin]:[calc]]', -1, 'T1_[[Z0]:[calc]]'], ['T1_[[name]:[kin]]', -1, 'T1_[[name]:[Z0]]'], ['T1_[ [#Totals] , [kin] : [calc] ]', -1, 'T1_[ [#Totals] , [Z0] : [calc] ]'],
  ['T1_[[#All][kin]]', -1, null], ['T1_[[#All];[kin]]', -1, null], ['T1_[[kin],]', -1, null], ['T1_[[#Al],[kin]]', -1, null], ['T1_[[kin]', -1, null], ['T1_[ki[n]', -1, null], ['T1_[[ki[n]]', -1, null],
  ['T1_[name]:T1_[kin]', -1, 'T1_[name]:T1_[Z0]'], ['T1_[kin]:T2_[kin]', -1, 'T1_[Z0]:T2_[Z1]'],
  /* 字・閉じない 物・表の 無い 式 */
  ['"T1_[kin]"&T1_[kin]', -1, '"T1_[kin]"&T1_[Z0]'], ['"a""T1_[kin]"', -1, 同], ['"a"""&T1_[kin]', -1, '"a"""&T1_[Z0]'], ['"a&T1_[kin]', -1, null], ["'S1!T1_[kin]", -1, null], ["'S1'&T1_[kin]", -1, null], ['T1_[kin', -1, null], ['T1_[kin]]', -1, null], ['A1]', -1, null],
  ['#REF!+T1_[kin]', -1, '#REF!+T1_[Z0]'], ['#REF![kin]', 0, null], ['SUM({1,2;3,4})*$A$1%', -1, 同], ['SUM(A1:B2)', -1, 同], ['SUM(T1_[kin]\n,1)', -1, 'SUM(T1_[Z0]\n,1)'], ['1\r\n+2', -1, 同],
  ['', -1, null], [undefined, -1, null], [null, -1, null],
];
/* 新しい 名に できるか・鍵（手で 書いた 組）。同じ 組＝鍵が 同じ（ｱﾞ と ア は Excel では 測って いない＝断る 側）・違う 組＝別の 名 */
const 可 = ['kin2', '合計', 'a b', 'a[1]', 'a#b', '#x', '@x', "a'b", 'a\nb', 'a\r\nb', 'カー', 'ｶﾞｰ', 'あー', '¥', '～', '〜', '5', 'z'.repeat(255)];
const 不可 = ['', ' a', 'a ', '\na', 'a\n', '　a', 'z'.repeat(256), '_x0041_', 'a_X00aFb_x00AF_', '😀', 'aー', 'aｰ', 'a―', 'ー', 'aﾞ', 'カﾞ', 'ﾟ', '゛', 'かゝ', 'カヽ', 'é', '€', 'a\tb', 'a\rb', '\ue000', '\u0000', 'が'.normalize('NFD'), undefined, null, 5];
const 同じ組 = [['kin', 'KIN'], ['ｋｉｎ', 'KIN'], ['ｶﾞ', 'ガ'], ['ｱﾞ', 'ア'], ['ｶｰ', 'カー'], ['カ―', 'カー'], ['¥', '\\'], ['α', 'Α'], ['a\r\nb', 'a\nb'], ['①', '1']];
const 違う組 = [['kin', 'kin2'], ['か', 'カ'], ['が', 'か'], ['は', 'ぱ'], ['a b', 'ab'], ['a_b', 'a-b'], ['合計', '合訃']];

const 試験 = {
  T1(E) {
    const 赤 = [];
    for (const [f, 中, 待] of T1表) {
      let r; try { r = E.式を替える(f, 表たち, 中, 替え); } catch (e) { r = '投げた ' + e.message; }
      const 期 = 待 === 同 ? f : 待;
      if (r !== 期) 赤.push(JSON.stringify(f) + '(' + 中 + ')→' + JSON.stringify(r));
      const 所 = r === null || typeof f !== 'string' ? null : E.式の表の列(f, 表たち, 中);
      if (所 && 所.some((x) => /^#|[^']\]/.test(f.replace(/\r\n/g, '\n').slice(x.始, x.終)))) 赤.push('番地 ' + f);
    }
    /* 番地と 列の 番号 */
    const p = JSON.stringify(E.式の表の列('T1_[[kin]:[calc]]', 表たち, -1));
    if (p !== JSON.stringify([{ 表: 0, 始: 5, 終: 8, 列: 1 }, { 表: 0, 始: 11, 終: 15, 列: 2 }])) 赤.push('番地 ' + p);
    /* 新しい 名の ' [ ] # には ' を 付ける・@ には 付けない・1回で 替える・$& を 字の まま */
    const 換 = (f, 名) => E.式を替える(f, 表たち, -1, { 0: 名 });
    for (const [r, 期] of [[換('T1_[kin]', { 1: "a'b[1]#@" }), "T1_[a''b'[1']'#@]"], [換('T1_[name]+T1_[kin]', { 0: 'kin', 1: 'calc' }), 'T1_[kin]+T1_[calc]'], [換('T1_[kin]', { 1: '$&$1' }), 'T1_[$&$1]'], [換('T1_[kin]', { 1: 'a\r\nb' }), 'T1_[a\nb]'],
      [E.式を替える('T1_[kin]', 表たち, -1, null), 'T1_[kin]'], [E.式の表の列('T1_[kin]', null, -1), null]]) if (r !== 期) 赤.push('新しい 名 ' + JSON.stringify(r) + ' 期待 ' + JSON.stringify(期));
    /* 表の 部品の 列名が CRLF の 時 */
    if (E.式を替える('Q[a\nb]', [{ 名: 'Q', 列名たち: ['a\r\nb'] }], -1, { 0: { 0: 'z' } }) !== 'Q[z]') 赤.push('列名の CRLF');
    出す(赤);
  },
  T2(E) {
    const 赤 = [], 断 = []; let 数 = 0;
    for (const 組 of Object.keys(式本)) for (const k of Object.keys(式本[組].後)) {
      const 元 = 式本[組].元, 後 = 式本[組].後[k], 替 = {}; let 名 = null, 替数 = 0;
      後.表.forEach((t, i) => t.列名たち.forEach((n, j) => { if (n !== 元.表[i].列名たち[j]) { (替[i] = 替[i] || {})[j] = 名 = n; 替数++; } }));
      if (替数 !== 1 || 後.式.length !== 元.式.length) { 赤.push('材料 ' + k); continue; }
      if (!E.新しい列名にできるか(名)) { 断.push(k); continue; }
      let 動 = 0;
      元.式.forEach(([中, f], i) => { const r = E.式を替える(f, 元.表, 中, 替); 数++; if (r !== f) 動++; if (r !== 後.式[i][1]) 赤.push(k + ' ' + f + '→' + r + ' Excel ' + 後.式[i][1]); });
      if (!動) 赤.push(k + ' 1つも 替わらない');
    }
    /* r_n256＝256字を 打つと Excel が 255字に 切った 本＝名は 255字で 使える。256字 その物は 下の P2 で 断る */
    if (断.sort().join() !== 'r_emoji,r_lead,r_x5f') 赤.push('断る 名 ' + 断);
    if (数 !== 29 * 27 + 6 * 50) 赤.push('比べた 数 ' + 数);
    出す(赤);
  },
  T3(E) {
    const 赤 = [];
    for (const k of Object.keys(鍵本)) {
      const 同番 = new Set(鍵本[k].同), 見た = new Set(); let 使 = 0;
      鍵本[k].名.forEach((s, i) => { const g = E.列名の鍵(s); if (g === null) return; 使++; if (同番.has(i) && !見た.has(g)) 赤.push(k + ' 穴 ' + JSON.stringify(s)); 見た.add(g); });
      if (使 < 鍵本[k].名.length - 40) 赤.push(k + ' 使える 名 ' + 使);
    }
    for (const s of 可) if (E.新しい列名にできるか(s) !== true) 赤.push('できる はず ' + JSON.stringify(s).slice(0, 30));
    for (const s of 不可) if (E.新しい列名にできるか(s) !== false) 赤.push('できない はず ' + JSON.stringify(s === undefined ? '無し' : s).slice(0, 30));
    for (const [a, b] of 同じ組) if (E.列名の鍵(a) === null || E.列名の鍵(a) !== E.列名の鍵(b)) 赤.push('同じ はず ' + JSON.stringify([a, b]));
    for (const [a, b] of 違う組) if (E.列名の鍵(a) === null || E.列名の鍵(b) === null || E.列名の鍵(a) === E.列名の鍵(b)) 赤.push('違う はず ' + JSON.stringify([a, b]));
    let 字数 = 0; for (let i = 0; i < 65536; i++) { const c = String.fromCharCode(i); if ([c, 'あ' + c, 'ｱ' + c].some((s) => E.列名の鍵(s) !== null)) 字数++; }
    if (字数 !== 7483) 赤.push('使える 字 ' + 字数);
    出す(赤);
  },
  /* TextDecoder の 無い ブラウザ＝何も できないと 言う */
  T4(E, 壊す) {
    const N = 載せる(X, [...壊す, ["new TextDecoder('shift_jis')", "new 無いTextDecoder('shift_jis')", X]]);
    見る(N.列名の鍵('kin') === null && N.列名の鍵('kin') === null && N.新しい列名にできるか('kin') === false, 'TextDecoder が 無い 時 ' + N.列名の鍵('kin'));
  },
};

const 壊し方 = [
  ['CRLF を 鍵で 畳まない', ["s = s.replace(/\\r\\n/g, '\\n');\n    if (s.length < 1", 'if (s.length < 1'], 'T3'],
  ['255字の 上限 無し', ['s.length > 255 || ', ''], 'T3'],
  ['_x0041_ を 通す', [' || /_x[0-9a-f]{4}_/i.test(s)', ''], 'T3'],
  ['小文字の _x だけ 見る', ['/_x[0-9a-f]{4}_/i.test', '/_x[0-9a-f]{4}_/.test'], 'T3'],
  ['測っていない 字を 通す', ['if (!組[s.charAt(i)]) return null;', ''], 'T3'],
  ['カナの 直後でない ー', ["    if (/(^|[^\\u3041-", "    if (false && /(^|[^\\u3041-"], 'T3'],
  ['半角カナの 直後でない ﾞ', ["    if (/(^|[^\\uff66-\\uff6f\\uff71-\\uff9d])", "    if (false && /(^|[^\\uff66-\\uff6f\\uff71-\\uff9d])"], 'T3'],
  ['幅を 揃えない', ["return s.normalize('NFKC').toLowerCase()", 'return s.toLowerCase()'], 'T3'],
  ['大小を 揃えない', ['.toLowerCase().toUpperCase().toLowerCase()', ''], 'T3'],
  ['¥ と \\ を 分ける', [".replace(/\\u00a5/g, '\\\\')", ''], 'T3'],
  ['― と ー を 分ける', [".replace(/\\u2015/g, '\\u30fc')", ''], 'T3'],
  ['濁点を 残す', [".replace(/[\\u3099\\u309a]/g, '')", ''], 'T3'],
  ['゛ や ゝ を 通す', ['delete 組[c];', ''], 'T3'],
  ['¥ や 〜 を 足さない', [".forEach(function (c) { 組[c] = 1; });", ';'], 'T3'],
  ['外字を 通す', [" && !/[\\ue000-\\uf8ff]/.test(s)) 組", ') 組'], 'T3'],
  ['前後の 空きを 通す', [' && s.trim() === s', ''], 'T2'],
  ['TextDecoder が 無いのに 通す', ['return (列名の字の控え = null)', 'return 組'], 'T4', ["if (!組[s.charAt(i)]) return null;", '']],
  ['" の 中も 見る', ["if (c === '\"' || c === \"'\") {", "if (c === \"'\") {"], 'T1'],
  ['"" を 閉じと 見る', ['if (f.charAt(j + 1) !== c) break;', 'break;'], 'T1'],
  ["' ' の 後の ! を 見ない", ["if (f.charAt(j + 1) !== '!') return null;", ''], 'T1'],
  ["'[0]S' を 他の 本と 見る", [" && m.slice(0, 3) !== '[0]'", ''], 'T1'],
  ["'[1]S' を この 本と 見る", ["他 = m.indexOf('[') >= 0 &&", '他 = false &&'], 'T1'],
  ['[0]! を 他の 本と 見る', ['他 = +m[1] !== 0;', '他 = true;'], 'T1'],
  ['[1]! を この 本と 見る', ['他 = +m[1] !== 0;', '他 = false;'], 'T1'],
  ['[2026]: を 本と 見る', ["本 = /^\\[(\\d+)\\](?:!|[^ ", "本 = /^\\[(\\d+)\\](?:!|:?[^ "], 'T1'],
  ['! の 直後の [ を 通す', ['if (前直前) return null;', ''], 'T1'],
  ['裸の [ を 飛ばす', ['if (!(中 >= 0)) return null;', "if (!(中 >= 0)) { i = f.indexOf(']', i) + 1; continue; }"], 'T1'],
  ['余った ] を 通す', ["if (c === ']') return null;", ''], 'T1'],
  ['知らない 表を 飛ばす', ['if (表 < 0) return null;', 'if (表 < 0) { i = f.indexOf("]", j) + 1; continue; }'], 'T1'],
  ['表の 名の 大小を 分ける', ['String(表たち[深].名).toLowerCase() === m[0].toLowerCase()', '表たち[深].名 === m[0]'], 'T1'],
  ['語の 後ろだけ 合えば 良い', ['String(表たち[深].名).toLowerCase() === m[0].toLowerCase()', 'm[0].toLowerCase().endsWith(String(表たち[深].名).toLowerCase())'], 'T1'],
  ['語を . で 切る', ["語 = /[^ \\n", '語 = /[^. \\n'], 'T1'],
  ['語を \\ で 切る', ["語 = /[^ \\n", '語 = /[^\\\\ \\n'], 'T1'],
  ['語を ? で 切る', ["語 = /[^ \\n", '語 = /[^? \\n'], 'T1'],
  ['他の 本の 角を 閉じずに 通す', ['if (j >= f.length) return null;', ''], 'T1'],
  ["他の 本の 角の ' を 見ない", ["if (f.charAt(j) === \"'\") j++;\n          else if", 'if'], 'T1'],
  ['印の 大小を 分ける', ['字.toLowerCase()) ? -1', '字) ? -1'], 'T1'],
  ['知らない 印を 通す', ["字.toLowerCase()) ? -1 : null", '字.toLowerCase()) ? -1 : -1'], 'T1'],
  ["' を 戻さない", ["if (字.charAt(i) === \"'\" && ++i >= 字.length) return null;", ''], 'T1'],
  ["角の 閉じで ' を 見ない", ["if (c === \"'\") i++;\n      else if (c === '[')", "if (c === '[')"], 'T1'],
  ['角の 中の 裸の [ を 通す', ["else if (c === '[') return -1;", ''], 'T1'],
  ['列の 大小を 分ける', ["    名 = 名.toLowerCase();", ''], 'T1'],
  ['列名の CRLF を 畳まない', ["String(列名たち[i]).replace(/\\r\\n/g, '\\n')", 'String(列名たち[i])'], 'T1'],
  ['無い 列を 飛ばす', ['if (列 === null) return false;', 'if (列 === null) return true;'], 'T1'],
  ['[] を 断る', ["if (f.charAt(i + 1) === ']') return i + 2;", "if (f.charAt(i + 1) === ']') return -1;"], 'T1'],
  ['並びの 間を 見ない', ["if (f.charAt(j) !== ',' && f.charAt(j) !== ':') return -1;", ''], 'T1'],
  ['並びの 空きを 許さない', ["for (j++; f.charAt(j) === ' ';) j++;", 'j++;'], 'T1'],
  ['式の CRLF を 畳まない', ["f = f.replace(/\\r\\n/g, '\\n');\n    var 出 = [], i", 'var 出 = [], i'], 'T1'],
  ['空の 式を 通す', ["typeof f !== 'string' || !f ||", ''], 'T1'],
  ["新しい 名に ' を 付けない", [".replace(/['\\[\\]#]/g, \"'$&\")", ''], 'T1'],
  ["新しい 名の # に ' を 付けない", [".replace(/['\\[\\]#]/g", ".replace(/['\\[\\]]/g"], 'T2'],
  ["新しい 名の @ に ' を 付ける", [".replace(/['\\[\\]#]/g", ".replace(/['\\[\\]#@]/g"], 'T2'],
  ['替える 所を 1つ ずらす', ['前 = x.終; 数++;', '前 = x.終 + 1; 数++;'], 'T2'],
  ['裸の 角を 1番目の 表と 見る', ['i = 角(i, 中);', 'i = 角(i, 0);'], 'T1'],
];

if (process.argv.includes('--self-test')) {
  let 悪い = 0, 本数 = 0;
  for (const [名, b, t, b2] of 壊し方) {
    本数++;
    const 壊す = [[...b, X]]; if (b2) 壊す.push([...b2, X]);
    let 赤 = ''; try { 試験[t](載せる(X, 壊す), 壊す); } catch (e) { 赤 = String(e.message); }
    const 良 = 赤 && !赤.startsWith('壊す所が');
    if (!良) 悪い++;
    console.log((良 ? '✓ 赤に なる ' : '✗ 気づかない ') + t + ' ' + 名 + (赤 ? ' ／ ' + 赤.slice(0, 90) : ''));
  }
  console.log(悪い ? '✗ ' + 悪い + '本 気づかない' : '✓ ' + 本数 + '本 全部 赤に なる'); process.exit(悪い ? 1 : 0);
} else {
  let 赤 = 0; const E = 載せる(X, []);
  for (const t of Object.keys(試験)) { try { 試験[t](E, []); console.log('✓ ' + t); } catch (e) { 赤++; console.log('✗ ' + t + ' ' + String(e.message).slice(0, 1500)); } }
  console.log(赤 ? '✗ 赤 ' + 赤 : '✓ 全部 緑（T1 ' + T1表.length + '）'); process.exit(赤 ? 1 : 0);
}
