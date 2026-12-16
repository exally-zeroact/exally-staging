/* rireki.test.mjs — ★6 履歴＝見る場所★
 *
 *  ★指示役の検証要件（2026-08-26）★
 *    ★履歴が 別の入り口から 同じに見える事★／★客のブックにタブ0件★
 *
 *  使い方: node tests/rireki.test.mjs [--self-test]
 */
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { createRequire } from 'node:module';
import { 注記を外す } from '../scripts/lib/chuki.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(__dirname, '..');
const SELF = process.argv.includes('--self-test');
const OVERRIDE = process.env.EXALLY_RIREKI_OVERRIDE ? JSON.parse(process.env.EXALLY_RIREKI_OVERRIDE) : {};
const require_ = createRequire(pathToFileURL(path.join(ROOT, 'package.json')));
const Rireki = require_(OVERRIDE['lib/rireki.js'] || path.join(ROOT, 'lib/rireki.js'));
const 読む = (rel) => fs.readFileSync(OVERRIDE[rel] || path.join(ROOT, rel), 'utf8');

let pass = 0, fail = 0;
const T = (n, fn) => { try { fn(); pass++; console.log('  ok   ' + n); } catch (e) { fail++; console.log('  NG   ' + n + '\n       ' + (e && e.message)); } };
const ok = (c, m) => { if (!c) throw new Error(m || 'expected truthy'); };
const eq = (a, b, m) => { if (a !== b) throw new Error((m ? m + ': ' : '') + '期待=' + JSON.stringify(b) + ' 実際=' + JSON.stringify(a)); };

/* ★時差で 検査が変わらないようにする★（2026-08-26 CIが赤で 教えてくれた）
   ＝'…+09:00' と書くと 機械の時計（CIはUTC）で 時が変わる。
   ★客が見るのは その人の機械の時計★なので、検査も ★その機械の時刻で作る★。 */
const 今 = new Date(2026, 7, 26, 9, 0, 0);          // 2026-08-26 09:00（この機械の時刻）

console.log('');
console.log('[rireki] ★履歴＝見る場所★');

/* ══ ①日付の書き方（司さんの指定）══ */
T('★今年は「8月25日 14:03」★', () => {
  eq(Rireki.日付の字(new Date(2026, 7, 25, 14, 3, 0), 今), '8月25日 14:03');
});
T('★去年は「2025年8月25日」（時刻は書かない）★', () => {
  eq(Rireki.日付の字(new Date(2025, 7, 25, 14, 3, 0), 今), '2025年8月25日');
});
T('★1桁の分も 0を付ける★', () => {
  eq(Rireki.日付の字(new Date(2026, 0, 5, 9, 7, 0), 今), '1月5日 09:07');
});
T('★読めない日付でも 落ちない★', () => {
  eq(Rireki.日付の字('あ', 今), '');
});
T('★機械の時計が どこでも 同じ答え（CIはUTC・司さんはJST）★', () => {
  /* ★2026-08-26 CIが赤で 教えてくれた★＝'…+09:00' と書くと 機械の時計で 時が変わる。
     ★客が見るのは その人の機械の時計★＝日付の字は そのまま local で出す。
     だから ★検査も local で作る★（ここが ずれていたら CIだけ赤になる）。 */
  const d = new Date(2026, 7, 25, 14, 3, 0);
  eq(d.getHours(), 14, '★この機械の時計で 14時になっていない★');
  eq(Rireki.日付の字(d, 今), '8月25日 14:03');
});

/* ══ ②カテゴリ ══ */
T('★カテゴリは 決めた6つ★', () => {
  eq(Rireki.種類の順.join(','), '関数,自動化,直した所,診断,取り込み・書き出し,その他');
});
T('★知らない種類は「その他」に寄せる（捨てない）★', () => {
  eq(Rireki.種類に寄せる('なにか'), 'その他');
  eq(Rireki.種類に寄せる('診断'), '診断');
  eq(Rireki.種類に寄せる(''), 'その他');
});

/* ══ ③一覧 ══ */
const 行たち = [
  { いつ: new Date(2026, 7, 20, 10, 0), 種類: '診断', 見出し: '危ない所 122か所', 中身: { やった: '調べた', 何か所: 122 }, ファイル名: '代行計算表2026.xlsb', バイト: 382313 },
  { いつ: new Date(2026, 7, 25, 14, 3), 種類: '自動化', 見出し: '税込の列を足した', 中身: { 聞いた: '税込がほしい', やった: '列を足した', 何か所: 31 }, ファイル名: '売上表2026-08.xlsx', バイト: 12000, クレジット: 1 },
  { いつ: new Date(2025, 11, 31, 23, 59), 種類: '関数', 見出し: 'VLOOKUPの直し', 中身: {} },
  { いつ: new Date(2026, 7, 24, 8, 0), 種類: 'なにか', 見出し: 'その他の物', 中身: {} },
];
/* ══ ★★司さん 2026-08-26「これはこのファイルに限ったことよな？」★★ ══
   ★別のファイルでやった事を 混ぜて出さない★（既定＝今 開いているファイルの分だけ） */
T('★ファイルで絞る（ほかのファイルの分は 出さない）★', () => {
  const r = Rireki.一覧にする(行たち, { 今, ファイル: '代行計算表2026.xlsb' });
  eq(r.件数, 1, '★ほかのファイルの分まで 出している★');
  eq(r.出す[0].見出し, '危ない所 122か所');
  eq(r.このファイルの件数, 1);
  eq(r.ぜんぶの件数, 4, '★ぜんぶの数を 見失っている（客に どちらも見せる）★');
});
T('★ファイルを指定しなければ ぜんぶ（客が「ぜんぶ」を押した時）★', () => {
  const r = Rireki.一覧にする(行たち, { 今 });
  eq(r.件数, 4);
  eq(r.ファイル, '');
});
T('★種類の数も そのファイルの中だけで数える（出ていない物を 数に混ぜない）★', () => {
  const r = Rireki.一覧にする(行たち, { 今, ファイル: '代行計算表2026.xlsb' });
  eq(r.種類ごと['診断'], 1);
  eq(r.種類ごと['自動化'], 0, '★別のファイルの分を 数に入れている★');
});
T('★同じ名前で 中身が違う物が 混ざっていたら 出す（名前だけで 同じと決めない）★', () => {
  const 混ざり = 行たち.concat([
    { いつ: new Date(2026, 7, 26, 9, 0), 種類: '診断', 見出し: '別の代行計算表', ファイル名: '代行計算表2026.xlsb', バイト: 335590 },
  ]);
  const r = Rireki.一覧にする(混ざり, { 今, ファイル: '代行計算表2026.xlsb' });
  eq(r.件数, 2);
  eq(r.同じ名前で違う物, 1, '★同じ名前でも 中身が違う事を 言っていない★');
});
T('★バイト数が分からない古い行が 在っても 落ちない★', () => {
  const r = Rireki.一覧にする([{ いつ: new Date(2026, 7, 26), 種類: '診断', 見出し: 'x', ファイル名: 'a.xlsx' }], { 今, ファイル: 'a.xlsx' });
  eq(r.件数, 1);
  eq(r.同じ名前で違う物, 0);
});

T('★新しい物が 上★', () => {
  const r = Rireki.一覧にする(行たち, { 今 });
  eq(r.出す[0].見出し, '税込の列を足した');
  eq(r.出す[r.出す.length - 1].見出し, 'VLOOKUPの直し');
});
T('★種類ごとの件数を 出す★', () => {
  const r = Rireki.一覧にする(行たち, { 今 });
  eq(r.種類ごと['診断'], 1);
  eq(r.種類ごと['その他'], 1, '★知らない種類が 数から消えている★');
  eq(r.種類ごと['取り込み・書き出し'], 0);
});
T('★画面も 既定は「今のファイルの分だけ」（開くたびに 今のファイルへ戻る）★', () => {
  const book = 注記を外す(読む('book.html'), { html: true });
  /* ★2026-08-30 直した★＝BookOpen は ★後から 読み込む★ので 開いた 直後は 未着。
     そのまま 読むと リボンの「履歴」で 落ちた（実ブラウザで 見つけた）。
     ⇒ 見る 所を 「その 字の 形」から ★やっている 事★に 変える。 */
  ok(/_rirekiFile = _bo \? \(\(\(_bo\.current\(\) \|\| \{\}\)\.name\) \|\| ''\) : '';/.test(book),
    '★開いた時に 今のファイルへ戻していない（前の「ぜんぶ」が 持ち越される）★');
  ok(/var _bo = \(typeof BookOpen !== 'undefined'\) \? BookOpen : null;/.test(book),
    '★BookOpen が まだ 来ていない 時に 落ちる★');
  ok(/window\._rirekiまだ = !_bo;/.test(book),
    '★まだ 来ていない 事を 覚えていない（黙って「ぜんぶ」に なる）★');
  ok(/ファイルの 名前が まだ 分からないので ぜんぶ 出しています/.test(book),
    '★まだ 来ていない 事を 画面に 出していない★');
  ok(/ファイル: _rirekiFile/.test(book), '★画面が ファイルで絞っていない★');
  ok(/「' \+ _rirekiFile \+ '」の分/.test(book), '★どのファイルの分かを 言っていない★');
  /* ★司さん 2026-08-26「このタブに全部だしてどうするんど」★
     ＝ブックを開いている時に ★ぜんぶのファイル★を並べたのは 余計だった。
     ⇒ ★切り替えの帯そのものを 出さない★（選ぶ物が無いなら 並べない） */
  ok(book.indexOf('ぜんぶのファイル') < 0, '★切り替えの帯が まだ在る（ごちゃごちゃする）★');
  /* ★数が 食い違わない★＝「1件」と言いながら 種類の帯が「ぜんぶ3」では 客が混乱する */
  ok(/作る\('ぜんぶ', r\.このファイルの件数,/.test(book), '★種類の帯の数が ほかのファイルの分まで 数えている★');
  /* ★同じ名前で 中身が違う物だけは 隠さない★（めったに出ない・出たら大事） */
  ok(book.indexOf('同じ名前で 中身が違うファイルが') > 0, '★同じ名前の別物を 隠している★');
  ok(book.indexOf('同じ名前で 中身が違うファイルが') > 0, '★同じ名前の別物を 隠している★');
});
T('★種類で絞れる★', () => {
  const r = Rireki.一覧にする(行たち, { 今, 種類: '診断' });
  eq(r.件数, 1);
  eq(r.出す[0].見出し, '危ない所 122か所');
});
T('★多い時は 何件 出していないかを 言う（黙って切らない）★', () => {
  const 多い = [];
  for (let i = 0; i < 500; i++) 多い.push({ いつ: new Date(2026, 7, (i % 9) + 1, 10, 0), 種類: '診断', 見出し: 'x' + i });
  const r = Rireki.一覧にする(多い, { 今, 上限: 200 });
  eq(r.出す.length, 200);
  eq(r.出していない, 300, '★黙って 切っている★');
});
T('★空でも 落ちない★', () => {
  const r = Rireki.一覧にする([], { 今 });
  eq(r.件数, 0);
  eq(r.出していない, 0);
});

/* ══ ④中身（どのセルが どう変わったか）══ */
T('★何を聞いて 何をして どのセルが どう変わったかを 出す★', () => {
  const s = Rireki.中身の字({
    中身: { 聞いた: '税込がほしい', やった: '列を足した', 何か所: 2, どこ: [{ 場所: 'D2', 前: '', 後: '1100' }, { 場所: 'D3', 前: '', 後: '2200' }] },
    クレジット: 1,
  });
  ok(s.indexOf('税込がほしい') >= 0, '★聞いた事を 出していない★');
  ok(s.indexOf('D2') >= 0 && s.indexOf('（空） → 1100') >= 0, '★どう変わったかを 出していない★：' + s);
  ok(s.indexOf('使ったクレジット：1') >= 0, '★使ったクレジットを 出していない★');
});
T('★AIを呼んでいない時は「AIは使っていません」と書く★', () => {
  const s = Rireki.中身の字({ 中身: { やった: '調べた' }, クレジット: 0 });
  ok(s.indexOf('AIは使っていません') >= 0, '★0円の道だと 言っていない★');
  ok(s.indexOf('1円もかかりません') < 0, '★AIを呼ぶ道にも使える言い方をしている★');
});
T('★多い時は「ほか◯か所」（全部は出さない）★', () => {
  const どこ = [];
  for (let i = 0; i < 12; i++) どこ.push({ 場所: 'D' + i, 前: '', 後: i });
  const s = Rireki.中身の字({ 中身: { どこ }, クレジット: 0 });
  ok(s.indexOf('ほか 7か所') >= 0, '★何か所 出していないかを 言っていない★：' + s);
});
T('★客に見せる字に ★ を書かない★', () => {
  const r = Rireki.一覧にする(行たち, { 今 });
  for (const x of r.出す) {
    ok(x.日付.indexOf('★') < 0 && x.種類.indexOf('★') < 0, '★客の字に ★ が出ている★');
  }
  ok(Rireki.中身の字({ 中身: { やった: 'あ' } }).indexOf('★') < 0);
});

/* ══ ★⑤別の入り口から 同じに見える★ ══ */
T('★入り口が違っても 通る所は 1つ（一覧にする）★', () => {
  const book = 読む('book.html');
  const 動く所 = 注記を外す(book, { html: true });
  const 呼ぶ数 = (動く所.match(/Rireki\.一覧にする\(/g) || []).length;
  ok(呼ぶ数 >= 1, '★画面が 一覧にする を呼んでいない★');
  /* ★入り口は2つ（AIタブ／履歴ページ）だが、組み立てる所は 1つだけ★ */
  /* ★名前を少し変えただけの「2つ目」も 数える★（履歴を描く2 のような物）
     ＝わざと壊した時に 素通りしたので 直した（2026-08-26） */
  const 組み立て = (動く所.match(/function 履歴を描く[^(]*\(/g) || []).length;
  eq(組み立て, 1, '★組み立てる所が 2つ在る（同じに見えなくなる）★');
  const 入り口 = (動く所.match(/openRireki\(/g) || []).length;
  ok(入り口 >= 2, '★入り口が 2つ 無い（AIタブと 履歴ページ）★');
});
T('★同じ中身なら 入り口が違っても 出る物は 同じ★', () => {
  const a = Rireki.一覧にする(行たち, { 今 });
  const b = Rireki.一覧にする(行たち.slice(), { 今 });
  eq(JSON.stringify(a), JSON.stringify(b));
});

/* ══ ★⑥客のブックに タブを1つも足さない★ ══ */
T('★客のブックに 履歴のタブを 足していない★', () => {
  const book = 注記を外す(読む('book.html'), { html: true });
  /* ★シートを足す所（addSheet 等）に 履歴の名前が 混ざっていないか★ */
  for (const だめ of ['履歴シート', 'Claude Log', 'ClaudeLog', 'AIログ']) {
    ok(book.indexOf(だめ) < 0, '★客のブックに「' + だめ + '」を 足そうとしている★');
  }
  /* ★履歴は 倉庫（rireki）に置く★ */
  ok(book.indexOf('exally.rireki') >= 0 || book.indexOf('/rest/v1/rireki') >= 0 || book.indexOf('RirekiStore') >= 0,
    '★履歴の置き場（倉庫）が 画面から 見えない★');
});
T('★履歴は 見る場所（ここから 何かを始めさせない）★', () => {
  const book = 注記を外す(読む('book.html'), { html: true });
  const i = book.indexOf('function 履歴を描く');
  ok(i > 0, '★組み立てる所が 無い★');
  const 所 = book.slice(i, book.indexOf('function', i + 20) > 0 ? book.indexOf('function 履歴', i + 20) + 4000 : i + 4000);
  for (const だめ of ['saveXlsx(', 'onPickBookFile(', '_aiFetch(']) {
    ok(所.indexOf(だめ) < 0, '★履歴から ' + だめ + ' を始めている（見る場所ではない）★');
  }
});

/* ══ ★⑦倉庫から 頁で読む（12-16 RIREKI200・黙って 切らない）★ ══
   前は 全ファイル合わせて 新しい200件だけ取り、画面で 今のファイルに絞っていた
   ＝他のファイルの操作が多いと 今のファイルの履歴が 黙って 消えた。 */
{
  const 店 = require_(OVERRIDE['js/rireki-store.js'] || path.join(ROOT, 'js/rireki-store.js'));
  /* 偽の倉庫：★1回に 1000件までしか 返さない★（Supabase の既定の上限と同じ） */
  const 偽 = (全部, 落とす) => {
    const 呼び = [];
    globalThis.SUPA = { url: 'https://x.example', key: 'k' };
    globalThis.Auth = { sb: { auth: { getSession: () => Promise.resolve({ data: { session: { access_token: 't' } } }) } } };
    globalThis.fetch = (u) => {
      呼び.push(u);
      if (落とす && 落とす(呼び.length)) return Promise.resolve({ ok: false, json: () => Promise.resolve({}) });
      const q = new URL(u).searchParams;
      const f = q.get('file_name');
      let rows = 全部.filter((r) => !f || ('eq.' + r.file_name) === f);
      const off = Number(q.get('offset') || 0), lim = Math.min(Number(q.get('limit') || 1e9), 1000);
      return Promise.resolve({ ok: true, json: () => Promise.resolve(rows.slice(off, off + lim)) });
    };
    return 呼び;
  };
  const 行 = (n, file) => Array.from({ length: n }, (_, i) => ({ itsu: new Date(2026, 0, 1, 0, 0, 10000 - i).toISOString(), shurui: '診断', midashi: 'm' + i, file_name: file || 'a.xlsx' }));
  const AT = async (n, fn) => { try { await fn(); pass++; console.log('  ok   ' + n); } catch (e) { fail++; console.log('  NG   ' + n + '\n       ' + (e && e.message)); } };

  await AT('★ファイルは 倉庫の側で 絞る（特別な字も 崩れない）★', async () => {
    店.__空にする();
    const 名 = '代行 表&#+%.xlsx';
    const 呼び = 偽(行(3, 名).concat(行(500, 'ほか.xlsx')));
    const r = await 店.読む({ ファイル: 名, から: 0 });
    ok(呼び[0].indexOf('&file_name=eq.' + encodeURIComponent(名)) > 0, '★ファイルで 絞っていない★：' + 呼び[0]);
    eq(r.行たち.length, 3, '★他のファイルの分に 押し出された★');
    eq(r.もっと, false);
  });
  await AT('★ファイルが 分からない時は 絞らない★', async () => {
    店.__空にする();
    const 呼び = 偽(行(5));
    await 店.読む({ ファイル: '', から: 0 });
    ok(呼び[0].indexOf('file_name') < 0, '★空の名前で 絞った★');
  });
  await AT('★1回の頼みは 201件（201件 来たら「もっと」）★', async () => {
    店.__空にする();
    const 呼び = 偽(行(201));
    const r = await 店.読む({ ファイル: 'a.xlsx', から: 0 });
    ok(呼び[0].indexOf('&limit=201&offset=0') > 0, '★頼む数が 違う★：' + 呼び[0]);
    eq(r.行たち.length, 200); eq(r.倉庫の件数, 200); eq(r.もっと, true, '★まだ有るのに 言わない★');
    偽(行(200));
    const r2 = await 店.読む({ ファイル: 'a.xlsx', から: 0 });
    eq(r2.もっと, false, '★もう無いのに「もっと」と言う★');
  });
  await AT('★サーバが 1000件で切っても 最後まで 読める（1500件＝8頁）★', async () => {
    店.__空にする();
    const 呼び = 偽(行(1500));
    let から = 0, 全部 = [], もっと = true;
    while (もっと && 呼び.length < 50) {
      const r = await 店.読む({ ファイル: 'a.xlsx', から });
      全部 = 全部.concat(r.行たち); から += r.倉庫の件数; もっと = r.もっと;
    }
    eq(全部.length, 1500, '★途中で 黙って 切れた★');
    eq(new Set(全部.map((x) => x.見出し)).size, 1500, '★重なった★');
    eq(呼び.length, 8);
  });
  await AT('★続きが 読めない時は 倉庫:false（仮置きを 二重に 出さない）★', async () => {
    店.__空にする();
    偽(行(300), (n) => n >= 2);
    const r1 = await 店.読む({ ファイル: 'a.xlsx', から: 0 });
    eq(r1.倉庫, true);
    const r2 = await 店.読む({ ファイル: 'a.xlsx', から: 200 });
    eq(r2.倉庫, false, '★読めないのに 読めた事にした★');
    eq(r2.行たち.length, 0); eq(r2.もっと, false);
  });
  await AT('★仮置きは 1頁目にだけ（続きの頁で 二重に 出さない）★', async () => {
    店.__空にする();
    店.__仮置き().push({ itsu: new Date(2026, 5, 1).toISOString(), shurui: '診断', midashi: '仮の1件', file_name: 'a.xlsx' });
    偽(行(300));
    const r1 = await 店.読む({ ファイル: 'a.xlsx', から: 0 });
    const r2 = await 店.読む({ ファイル: 'a.xlsx', から: 200 });
    eq(r1.行たち.filter((x) => x.見出し === '仮の1件').length, 1, '★仮置きを 出していない★');
    eq(r2.行たち.filter((x) => x.見出し === '仮の1件').length, 0, '★続きの頁で 仮置きを 二重に 出した★');
    eq(r2.倉庫の件数, 100);
  });
}
T('★画面：まだ古い物が有れば 言って［もっと前を読む］・読めなくても 出ている分は 消さない★', () => {
  const book = 注記を外す(読む('book.html'), { html: true });
  ok(book.indexOf("RirekiStore.読む({ ファイル: _rirekiFile, から: 0 })") > 0, '★1頁目を ファイルで 頼んでいない★');
  ok(book.indexOf("RirekiStore.読む({ ファイル: _rirekiFile, から: _rirekiKosu })") > 0, '★続きを 読んでいない★');
  ok(book.indexOf("古い履歴が まだ 有ります") > 0, '★まだ有る事を 言わない★');
  ok(book.indexOf("古い履歴を 読めませんでした") > 0, '★読めなかった事を 言わない★');
  eq(book.split("_rirekiKaketa = true; 履歴を描く(_rirekiIma || [], opt)").length - 1, 2, '★読めない時に 出ている分を 消す★');
  ok(book.indexOf("上限: Infinity") > 0, '★読んだ分を 画面で また 切る★');
  ok(book.indexOf("if(_rirekiYomichu || typeof RirekiStore === 'undefined') return;") > 0, '★2度押しで 二重に 足す★');
});

console.log('');
console.log('  ' + pass + ' 緑 / ' + fail + ' 赤');

if (SELF) {
  const { spawnSync } = await import('node:child_process');
  const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-rireki-'));
  console.log('');
  console.log('[self-test] わざと壊して 赤くなるかを数える（★repo は読むだけ★）');
  const BREAKS = [
    ['lib/rireki.js', '★今年でも 年を書く★', (s) => s.replace('if (d.getFullYear() === n.getFullYear()) {', 'if (false) {')],
    ['lib/rireki.js', '★去年でも 時刻を書く★', (s) => s.replace("return d.getFullYear() + '年' + 月 + '月' + 日 + '日';", "return 月 + '月' + 日 + '日 00:00';")],
    ['lib/rireki.js', '★知らない種類を 捨てる★', (s) => s.replace("return 種類の順.indexOf(t) >= 0 ? t : 'その他';", "return 種類の順.indexOf(t) >= 0 ? t : '';")],
    /* ★★司さんの指摘（別ファイルの分と 混ぜない）★★ */
    ['lib/rireki.js', '★ファイルで絞らない（別のファイルの分まで 出す）★',
      (s) => s.replace('    var このファイル = ファイル', '    var このファイル = false')],
    ['lib/rireki.js', '★種類の数を ぜんぶから数える（出ていない物を 数に混ぜる）★',
      (s) => s.replace('for (var j = 0; j < このファイル.length; j++) 種類ごと[このファイル[j].種類]++;', 'for (var j = 0; j < 全部.length; j++) 種類ごと[全部[j].種類]++;')],
    ['lib/rireki.js', '★同じ名前で 中身が違う事を 言わない★',
      (s) => s.replace('var 同じ名前で違う物 = ファイル ? Math.max(0, Object.keys(バイトたち).length - 1) : 0;', 'var 同じ名前で違う物 = 0;')],
    ['book.html', '★開いた時に 今のファイルへ戻さない（前の「ぜんぶ」が 持ち越される）★',
      /* ★2026-08-30 直した★＝BookOpen が 未着でも 落ちない 形に 変えた。
         壊し方も その 形に 合わせる（★合わないと「置換できず」で 見張りが 空振りする★）。 */
      (s) => s.replace("  _rirekiFile = _bo ? (((_bo.current() || {}).name) || '') : '';", '')],
    ['book.html', '★画面が ファイルで絞らない★',
      (s) => s.replace('ファイル: _rirekiFile,', '')],
    ['book.html', '★数を 食い違わせる（1件なのに ぜんぶ3）★',
      (s) => s.replace("作る('ぜんぶ', r.このファイルの件数,", "作る('ぜんぶ', 行たち.length,")],
    ['book.html', '★どのファイルの分かを 言わない★',
      (s) => s.replace("(_rirekiFile ? ('「' + _rirekiFile + '」の分 ') : '')", "''")],
    ['book.html', '★同じ名前の別物を 隠す★',
      (s) => s.replace('同じ名前で 中身が違うファイルが ', '')],
    ['lib/rireki.js', '★古い物を 上にする★', (s) => s.replace('return new Date(b.いつ) - new Date(a.いつ);', 'return new Date(a.いつ) - new Date(b.いつ);')],
    ['lib/rireki.js', '★黙って 切る（何件 出していないかを 言わない）★', (s) => s.replace('出していない: Math.max(0, 絞った.length - 出す.length),', '出していない: 0,')],
    ['lib/rireki.js', '★どう変わったかを 出さない★', (s) => s.replace("return x.場所 + (x.前 !== undefined ? '（' + 見せる(x.前) + ' → ' + 見せる(x.後) + '）' : '');", 'return x.場所;')],
    ['lib/rireki.js', '★AIを使っていない事を 言わない★', (s) => s.replace("else 出.push('AIは使っていません');", '')],
    ['lib/rireki.js', '★「1円もかかりません」と書く★', (s) => s.replace("else 出.push('AIは使っていません');", "else 出.push('1円もかかりません');")],
    ['book.html', '★組み立てる所を 2つにする（同じに見えなくなる）★',
      (s) => s.replace('function 履歴を描く(', 'function 履歴を描く2(){}\nfunction 履歴を描く(')],
    /* ★12-16 RIREKI200★ */
    ['js/rireki-store.js', '★ファイルを 倉庫で 絞らない★', (s) => s.replace("(ファイル ? '&file_name=eq.' + encodeURIComponent(ファイル) : '')", "''")],
    ['js/rireki-store.js', '★1回で 多く頼む（サーバに 黙って 切られる）★', (s) => s.replace("'&order=itsu.desc&limit=' + (一頁 + 1)", "'&order=itsu.desc&limit=' + 5000")],
    ['js/rireki-store.js', '★「もっと」を 言わない★', (s) => s.replace('var もっと = a.length > 一頁;', 'var もっと = false;')],
    ['js/rireki-store.js', '★続きの頁にも 仮置きを 混ぜる★', (s) => s.replace('var 仮 = から === 0 ? 仮置き.map(直す) : [];', 'var 仮 = 仮置き.map(直す);')],
    ['book.html', '★続きが 読めない時に 出ている分を 消す★', (s) => s.replace("_rirekiKaketa = true; 履歴を描く(_rirekiIma || [], opt); return;", "_rirekiKaketa = true; 履歴を描く([], opt); return;")],
    ['book.html', '★画面で 200件に 切る★', (s) => s.replace('ファイル: _rirekiFile, 上限: Infinity', 'ファイル: _rirekiFile, 上限: 200')],
    ['book.html', '★客のブックに 履歴のタブを足す★', (s) => s.replace('function 履歴を描く(', "var 履歴シート = '履歴シート';\nfunction 履歴を描く(")],
  ];
  let red = 0;
  for (const [rel, name, brk] of BREAKS) {
    const orig = fs.readFileSync(path.join(ROOT, rel), 'utf8');
    const bad = brk(orig);
    if (bad === orig) { console.log('  ★置換できず★  ' + name); continue; }
    const f = path.join(TMP, rel.replace(/[\\/]/g, '_'));
    fs.writeFileSync(f, bad, 'utf8');
    const env = Object.assign({}, process.env, { EXALLY_RIREKI_OVERRIDE: JSON.stringify({ [rel]: f }) });
    const r = spawnSync(process.execPath, ['--max-old-space-size=4096', path.join(__dirname, 'rireki.test.mjs')], { encoding: 'utf8', env });
    if (r.status !== 0) { red++; console.log('  赤くなった  ' + name); }
    else console.log('  ★素通り★  ' + name);
  }
  try { fs.rmSync(TMP, { recursive: true, force: true }); } catch (e) { /* 消せなくても検査は済んでいる */ }
  console.log('');
  console.log('  ' + red + '/' + BREAKS.length + ' 通りで赤くなった');
  process.exit(red === BREAKS.length ? 0 : 1);
}

process.exit(fail ? 1 : 0);
