/* kieru-utsusu-webkit.mjs ･･･ ★開いた 本の 0・式・TRUE・溢れを 引いて 埋める／Ctrl+D・R／コピー 貼り／切り取り／記号 で 写しても 消えないか★
 *  （2026-12-20 KIERU-2a・紙 sadame_exally_kieru2 v6 ＋ sadame_exally_kieru2_shiken）
 *  ★前（本番も）★ 写す 道が v||'' を 読んだ＝開いた 0 と 式が '' に なり 貼り先を 消した（B1 の 式が 消えた まま 書き出しも 通った）
 *  ★直し★ 値は 編集の字 で 写す。開いた 式・TRUE/FALSE・溢れ先が 元に 在れば 何も 書かずに 断って 帯で 言う（式を 写すのは KIERU-2b）
 *  ★材料★ tests/fixtures/kieru-utsusu/utsusu.xlsx（Excel COM 製）：A1:A6=0・B1 =A1+1・C1 TRUE・D1 =SEQUENCE(3)（D2:D3 溢れ）・E1:G6 'x'・H1 7・H2 9
 *  ★向き先★ 倉庫に 触らない（ログインの 幕を 外すだけ・保存は 手元の 落とし物）
 *  ★--self-test★ 配る book.html を 1か所ずつ 壊し（紙の 壊す 一覧 11本）、どれも 赤に なるか
 *  ★--book <道>★ 別の book.html で 走らせる（直す 前に 赤かを 測る 時だけ）
 *  ★走らせ方★ node tests/kieru-utsusu-webkit.mjs [--self-test]（CI の webkit の 脚が tests/run.js の 名簿から 拾う）
 */
import path from 'node:path'; import http from 'node:http'; import fs from 'node:fs';
import os from 'node:os';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { borrow, launch } from '../scripts/_borrow-playwright.mjs';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const require_ = createRequire(pathToFileURL(path.join(ROOT, 'package.json')));
const XLSX = require_(path.join(ROOT, 'lib/xlsx.full.min.js'));
const 自己 = process.argv.includes('--self-test');
/* ★--part=i/N★（CI-WARI 2026-12-21）壊しを i 番目の 組だけ 回す（k % N === i-1）。CI の WebKit の 脚に 割る 為（1本で 25分 だった）。名簿に 1/N〜N/N が 全部 在るかは tests/shard-cover.test.mjs */
const 部a = process.argv.find((x) => /^--part=/.test(x));
const 部 = 部a ? (/^--part=(\d+)\/(\d+)$/.exec(部a) || []).slice(1).map(Number) : null;
if (部a && !(部 && 部.length === 2 && 部[0] >= 1 && 部[0] <= 部[1])) { console.log('★--part の 形が 違う★ ' + 部a); process.exit(2); }
function 部の壊し(全) { return 部 ? 全.filter((_, k) => k % 部[1] === 部[0] - 1) : 全; }
const bi = process.argv.indexOf('--book');
const 本の道 = bi > 0 ? path.resolve(process.argv[bi + 1]) : path.join(ROOT, 'book.html');
const 材料 = path.join(ROOT, 'tests/fixtures/kieru-utsusu/utsusu.xlsx');

/* ★壊す 一覧★（紙の self-test breaks・1本ずつ 単独で 赤に なる 事） */
const 壊す = [
  ['埋める 元を v||\'\' に 戻す', [["src.push(編集の字(getCell(sr,fc)));", "src.push(getCell(sr,fc).v||'');"], ["src2.push(編集の字(getCell(fr2,sc2)));", "src2.push(getCell(fr2,sc2).v||'');"]]],
  ['ctxCopy の row を v||\'\' に 戻す', [["row.push(編集の字(cell));", "row.push(cell.v||'');"]]],
  ['記号 を v||\'\' に 戻す', [["var 今 = 編集の字(cell);", "var 今 = cell ? String(cell.f !== undefined && cell.f !== '' ? cell.f : (cell.v || '')) : '';"]]],
  ['写せないか が 開いた 式を 見ない', [["&& cell.v!==cell.f) return true;   /* 開いた 式 */", "&& false) return true;"]]],
  ['写せないか が TRUE/FALSE を 見ない', [["if(typeof cell.v==='boolean') return true;", ""]]],
  ['写せないか が 溢れ先を 見ない', [["if(Object.prototype.hasOwnProperty.call(cell, '_溢れ元')) return true;", ""]]],
  ['引いて 埋める が 確かめない', [["if(範囲に写せない物(selR1,selC1,oR2,oC2)){ notify(埋められない知らせ); return false; }", ""]]],
  ['ctxCopy が 印を 付けない', [["displays:dRows,字s:(割れる?null:字s),写せない:写せない};", "displays:dRows,字s:(割れる?null:字s)};"]]],
  ['ctxPaste が 印を 見ない', [["if(copyBuffer.写せない){ notify(貼れない知らせ); hideCtxMenu(); return; }", ""]]],
  ['ctxCut が 印を 見ない', [["if(copyBuffer && copyBuffer.写せない){ notify(切り取れない知らせ); return; }", ""]]],
  ['fillFromEdge が 確かめない', [["if(dir==='down' ? 範囲に写せない物(srcR,c1,srcR,c2) : 範囲に写せない物(r1,srcC,r2,srcC)){ notify(埋められない知らせ); return; }", ""]]],
];

function 立てる(root, 本) {
  const 型 = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8',
    '.css': 'text/css; charset=utf-8', '.json': 'application/json; charset=utf-8',
    '.png': 'image/png', '.svg': 'image/svg+xml', '.ico': 'image/x-icon' };
  const s = http.createServer((q, r) => {
    const u = decodeURIComponent(String(q.url).split('?')[0]).replace(/^\/+/, '');
    if (u === 'book.html') { r.setHeader('content-type', 型['.html']); return r.end(本); }
    const f = path.join(root, u);
    if (!f.startsWith(root) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { r.statusCode = 404; return r.end('no'); }
    r.setHeader('content-type', 型[path.extname(f).toLowerCase()] || 'application/octet-stream');
    fs.createReadStream(f).pipe(r);
  });
  return new Promise((x) => s.listen(0, '127.0.0.1', () => x({
    url: 'http://127.0.0.1:' + s.address().port, 閉じる: () => s.close(),
  })));
}

async function 開く(browser, 配信) {
  const page = await browser.newPage({ viewport: { width: 1280, height: 900 }, acceptDownloads: true });
  page.on('pageerror', (e) => console.log('      [落ちた] ' + String(e.message).slice(0, 200)));
  /* ★外へ 出さない★（倉庫・外の 字型 等）＝手元の 配信 だけ 通す */
  await page.route('**/*', (rt) => (rt.request().url().startsWith(配信.url) ? rt.continue() : rt.abort()));
  await page.goto(配信.url + '/book.html', { waitUntil: 'load', timeout: 120000 });
  await page.evaluate(() => {
    document.body.classList.remove('exally-locked');
    const ov = document.getElementById('loginOv');
    if (ov) { ov.classList.remove('open'); ov.style.display = 'none'; }
  });
  await page.setInputFiles('#bookFileInput', 材料);
  await page.waitForFunction(() => (window.sheets || []).some((s) => s && s.data && Object.keys(s.data).length > 0), null, { timeout: 120000 });
  await page.waitForTimeout(600);
  const 無い = await page.evaluate(() => ['saveOpenedBook', 'ctxCopy', 'ctxPaste', 'ctxPasteValue', 'fillFromEdge', '記号を入れる', 'onTS', 'onTM', 'onTE', 'colX', 'rowY', 'cW', 'rH'].filter((n) => typeof window[n] !== 'function'));
  if (無い.length) { console.log('  ★★測れません★★ 無い ' + 無い.join(' / ')); process.exit(8); }
  return page;
}

function 道具(page, T) {
  const 位置 = (r, c, 角) => page.evaluate(([r, c, 角]) => {
    const b = document.getElementById('grid-canvas').getBoundingClientRect();
    return 角 ? { x: b.left + colX(c) + cW(c) - 1, y: b.top + rowY(r) + rH(r) - 1 } : { x: b.left + colX(c) + cW(c) / 2, y: b.top + rowY(r) + rH(r) / 2 };
  }, [r, c, 角]);
  const 押す = async (r, c) => {   /* ★本物の マウスで マスの 真ん中を 押す★ */
    const p = await 位置(r, c); await page.mouse.click(p.x, p.y); await page.waitForTimeout(150);
    const s = await page.evaluate(() => [selR1, selC1]);
    if (s[0] !== r || s[1] !== c) T('押した マス ' + r + ',' + c, false, '選ばれたのは ' + s);
  };
  const 選ぶ = async (r1, c1, r2, c2) => { await 押す(r1, c1); await page.evaluate(([r2, c2]) => { selR2 = r2; selC2 = c2; render(); }, [r2, c2]); };
  const 鍵 = async (k) => { await page.keyboard.press(k); await page.waitForTimeout(200); };
  const 打つ = async (r, c, s) => { await 押す(r, c); await page.keyboard.type(s); await 鍵('Enter'); };
  /* ★本物の マウスで 今の 選びの 右下の 角（フィルハンドル）を (r2,c2) の 角まで 引く★ */
  const 引く = async (r2, c2) => {
    const a = await page.evaluate(() => { const b = document.getElementById('grid-canvas').getBoundingClientRect(); return { x: b.left + colX(selC2) + cW(selC2) - 1, y: b.top + rowY(selR2) + rH(selR2) - 1 }; });
    const b = await 位置(r2, c2, true);
    await page.mouse.move(a.x, a.y); await page.mouse.down();
    await page.mouse.move((a.x + b.x) / 2, (a.y + b.y) / 2, { steps: 5 }); await page.mouse.move(b.x, b.y, { steps: 5 });
    await page.mouse.up(); await page.waitForTimeout(300);
  };
  /* ★タッチ★ onTS・onTM・onTE に 指の 物を 渡す（キャンバスの 道は 同じ） */
  const 指で引く = async (r2, c2) => {
    await page.evaluate(([r2, c2]) => {
      const b = document.getElementById('grid-canvas').getBoundingClientRect();
      const a = { clientX: b.left + colX(selC2) + cW(selC2) - 1, clientY: b.top + rowY(selR2) + rH(selR2) - 1 };
      const z = { clientX: b.left + colX(c2) + cW(c2) - 1, clientY: b.top + rowY(r2) + rH(r2) - 1 };
      const ev = (t) => ({ touches: t ? [t] : [], changedTouches: [t || z], preventDefault() {}, stopPropagation() {} });
      onTS(ev(a)); onTM(ev(z)); onTE(ev(null));
    }, [r2, c2]);
    await page.waitForTimeout(300);
  };
  const 物 = (k) => page.evaluate((k) => { const o = sheets[activeSheet].data[k]; return o ? { v: o.v, f: o.f, d: o.d } : null; }, k);
  const 字 = async (k) => { const o = await 物(k); return o ? (typeof o.f === 'string' && o.f !== '' ? o.f : String(o.v ?? '')) : ''; };
  const 帯 = () => page.evaluate(() => { const t = document.getElementById('toast'); return t ? String(t.textContent || '').trim() : ''; });
  const 帯を消す = () => page.evaluate(() => { const t = document.getElementById('toast'); if (t) t.textContent = ''; });
  return { 押す, 選ぶ, 鍵, 打つ, 引く, 指で引く, 物, 字, 帯, 帯を消す };
}

async function 保存(page) {
  const 落とし物 = page.waitForEvent('download', { timeout: 30000 }).catch(() => null);
  await page.evaluate(() => { window.saveOpenedBook(); });
  await page.waitForTimeout(1200);
  const 窓 = await page.evaluate(() => { const go = document.getElementById('diffGo'); return !!(go && go.offsetWidth > 0); });
  if (窓) await page.click('#diffGo');
  const dl = await 落とし物;
  await page.waitForTimeout(400);
  const 帯 = await page.evaluate(() => { const t = document.getElementById('toast'); return t ? String(t.textContent || '').trim() : ''; });
  return { dl, 帯 };
}

async function 走らせる(browser, 本, 名) {
  let pass = 0, fail = 0;
  const T = (n, ok, m) => {
    if (ok) { pass++; if (!名) console.log('  ok   ' + n); }
    else { fail++; console.log('  NG   ' + n + (m ? '\n       ' + String(m).slice(0, 300) : '')); }
  };
  const 配信 = await 立てる(ROOT, 本);
  const 落とし先 = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-utsusu-'));
  try {
    /* ── 頁1：書き出し（U14・U15）＝ファイルに 無い マスへ 入れる 前に 測る ── */
    let page = await 開く(browser, 配信);
    try {
      const d = 道具(page, T);
      // U14 A1(0) を コピーし ファイルに 在る E1:F1 へ 貼る → '0' '0' → 書き出せる・B1 C1 D1 は 元の まま
      await d.押す(0, 0); await d.鍵('Control+c'); await d.選ぶ(0, 4, 0, 5); await d.鍵('Control+v');
      T('U14 E1 ＝ 0', await d.字('0,4') === '0', JSON.stringify(await d.物('0,4')));
      T('U14 F1 ＝ 0', await d.字('0,5') === '0', JSON.stringify(await d.物('0,5')));
      const 一 = await 保存(page);
      T('U14 書き出せる', !!一.dl, '帯 ' + 一.帯.slice(0, 200));
      if (一.dl) {
        const 出た = path.join(落とし先, '出14.xlsx'); await 一.dl.saveAs(出た);
        const ws = XLSX.read(fs.readFileSync(出た), { type: 'buffer', cellNF: true }).Sheets['Sheet1'];
        for (const a of ['E1', 'F1']) T('U14 保存 ' + a + ' ＝ 数 0', !!ws[a] && ws[a].t === 'n' && ws[a].v === 0, JSON.stringify(ws[a]));
        T('U14 保存 B1 ＝ 式 A1+1', !!ws.B1 && ws.B1.f === 'A1+1', JSON.stringify(ws.B1));
        T('U14 保存 C1 ＝ TRUE', !!ws.C1 && ws.C1.t === 'b' && ws.C1.v === true, JSON.stringify(ws.C1));
        T('U14 保存 D1 ＝ 配列 D1:D3', !!ws.D1 && /SEQUENCE\(3\)/.test(String(ws.D1.f)) && ws.D1.F === 'D1:D3', JSON.stringify(ws.D1));
      }
      // U15 H1(7) を ファイルに 無い I1 へ 引く → 書き出しは c0g の 帯で 止まる
      await d.押す(0, 7); await d.引く(0, 8);
      T('U15 I1 ＝ 7', await d.字('0,8') === '7', JSON.stringify(await d.物('0,8')));
      const 二 = await 保存(page);
      T('U15 落とし物 無し', !二.dl);
      T('U15 帯で 言う（まだ 書き出せない 物）', /まだ 書き出せない 物/.test(二.帯), JSON.stringify(二.帯.slice(0, 200)));
    } finally { await page.close().catch(() => {}); }

    /* ── 頁2：写す 道 ── */
    page = await 開く(browser, 配信);
    try {
      const d = 道具(page, T);
      const 断り = async (名, 字, 型) => { const t = await d.帯(); T(名 + ' 帯で 言う', t.indexOf(型) >= 0 && t.indexOf('何も') >= 0, JSON.stringify(t.slice(0, 160))); };
      // U2 B1（開いた 式）を 下へ B3 まで 引く → 断る・B2 'keep' B3 無し
      await d.打つ(1, 1, 'keep'); await d.帯を消す();
      await d.押す(0, 1); await d.引く(2, 1);
      T('U2 B2 keep の まま', await d.字('1,1') === 'keep', JSON.stringify(await d.物('1,1')));
      T('U2 B3 書かない', (await d.物('2,1')) === null, JSON.stringify(await d.物('2,1')));
      T('U2 B1 式の まま', (await d.物('0,1') || {}).f === '=A1+1', JSON.stringify(await d.物('0,1')));
      await 断り('U2', null, '埋められません');
      // U11 Ctrl+D：溢れ先 D3 の 下・TRUE C1 の 下・開いた 式 B1 の 下 → 断る／開いた 0 A6 の 下 → '0'
      await d.打つ(3, 3, 'keep'); await d.帯を消す(); await d.押す(3, 3); await d.鍵('Control+d');
      T('U11 D4（溢れ先の 下）keep の まま', await d.字('3,3') === 'keep', JSON.stringify(await d.物('3,3')));
      await 断り('U11 溢れ', null, '埋められません');
      await d.打つ(1, 2, 'keep'); await d.帯を消す(); await d.押す(1, 2); await d.鍵('Control+d');
      T('U11 C2（TRUE の 下）keep の まま', await d.字('1,2') === 'keep', JSON.stringify(await d.物('1,2')));
      await 断り('U11 TRUE', null, '埋められません');
      await d.帯を消す(); await d.押す(1, 1); await d.鍵('Control+d');
      T('U11 B2（開いた 式の 下）keep の まま', await d.字('1,1') === 'keep', JSON.stringify(await d.物('1,1')));
      await 断り('U11 式', null, '埋められません');
      await d.押す(6, 0); await d.鍵('Control+d');
      T('U11 A7（開いた 0 の 下）＝ 0', await d.字('6,0') === '0', JSON.stringify(await d.物('6,0')));
      // U5 B1 Ctrl+C → F2 Ctrl+V → 断る・F2 x／値だけ 貼る → '1'
      await d.帯を消す(); await d.押す(0, 1); await d.鍵('Control+c'); await d.押す(1, 5); await d.鍵('Control+v');
      T('U5 F2 x の まま', await d.字('1,5') === 'x', JSON.stringify(await d.物('1,5')));
      await 断り('U5', null, '貼れません');
      await page.evaluate(() => ctxPasteValue());
      T('U5 値だけ 貼る F2 ＝ 1', await d.字('1,5') === '1', JSON.stringify(await d.物('1,5')));
      // U12 C1（TRUE）Ctrl+C → F3 Ctrl+V → 断る
      await d.帯を消す(); await d.押す(0, 2); await d.鍵('Control+c'); await d.押す(2, 5); await d.鍵('Control+v');
      T('U12 F3 x の まま', await d.字('2,5') === 'x', JSON.stringify(await d.物('2,5')));
      await 断り('U12', null, '貼れません');
      // U13 D2（溢れ先）Ctrl+C → F4 Ctrl+V → 断る
      await d.帯を消す(); await d.押す(1, 3); await d.鍵('Control+c'); await d.押す(3, 5); await d.鍵('Control+v');
      T('U13 F4 x の まま', await d.字('3,5') === 'x', JSON.stringify(await d.物('3,5')));
      await 断り('U13', null, '貼れません');
      // U10 B1 Ctrl+X → 断る・B1 式の まま → F5 Ctrl+V も 断る
      await d.帯を消す(); await d.押す(0, 1); await d.鍵('Control+x');
      T('U10 B1 式の まま', (await d.物('0,1') || {}).f === '=A1+1', JSON.stringify(await d.物('0,1')));
      await 断り('U10', null, '切り取れません');
      await d.押す(4, 5); await d.鍵('Control+v');
      T('U10 F5 x の まま', await d.字('4,5') === 'x', JSON.stringify(await d.物('4,5')));
      // U3 A4(0) Ctrl+C → H4 Ctrl+V → '0'
      await d.押す(3, 0); await d.鍵('Control+c'); await d.押す(3, 7); await d.鍵('Control+v');
      T('U3 H4 ＝ 0', await d.字('3,7') === '0', JSON.stringify(await d.物('3,7')));
      // U4 A5(0) を x の G1 へ 貼る → '0'
      await d.押す(4, 0); await d.鍵('Control+c'); await d.押す(0, 6); await d.鍵('Control+v');
      T('U4 G1（x の 上）＝ 0', await d.字('0,6') === '0', JSON.stringify(await d.物('0,6')));
      // U6 A1:A2 → H12:H13
      await d.選ぶ(0, 0, 1, 0); await d.鍵('Control+c'); await d.押す(11, 7); await d.鍵('Control+v');
      T('U6 H12 ＝ 0', await d.字('11,7') === '0', JSON.stringify(await d.物('11,7')));
      T('U6 H13 ＝ 0', await d.字('12,7') === '0', JSON.stringify(await d.物('12,7')));
      // U7 A3（開いた 0）に 記号 → '0★'
      await d.押す(2, 0); await page.evaluate(() => 記号を入れる('★'));
      T('U7 A3 ＝ 0★', await d.字('2,0') === '0★', JSON.stringify(await d.物('2,0')));
      // U8 タッチで A4(0) を 右へ B4 まで → '0'
      await d.押す(3, 0); await d.指で引く(3, 1);
      T('U8 タッチ B4 ＝ 0', await d.字('3,1') === '0', JSON.stringify(await d.物('3,1')));
      // U9 打った 7・9 を 引く → 11／打った 式を 引く → ずれる（今まで 通り）
      await d.打つ(0, 9, '7'); await d.打つ(1, 9, '9');
      await d.選ぶ(0, 9, 1, 9); await d.引く(2, 9);
      T('U9 J3 ＝ 11', await d.字('2,9') === '11', JSON.stringify(await d.物('2,9')));
      await d.打つ(0, 10, '=J1+1'); await d.押す(0, 10); await d.引く(1, 10);
      T('U9 K2 ＝ =J2+1', (await d.物('1,10') || {}).f === '=J2+1', JSON.stringify(await d.物('1,10')));
      // U1 A1(0) を 右へ C1 まで 引く → B1 C1 '0'（引いた 先は Excel と 同じく 上書き）
      await d.押す(0, 0); await d.引く(0, 2);
      T('U1 B1 ＝ 0', await d.字('0,1') === '0', JSON.stringify(await d.物('0,1')));
      T('U1 C1 ＝ 0', await d.字('0,2') === '0', JSON.stringify(await d.物('0,2')));
    } finally { await page.close().catch(() => {}); }
  } finally {
    配信.閉じる();
  }
  return { pass, fail };
}

const wk = await borrow('kieru-utsusu', 'webkit');
const browser = await launch('kieru-utsusu', wk, {}, 'webkit');
let 終 = 0;
try {
  const 元 = fs.readFileSync(本の道, 'utf8');
  if (!自己) {
    console.log('[kieru-utsusu] ★開いた 本の 0・式・TRUE・溢れを 写しても 消えないか★' + (bi > 0 ? '（--book ' + 本の道 + '）' : ''));
    const { pass, fail } = await 走らせる(browser, 元, '');
    console.log('\nkieru-utsusu: ' + pass + ' ok / ' + fail + ' NG');
    終 = fail ? 1 : 0;
  } else {
    const 回す壊し = 部の壊し(壊す);
    if (!回す壊し.length) { console.log('★--part ' + 部.join('/') + ' に 壊しが 0本＝空振り★'); process.exit(1); }
    console.log('[kieru-utsusu --self-test] ★1か所ずつ 壊して どれも 赤か★（' + 回す壊し.length + '本' + (部 ? '・part ' + 部.join('/') + '／全 ' + 壊す.length + '本' : '') + '）');
    let 素通し = 0;
    for (const [名, 換え] of 回す壊し) {
      let 本 = 元;
      for (const [a, b] of 換え) {
        const i = 本.indexOf(a);
        if (i < 0 || 本.indexOf(a, i + 1) >= 0) { console.log('  ★★測れません★★ 壊す 所が 無い／2つ 在る：' + 名 + ' ／ ' + a); process.exit(8); }
        本 = 本.slice(0, i) + b + 本.slice(i + a.length);
      }
      console.log('  ── 壊す：' + 名);
      const { fail } = await 走らせる(browser, 本, 名);
      console.log('     → ' + (fail ? '赤 ' + fail + '（正しい）' : '★緑＝素通し★'));
      if (!fail) 素通し++;
    }
    console.log('\nkieru-utsusu --self-test: ' + (素通し ? '★素通し ' + 素通し + '本★' : '全部 赤（正しい）'));
    終 = 素通し ? 1 : 0;
  }
} finally {
  await browser.close().catch(() => {});
}
process.exit(終);
