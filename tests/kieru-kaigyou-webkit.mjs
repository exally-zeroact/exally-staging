/* kieru-kaigyou-webkit.mjs ･･･ ★改行（Alt+Enter）の 在る マスを 写して 貼っても 行が 割れず 下の マスを 消さないか★
 *  （2026-12-21 KIERU-2b-2・紙 sadame_exally_kieru2b2 v2 ＋ sadame_exally_kieru2b2_shiken）
 *  ★前（本番も）★ ctxCopy が \t・\n で 繋いだ 字を ctxPaste が 割り直した＝'a\nb' が 2行に 割れ、下の マスを 黙って 上書き（'=1+\n2' は '=1+' に 壊れた）
 *  ★直し★ 写した 時の 表（行×列の 編集の字）で 貼る。表の 無い AI の 答え（copyText）だけ 今まで 通り 割る
 *  ★数え★ 書いた マスの 数＝元に戻すの 控えの 増え（setCell は 1マス 1件）＝外の マスを 書いていない 証
 *  ★材料★ tests/fixtures/kieru-utsusu/utsusu.xlsx（A1:A6 は 開いた 0）・★向き先★ 倉庫に 触らない
 *  ★--self-test★ 直しを 1か所ずつ 壊し（3本）どれも 赤か ／ ★--book <道>★ 別の book.html（直す 前に 赤かを 測る 時）
 */
import path from 'node:path'; import http from 'node:http'; import fs from 'node:fs';
import { fileURLToPath } from 'node:url';
import { borrow, launch } from '../scripts/_borrow-playwright.mjs';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const 自己 = process.argv.includes('--self-test');
const bi = process.argv.indexOf('--book');
const 本の道 = bi > 0 ? path.resolve(process.argv[bi + 1]) : path.join(ROOT, 'book.html');
const 材料 = path.join(ROOT, 'tests/fixtures/kieru-utsusu/utsusu.xlsx');

/* ★壊す 一覧★（試験の紙 b1〜b3・1本ずつ 単独で 赤に なる 事・丁度 1回 当たらなければ exit 8） */
const 壊す = [
  ['b1 ctxPaste が 表を 見ない（text を 割る）', [["Array.isArray(copyBuffer.表) ? copyBuffer.表 :", "false ? 0 :"]]],
  ['b2 表を v||\'\' で 作る', [["表Row.push(編集の字(cell));", "表Row.push(cell.v||'');"]]],
  ['b3 表を 覚えない', [["text:text,表:表,formulas:", "text:text,formulas:"]]],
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


async function 走らせる(browser, 本, 名) {
  let pass = 0, fail = 0;
  const T = (n, ok, m) => {
    if (ok) { pass++; if (!名) console.log('  ok   ' + n); }
    else { fail++; console.log('  NG   ' + n + (m ? '\n       ' + String(m).slice(0, 300) : '')); }
  };
  const 配信 = await 立てる(ROOT, 本);
  try {
    const page = await 開く(browser, 配信);
    try {
      const d = 道具(page, T);
      const 置く = (list) => page.evaluate((list) => { list.forEach(([r, c, v]) => setCell(r, c, v)); render(); }, list);
      const 控え = () => page.evaluate(() => undoStack.length);
      const 貼る = async (r, c) => { await page.evaluate(([r, c]) => { selR1 = selR2 = r; selC1 = selC2 = c; ctxPaste(); }, [r, c]); };
      const 写す = (r1, c1, r2, c2) => page.evaluate(([r1, c1, r2, c2]) => { selR1 = r1; selC1 = c1; selR2 = r2; selC2 = c2; ctxCopy(); }, [r1, c1, r2, c2]);
      const 空 = async (k) => (await d.字(k)) === '';

      // U1 J1 'a\nb' K1 'x' → J3 に 貼る：J3 K3 だけ 書く・J4 K4 は 残る・控え +2・Ctrl+Z 2回で 戻る
      await 置く([[0, 9, 'a\nb'], [0, 10, 'x'], [3, 9, 'keepJ4'], [3, 10, 'keepK4']]);
      await 写す(0, 9, 0, 10); let n0 = await 控え(); await 貼る(2, 9);
      T('U1 J3 ＝ a⏎b', await d.字('2,9') === 'a\nb', JSON.stringify(await d.物('2,9')));
      T('U1 K3 ＝ x', await d.字('2,10') === 'x', JSON.stringify(await d.物('2,10')));
      T('U1 J4 残る', await d.字('3,9') === 'keepJ4', JSON.stringify(await d.物('3,9')));
      T('U1 K4 残る', await d.字('3,10') === 'keepK4', JSON.stringify(await d.物('3,10')));
      T('U1 控え ＋2', (await 控え()) - n0 === 2, String((await 控え()) - n0));
      await d.押す(5, 15); await d.鍵('Control+z'); await d.鍵('Control+z');
      T('U1 Ctrl+Z 2回で J3 K3 空', (await 空('2,9')) && (await 空('2,10')), JSON.stringify([await d.物('2,9'), await d.物('2,10')]));
      T('U1 Ctrl+Z の 後も J4 K4 残る', await d.字('3,9') === 'keepJ4' && await d.字('3,10') === 'keepK4');

      // U2 J6 打った 式 '=1+\n2' → L6：式の まま・L7 残る・控え +1
      await 置く([[5, 9, '=1+\n2'], [6, 11, 'keepL7']]);
      await 写す(5, 9, 5, 9); n0 = await 控え(); await 貼る(5, 11);
      T('U2 L6 ＝ =1+⏎2', ((await d.物('5,11')) || {}).f === '=1+\n2', JSON.stringify(await d.物('5,11')));
      T('U2 L7 残る', await d.字('6,11') === 'keepL7', JSON.stringify(await d.物('6,11')));
      T('U2 控え ＋1', (await 控え()) - n0 === 1, String((await 控え()) - n0));

      // U3 縦 J9 'p\nq' J10 'r' → M9：M9 M10 だけ・M11 残る・控え +2
      await 置く([[8, 9, 'p\nq'], [9, 9, 'r'], [10, 12, 'keepM11']]);
      await 写す(8, 9, 9, 9); n0 = await 控え(); await 貼る(8, 12);
      T('U3 M9 ＝ p⏎q', await d.字('8,12') === 'p\nq', JSON.stringify(await d.物('8,12')));
      T('U3 M10 ＝ r', await d.字('9,12') === 'r', JSON.stringify(await d.物('9,12')));
      T('U3 M11 残る', await d.字('10,12') === 'keepM11', JSON.stringify(await d.物('10,12')));
      T('U3 控え ＋2', (await 控え()) - n0 === 2, String((await 控え()) - n0));

      // U4 J1 1マス → N1:O2 の 選び：4マス 'a\nb'・N3 P1 は 書かない・控え +4
      await 置く([[2, 13, 'keepN3'], [0, 15, 'keepP1']]);
      await 写す(0, 9, 0, 9); n0 = await 控え();
      await page.evaluate(() => { selR1 = 0; selC1 = 13; selR2 = 1; selC2 = 14; ctxPaste(); });
      let 四 = true; for (const k of ['0,13', '0,14', '1,13', '1,14']) if (await d.字(k) !== 'a\nb') 四 = false;
      T('U4 N1:O2 ＝ a⏎b ×4', 四);
      T('U4 N3 P1 残る', await d.字('2,13') === 'keepN3' && await d.字('0,15') === 'keepP1');
      T('U4 控え ＋4', (await 控え()) - n0 === 4, String((await 控え()) - n0));

      // U5 クリップの 箱：J1:K1 → H1 を 写し、箱の 1番（前の 物）を Q1 へ
      await 写す(0, 9, 0, 10); await 写す(0, 7, 0, 7);
      const 箱字 = await page.evaluate(() => クリップの箱[1] && クリップの箱[1].text);
      T('U5 箱の 1番 ＝ J1:K1', 箱字 === 'a\nb\tx', JSON.stringify(箱字));
      await 置く([[1, 16, 'keepQ2']]);
      await page.evaluate(() => { selR1 = selR2 = 0; selC1 = selC2 = 16; クリップから貼る(1); });
      T('U5 Q1 ＝ a⏎b', await d.字('0,16') === 'a\nb', JSON.stringify(await d.物('0,16')));
      T('U5 R1 ＝ x', await d.字('0,17') === 'x', JSON.stringify(await d.物('0,17')));
      T('U5 Q2 残る', await d.字('1,16') === 'keepQ2', JSON.stringify(await d.物('1,16')));

      // U6 AI の 答え（copyText）は 今まで 通り 割る：'1\t2\n3\t4' → S1:T2
      await page.evaluate(() => { selR1 = selR2 = 0; selC1 = selC2 = 18; copyText(document.createElement('button'), '1\t2\n3\t4'); });
      await page.waitForTimeout(300);
      await 貼る(0, 18);
      T('U6 S1 T1 S2 T2 ＝ 1 2 3 4', [await d.字('0,18'), await d.字('0,19'), await d.字('1,18'), await d.字('1,19')].join(',') === '1,2,3,4',
        [await d.字('0,18'), await d.字('0,19'), await d.字('1,18'), await d.字('1,19')].join(','));

      // U7 本物の 鍵 Ctrl+C／Ctrl+V：J1:K1 → J20
      await 置く([[20, 9, 'keepJ21'], [20, 10, 'keepK21']]);
      await d.選ぶ(0, 9, 0, 10); await d.鍵('Control+c'); await d.押す(19, 9); await d.鍵('Control+v');
      T('U7 J20 ＝ a⏎b', await d.字('19,9') === 'a\nb', JSON.stringify(await d.物('19,9')));
      T('U7 K20 ＝ x', await d.字('19,10') === 'x', JSON.stringify(await d.物('19,10')));
      T('U7 J21 K21 残る', await d.字('20,9') === 'keepJ21' && await d.字('20,10') === 'keepK21');

      // U8 右クリックの メニュー［貼り付け］：J1:K1 → J24
      await 置く([[24, 9, 'keepJ25']]);
      await 写す(0, 9, 0, 10);
      await d.押す(23, 9);
      const p = await page.evaluate(() => { const b = document.getElementById('grid-canvas').getBoundingClientRect(); return { x: b.left + colX(9) + cW(9) / 2, y: b.top + rowY(23) + rH(23) / 2 }; });
      await page.mouse.click(p.x, p.y, { button: 'right' }); await page.waitForTimeout(300);
      /* ★釦の 字は「📌 貼り付け」＋鍵の 字「Ctrl+V」＝字で 合わせず、描いた 時の 印 data-ctx で 探す（12-21 CI で 字が 合わず 赤） */
      const 釦 = page.locator('#ctx-menu .ctx-item[data-ctx="ctxPaste"]').first();
      const 在る = (await 釦.count()) > 0 && await 釦.isVisible();
      T('U8 メニューに［貼り付け］が 見える', 在る);
      if (在る) { await 釦.click(); await page.waitForTimeout(400); }
      T('U8 J24 ＝ a⏎b', await d.字('23,9') === 'a\nb', JSON.stringify(await d.物('23,9')));
      T('U8 J25 残る', await d.字('24,9') === 'keepJ25', JSON.stringify(await d.物('24,9')));

      // U9 開いた 0（A6）＋ 改行 A7 → K8：K8 '0'・K9 'a\nb'・K10 残る
      const a6 = await d.物('5,0');
      T('U9 材料 A6 は 開いた 0', !!a6 && a6.v === 0, JSON.stringify(a6));
      await 置く([[6, 0, 'a\nb'], [9, 10, 'keepK10']]);
      await 写す(5, 0, 6, 0); await 貼る(7, 10);
      T('U9 K8 ＝ 0', await d.字('7,10') === '0', JSON.stringify(await d.物('7,10')));
      T('U9 K9 ＝ a⏎b', await d.字('8,10') === 'a\nb', JSON.stringify(await d.物('8,10')));
      T('U9 K10 残る', await d.字('9,10') === 'keepK10', JSON.stringify(await d.物('9,10')));
    } finally { await page.close().catch(() => {}); }
  } finally { 配信.閉じる(); }
  return { pass, fail };
}

const wk = await borrow('kieru-kaigyou', 'webkit');
const browser = await launch('kieru-kaigyou', wk, {}, 'webkit');
let 終 = 0;
try {
  const 元 = fs.readFileSync(本の道, 'utf8');
  if (!自己) {
    console.log('[kieru-kaigyou] ★改行の 在る マスを 写して 貼っても 下を 消さないか★' + (bi > 0 ? '（--book ' + 本の道 + '）' : ''));
    const { pass, fail } = await 走らせる(browser, 元, '');
    console.log('\nkieru-kaigyou: ' + pass + ' ok / ' + fail + ' NG');
    終 = fail ? 1 : 0;
  } else {
    console.log('[kieru-kaigyou --self-test] ★1か所ずつ 壊して どれも 赤か★（' + 壊す.length + '本）');
    let 素通し = 0;
    for (const [名, 換え] of 壊す) {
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
    console.log('\nkieru-kaigyou --self-test: ' + (素通し ? '★素通し ' + 素通し + '本★' : '全部 赤（正しい）'));
    終 = 素通し ? 1 : 0;
  }
} finally { await browser.close().catch(() => {}); }
process.exit(終);
