/* zenkaku-all-webkit.mjs ･･･ ★全角で 打った 字が Excel と 同じに 残り、書き出して 開き直しても 同じか★（2026-12-22 ZENKAKU-ALL・紙 sadame_exally_zenkaku_all_a / _b v2）
 *  ★前（本番も）★ 打った 字を 全部 半角へ 直した＝ＡＢＣ商事 → ABC商事・＝ｓｈ！Ａ１ → =sh!A1（シート ＳＨ が 見つからず #REF!）
 *  ★見る 物★ 本物の book.html を WebKit で・本物の 鍵で マスの 入れ物に 打つ：
 *    Z1 ＡＢＣ商事 ⇒ 字の まま ／ Z2 １２３ ⇒ 数 123 ／ Z3 ＝"ＡＢ"＆"ｃ" ⇒ 式・字の 中は そのまま・答え ＡＢｃ
 *    Z4 ＝ｓｈ！Ａ１ ⇒ 本当の シート名 ＳＨ を 指す 式・答え 7
 *    ⇒ 書き出す ⇒ 借り物（SheetJS）で 読む ⇒ 同じ ⇒ 書き出した 物を 画面で 開き直す ⇒ 同じ
 *    ★式は 画面で 式の 字を 見る★。開いた .xlsx の 新しい マスに 打った 式は c0i（12-22）から <f> も 書く＝書き出しは 答えと 式・開き直しは 式を 見る
 *  ★材料★ その場で 作る（Sheet1 A1='x'・ＳＨ A1=7）＝本物の 字を 置かない・★向き先★ 倉庫に 触らない
 *  ★--self-test★ 直しを 1か所ずつ 壊し（3本）どれも 赤か
 */
import path from 'node:path'; import http from 'node:http'; import fs from 'node:fs'; import os from 'node:os';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { borrow, launch } from '../scripts/_borrow-playwright.mjs';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const require_ = createRequire(pathToFileURL(path.join(ROOT, 'package.json')));
const XLSX = require_(path.join(ROOT, 'lib/xlsx.full.min.js'));
const 自己 = process.argv.includes('--self-test');

const 落とし先 = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-zenkaku-'));
const 材料 = path.join(落とし先, 'zenkaku.xlsx');
{
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['x']]), 'Sheet1');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([[7]]), 'ＳＨ');
  fs.writeFileSync(材料, XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }));
}

/* ★打つ 物★ Z 列（25）＝材料に マスが 無い 所 */
const 打つ = [
  { 番地: 'Z1', r: 0, 字: 'ＡＢＣ商事' },
  { 番地: 'Z2', r: 1, 字: '１２３' },
  { 番地: 'Z3', r: 2, 字: '＝"ＡＢ"＆"ｃ"' },
  { 番地: 'Z4', r: 3, 字: '＝ｓｈ！Ａ１' },
];
/* ★答え★（実Excel COM：out.tsv O1・値 半角・out7 字の 中・out5/S10 シート名） */
const 答え = {
  Z1: { t: 's', v: 'ＡＢＣ商事' },
  Z2: { t: 'n', v: 123 },
  Z3: { t: 's', v: 'ＡＢｃ', 式: (f) => f.indexOf('"ＡＢ"') >= 0 && f.indexOf('"ｃ"') >= 0 },
  Z4: { t: 'n', v: 7, 答えだけ: true, 式: (f) => /^'?ＳＨ'?!A1$/.test(f.replace(/^=/, '')) },
};

const 壊す = [
  ['§1 字の まま を 外す', [['return _全角は値か(h) ? h : v;', 'return h;']]],
  ['字の 中を 飛ばさない', [["if(c === '\\uE000'){ 出 += '\"' + 字ら[字の番++].replace(/\"/g, '\"\"') + '\"'; i++; continue; }",
    "if(c === '\\uE000'){ 出 += '\"' + _半角に(字ら[字の番++]).replace(/\"/g, '\"\"') + '\"'; i++; continue; }"]]],
  ['B2 シート名を 探さない', [['if(シートか){ var 名2 = _シートを探す(字);', 'if(シートか){ var 名2 = null;']]],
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

async function 開く(page, 配信, 本の道) {
  await page.goto(配信.url + '/book.html', { waitUntil: 'load', timeout: 120000 });
  await page.evaluate(() => {
    document.body.classList.remove('exally-locked');
    const ov = document.getElementById('loginOv');
    if (ov) { ov.classList.remove('open'); ov.style.display = 'none'; }
  });
  await page.setInputFiles('#bookFileInput', 本の道);
  await page.waitForFunction(() => (window.sheets || []).some((s) => s && s.data && Object.keys(s.data).length > 0), null, { timeout: 120000 });
  await page.waitForTimeout(600);
  const 無い = await page.evaluate(() => ['setCell', '_打つ', 'saveOpenedBook', 'updateBar', 'render'].filter((n) => typeof window[n] !== 'function'));
  if (無い.length) { console.log('  ★★測れません★★ 無い ' + 無い.join(' / ')); process.exit(8); }
  const 名 = await page.evaluate(() => sheets.map((s) => s.name));
  if (名.join('|') !== 'Sheet1|ＳＨ') { console.log('  ★★材料の シート名が 違う★★ ' + JSON.stringify(名)); process.exit(8); }
  await page.evaluate(() => { activeSheet = 0; render(); });
}

const 画面の物 = (page, r, c) => page.evaluate(([r, c]) => { const o = sheets[0].data[r + ',' + c]; return o ? { v: o.v, f: o.f } : null; }, [r, c]);

async function 走らせる(browser, 本, 名) {
  let pass = 0, fail = 0;
  const T = (n, ok, m) => {
    if (ok) { pass++; if (!名) console.log('  ok   ' + n); }
    else { fail++; console.log('  NG   ' + n + (m ? '\n       ' + String(m).slice(0, 300) : '')); }
  };
  const 配信 = await 立てる(ROOT, 本);
  const page = await browser.newPage({ viewport: { width: 1280, height: 900 }, acceptDownloads: true });
  page.on('pageerror', (e) => console.log('      [落ちた] ' + String(e.message).slice(0, 200)));
  await page.route('**/*', (rt) => (rt.request().url().startsWith(配信.url) ? rt.continue() : rt.abort()));
  try {
    await 開く(page, 配信, 材料);
    /* ★本物の 鍵で 打つ★（マスの 入れ物・_打つ の 道＝客の 道） */
    for (const 一 of 打つ) {
      await page.evaluate(([r]) => { selR1 = selR2 = r; selC1 = selC2 = 25; updateBar(); render(); }, [一.r]);
      await page.focus('#cell-input');
      await page.keyboard.type(一.字);
      await page.keyboard.press('Enter');
      await page.waitForTimeout(250);
    }
    await page.waitForTimeout(600);
    const 画面1 = {};
    for (const 一 of 打つ) 画面1[一.番地] = await 画面の物(page, 一.r, 25);
    for (const 一 of 打つ) {
      const o = 画面1[一.番地], a = 答え[一.番地];
      /* 式の マスは 画面の v も 式の 字＝式の 字を 見る（答えは 書き出しで 見る） */
      const ok = !!o && (a.式 ? typeof o.f === 'string' && a.式(o.f) : String(o.v) === String(a.v));
      T('画面 ' + 一.番地 + ' ＝ ' + (a.式 ? '式' : a.v), ok, JSON.stringify(o));
    }

    /* ★書き出す★ */
    const 落とし物 = page.waitForEvent('download', { timeout: 120000 }).catch(() => null);
    await page.evaluate(() => { window.saveOpenedBook(); });
    await page.waitForTimeout(1200);
    const 窓 = await page.evaluate(() => { const go = document.getElementById('diffGo'); return !!(go && go.offsetWidth > 0); });
    if (窓) await page.click('#diffGo');
    const dl = await 落とし物;
    const 帯 = await page.evaluate(() => { const t = document.getElementById('toast'); return t ? String(t.textContent || '').trim() : ''; });
    T('書き出せる', !!dl, '帯 ' + JSON.stringify(帯.slice(0, 200)));
    if (!dl) return { pass, fail };
    const 出た = path.join(落とし先, '出-' + (名 ? 名.slice(0, 2) : 'main') + '-' + Date.now() + '.xlsx');
    await dl.saveAs(出た);

    /* ★借り物で 読む★ */
    const wb = XLSX.read(fs.readFileSync(出た), { type: 'buffer' });
    T('出た 本の シート名 ＝ Sheet1 ／ ＳＨ', wb.SheetNames.join('|') === 'Sheet1|ＳＨ', JSON.stringify(wb.SheetNames));
    const ws = wb.Sheets[wb.SheetNames[0]];
    for (const 一 of 打つ) {
      const c = ws[一.番地], a = 答え[一.番地];
      const ok = !!c && c.t === a.t && String(c.v) === String(a.v) && (a.式 && !a.答えだけ ? typeof c.f === 'string' && a.式('=' + c.f) : !c.f);   /* c0i：新しい マスの 式は <f> も 書く・Z4 は 引用符の 無い 日本語の シート名＝門が 断る（G3）＝答えだけ */
      T('出た 本 ' + 一.番地 + ' ＝ ' + a.t + ' ' + a.v + (a.式 && !a.答えだけ ? '・式' : ''), ok, JSON.stringify(c ? { t: c.t, v: c.v, f: c.f } : null));
    }
    T('出た 本 A1 ＝ x（元の マスは そのまま）', ws.A1 && ws.A1.v === 'x', JSON.stringify(ws.A1));
    const sh = wb.Sheets['ＳＨ'];
    T('出た 本 ＳＨ!A1 ＝ 7（元の マスは そのまま）', sh && sh.A1 && sh.A1.v === 7, JSON.stringify(sh && sh.A1));

    /* ★画面で 開き直す★ */
    const p2 = await browser.newPage({ viewport: { width: 1280, height: 900 } });
    p2.on('pageerror', (e) => console.log('      [落ちた2] ' + String(e.message).slice(0, 200)));
    await p2.route('**/*', (rt) => (rt.request().url().startsWith(配信.url) ? rt.continue() : rt.abort()));
    try {
      await 開く(p2, 配信, 出た);
      for (const 一 of 打つ) {
        const o = await 画面の物(p2, 一.r, 25), a = 答え[一.番地];
        T('開き直し ' + 一.番地 + ' ＝ ' + (a.式 && !a.答えだけ ? '式' : a.v), !!o && (a.式 && !a.答えだけ ? typeof o.f === 'string' && a.式(o.f) : String(o.v) === String(a.v)), JSON.stringify(o));
      }
    } finally { await p2.close().catch(() => {}); }
  } finally { await page.close().catch(() => {}); 配信.閉じる(); }
  return { pass, fail };
}

const wk = await borrow('zenkaku-all', 'webkit');
const browser = await launch('zenkaku-all', wk, {}, 'webkit');
let 終 = 0;
try {
  const 元 = fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8');
  if (!自己) {
    console.log('[zenkaku-all-webkit] ★全角で 打った 字が Excel と 同じに 残り、書き出して 開き直しても 同じか★');
    const { pass, fail } = await 走らせる(browser, 元, '');
    console.log('\nzenkaku-all-webkit: ' + pass + ' ok / ' + fail + ' NG');
    終 = fail ? 1 : 0;
  } else {
    console.log('[zenkaku-all-webkit --self-test] ★1か所ずつ 壊して どれも 赤か★（' + 壊す.length + '本）');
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
    console.log('\nzenkaku-all-webkit --self-test: ' + (素通し ? '★素通し ' + 素通し + '本★' : '全部 赤（正しい）'));
    終 = 素通し ? 1 : 0;
  }
} finally { await browser.close().catch(() => {}); fs.rmSync(落とし先, { recursive: true, force: true }); }
process.exit(終);
