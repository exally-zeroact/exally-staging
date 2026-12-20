/* kieru-hensyu-webkit.mjs ･･･ ★開いた 本の マスを F2・数式バーで 触っても 0・値・式が 消えないか★（2026-12-20 KIERU-1・紙 sadame_exally_zero_kieru v5.1 ＋ sadame_exally_kieru1_shiken）
 *  ★前（本番も）★ 開いた .xlsx の マスは 値が {v:0,f:''}・式が {v:'',f:'=..'} で 持つのに、F2 は v||''・帯は f||'' を 見た
 *    ＝0 と 式が 空に 見えて Enter で 消えた。Enter・Tab は マスの 入力欄と onKD で 2回 効いた（編集が 開き直し・2つ 動いた）
 *  ★見る 物★ 本物の book.html を WebKit で：キャンバスを 本物の マウスで 押し、本物の キーで 打つ → 物・undo の 数・書き出した ファイル
 *  ★向き先★ 倉庫に 触らない（ログインの 幕を 外すだけ・保存は 手元の 落とし物）
 *  ★--self-test★ 配る book.html を 1か所ずつ 壊し（紙の 壊す 一覧 10本）、どれも 赤に なるか
 *  ★--book <道>★ 別の book.html で 走らせる（直す 前に 赤かを 測る 時だけ）
 *  ★走らせ方★ node tests/kieru-hensyu-webkit.mjs [--self-test]（CI の webkit の 脚が tests/run.js の 名簿から 拾う）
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
const bi = process.argv.indexOf('--book');
const 本の道 = bi > 0 ? path.resolve(process.argv[bi + 1]) : path.join(ROOT, 'book.html');
const 材料 = path.join(ROOT, 'tests/fixtures/kata-de-kaku/general.xlsx');   // A1〜A12 = 0（標準）・B1 = =A1+1

/* ★壊す 一覧★（紙の self-test breaks・1本ずつ 単独で 赤に なる 事） */
const 壊す = [
  ['A：F2 が v||\'\'', [["el.value=編集の字(getCell(r,c));", "el.value=(getCell(r,c).v||'');"]]],
  ['A：帯が f||\'\'', [["fi.value=編集の字(cell).replace(", "fi.value=((cell&&cell.f)||'').replace("]]],
  ['A：フォームを 開く 所が 前の 行', [["帯に入れる(帯, getCell(selR1, selC1), selR1, selC1);", "帯.value = (getCell(selR1, selC1).f || '').replace(/\\n/g, ' ↵ ');"]]],
  ['C：commitEdit が いつも 書く', [["if(typeof editingCell.始め==='string' && el.value===editingCell.始め)", "if(false)"]]],
  ['C：fkbCommit が いつも 書く', [["if(帯は変わってないか(fi)){ _下書きを戻す(); fkbHide();", "if(false){ _下書きを戻す(); fkbHide();"]]],
  ['C：_帯を確定 が 計算し直した 字と 比べる', [["if(帯は変わってないか(fi)) return true;", ""]]],
  ['C：帯の 始め が 物を 見ない', [["&& b.data[b.key]===b.物 ", ""]]],
  ['C：始め を editingCell の 外に 置く', [["editingCell.始め=el.value;", "window.__始め外=el.value;"], ["if(typeof editingCell.始め==='string' && el.value===editingCell.始め)", "if(typeof window.__始め外==='string' && el.value===window.__始め外)"]]],
  ['B：Enter・Tab に 印を 付けない', [["if(!e.shiftKey) e.__セル入れ済み=true;", ""], ["e.preventDefault();e.__セル入れ済み=true;", "e.preventDefault();"]]],
  ['cancelEdit が 帯を 入れ直さない', [["  updateBar();   /* 帯に 写った 打ちかけを", "  /* 帯に 写った 打ちかけを"]]],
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

async function 走らせる(browser, 本, 名) {
  let pass = 0, fail = 0;
  const T = (n, ok, m) => {
    if (ok) { pass++; if (!名) console.log('  ok   ' + n); }
    else { fail++; console.log('  NG   ' + n + (m ? '\n       ' + String(m).slice(0, 300) : '')); }
  };
  const 配信 = await 立てる(ROOT, 本);
  const page = await browser.newPage({ viewport: { width: 1280, height: 900 }, acceptDownloads: true });
  const 落とし先 = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-kieru-'));
  try {
    page.on('pageerror', (e) => console.log('      [落ちた] ' + String(e.message).slice(0, 200)));
    await page.goto(配信.url + '/book.html', { waitUntil: 'load', timeout: 120000 });
    await page.evaluate(() => {
      document.body.classList.remove('exally-locked');
      const ov = document.getElementById('loginOv');
      if (ov) { ov.classList.remove('open'); ov.style.display = 'none'; }
    });
    await page.setInputFiles('#bookFileInput', 材料);
    await page.waitForFunction(() => (window.sheets || []).some((s) => s && s.data && Object.keys(s.data).length > 0), null, { timeout: 120000 });
    await page.waitForTimeout(600);
    const 無い = await page.evaluate(() => ['saveOpenedBook', 'updateBar', 'colX', 'rowY', 'cW', 'rH', 'フォームの窓を開く', 'フォームを閉じる'].filter((n) => typeof window[n] !== 'function').concat(typeof undoStack === 'undefined' ? ['undoStack'] : []));
    if (無い.length) { console.log('  ★★測れません★★ 無い ' + 無い.join(' / ')); process.exit(8); }

    const 押す = async (r, c) => {   /* ★本物の マウスで キャンバスの マスの 真ん中を 押す★ */
      const p = await page.evaluate(([r, c]) => {
        const b = document.getElementById('grid-canvas').getBoundingClientRect();
        return { x: b.left + colX(c) + cW(c) / 2, y: b.top + rowY(r) + rH(r) / 2 };
      }, [r, c]);
      await page.mouse.click(p.x, p.y);
      await page.waitForTimeout(150);
      const s = await page.evaluate(() => [selR1, selC1]);
      if (s[0] !== r || s[1] !== c) T('押した マス ' + r + ',' + c, false, '選ばれたのは ' + s);
    };
    const 帯を押す = async () => { await page.click('#formula-input'); await page.waitForTimeout(120); };
    const 帯の字を選ぶ = () => page.evaluate(() => document.getElementById('formula-input').select());   /* Ctrl+A は 表の 全選択に 取られる */
    const 外を押す = async () => { await page.click('#cell-addr'); await page.waitForTimeout(200); };
    const 鍵 = async (k) => { await page.keyboard.press(k); await page.waitForTimeout(150); };
    const 打つ = async (s) => { await page.keyboard.type(s); await page.waitForTimeout(80); };
    const 控える = (k) => page.evaluate((k) => { window.__控 = window.__控 || {}; window.__控[k] = sheets[activeSheet].data[k]; return undoStack.length; }, k);
    const 見る = (k) => page.evaluate((k) => {
      const o = sheets[activeSheet].data[k];
      return { 同じ物: !!window.__控 && window.__控[k] === o, o: o ? { v: o.v, f: o.f, d: o.d } : null, undo: undoStack.length,
        ec: !!editingCell, 入: document.getElementById('cell-input').value, 帯: document.getElementById('formula-input').value, sel: [selR1, selC1] };
    }, k);

    // T1 A2 に 5 Enter → 編集が 閉じて A3 が 選ばれる・A14 に 1
    await 押す(1, 0); await 打つ('5'); await 鍵('Enter');
    let x = await 見る('2,0');
    T('T1 Enter の 後 編集は 閉じる', x.ec === false, JSON.stringify(x));
    T('T1 Enter で 1つ 下（A3）', x.sel[0] === 2 && x.sel[1] === 0, JSON.stringify(x.sel));
    await 押す(13, 0); await 打つ('1'); await 鍵('Enter');

    // T2 A6 で Enter（F2 と 同じ）→ '0' が 見える・もう一度 Enter → 書かない
    await 押す(5, 0); let u = await 控える('5,0'); await 鍵('Enter');
    x = await 見る('5,0');
    T('T2 Enter で 開いた 編集に 0', x.入 === '0', JSON.stringify(x));
    await 鍵('Enter'); x = await 見る('5,0');
    T('T2 触らず Enter ＝ 物も undo も 同じ・v===0', x.同じ物 && x.undo === u && x.o && x.o.v === 0, JSON.stringify(x) + ' undo前 ' + u);

    // T3 B1 の 式を F2 → 式が 見える・Enter → 式の まま
    await 押す(0, 1); u = await 控える('0,1'); await 鍵('F2');
    x = await 見る('0,1');
    T('T3 F2 で 式 =A1+1 が 見える', x.入 === '=A1+1', JSON.stringify(x));
    await 鍵('Enter'); x = await 見る('0,1');
    T('T3 触らず Enter ＝ 式が 残る（物・undo 同じ）', x.同じ物 && x.undo === u && x.o && x.o.f === '=A1+1', JSON.stringify(x) + ' undo前 ' + u);

    // T4 A7 の 帯を 押す → '0'・Enter → 書かない ／ A8 の 帯で 9 → 書く
    await 押す(6, 0); u = await 控える('6,0'); await 帯を押す();
    x = await 見る('6,0');
    T('T4 帯に 0 が 見える', x.帯 === '0', JSON.stringify(x));
    await 鍵('Enter'); x = await 見る('6,0');
    T('T4 帯を 触らず Enter ＝ 物も undo も 同じ・v===0', x.同じ物 && x.undo === u && x.o && x.o.v === 0, JSON.stringify(x) + ' undo前 ' + u);
    await 押す(7, 0); await 帯を押す(); await 帯の字を選ぶ(); await 打つ('9'); await 鍵('Enter');
    x = await 見る('7,0');
    T('T4 帯で 打った 9 は 書く', x.o && String(x.o.v) === '9', JSON.stringify(x));

    // T5 A9 F2 で 9 を 足す → '09' を 書く
    await 押す(8, 0); u = await 控える('8,0'); await 鍵('F2'); await page.keyboard.press('End'); await 打つ('9');
    x = await 見る('8,0');
    T('T5 F2 の 後ろに 足すと 09', x.入 === '09', JSON.stringify(x));
    await 鍵('Enter'); x = await 見る('8,0');
    T('T5 直した 字は 書く（物が 替わる・undo +1）', !x.同じ物 && x.undo === u + 1 && x.o && (x.o.d === '9' || String(x.o.v) === '9'), JSON.stringify(x) + ' undo前 ' + u);

    // T8 A1 の 帯を 押して フォームを 開く → 閉じる ＝ 0 が 残る
    await 押す(0, 0); u = await 控える('0,0'); await 帯を押す();
    await page.evaluate(() => { フォームの窓を開く(); }); await page.waitForTimeout(250);
    await page.evaluate(() => { フォームを閉じる(); }); await page.waitForTimeout(250);
    x = await 見る('0,0');
    T('T8 フォームを 開いて 閉じても A1 は 0（物・undo 同じ）', x.同じ物 && x.undo === u && x.o && x.o.v === 0, JSON.stringify(x) + ' undo前 ' + u);

    // T11 A11 に =A2 と 打って Esc → 帯を 押して 外へ ＝ 0 が 残る
    await 押す(10, 0); u = await 控える('10,0'); await 打つ('=A2'); await 鍵('Escape');
    await 帯を押す(); await 外を押す();
    x = await 見る('10,0');
    T('T11 Esc で 捨てた 式を 帯が 書かない（物・undo 同じ）', x.同じ物 && x.undo === u && x.o && x.o.v === 0, JSON.stringify(x) + ' undo前 ' + u);

    // T10 A12 の 帯で 0→6 外へ（書く）・6→0 外へ（書く）＝ 0 に 戻る
    await 押す(11, 0); await 帯を押す(); await 帯の字を選ぶ(); await 打つ('6'); await 外を押す();
    x = await 見る('11,0');
    T('T10 帯で 6 に して 外へ ＝ 6 を 書く', x.o && String(x.o.v) === '6', JSON.stringify(x));
    await 帯を押す(); await 帯の字を選ぶ(); await 打つ('0'); await 外を押す();   /* マスを 押し直さない＝updateBar が 控えを 入れ直さない 道（叩き直しの 止め・v4） */
    x = await 見る('11,0');
    T('T10 帯で 0 に 戻して 外へ ＝ 0 を 書く', x.o && String(x.o.v) === '0', JSON.stringify(x));

    // T9 字に \r を 持つ マス（開いた 本の 形 {v,f:''}）：帯を 押して Enter／帯を 押して 外へ ＝ 書かない
    await page.evaluate(() => { sheets[activeSheet].data['11,2'] = { v: 'c\rd', f: '', d: 'c\rd' }; });
    await 押す(11, 2); u = await 控える('11,2'); await 帯を押す(); await 鍵('Enter');
    x = await 見る('11,2');
    T('T9 \\r の 字の 帯を 触らず Enter ＝ 書かない', x.同じ物 && x.undo === u && x.o && x.o.v === 'c\rd', JSON.stringify(x) + ' undo前 ' + u);
    await 押す(11, 2); await 帯を押す(); await 外を押す();
    x = await 見る('11,2');
    T('T9 \\r の 字の 帯を 触らず 外へ ＝ 書かない', x.同じ物 && x.undo === u && x.o && x.o.v === 'c\rd', JSON.stringify(x) + ' undo前 ' + u);
    await page.evaluate(() => { delete sheets[activeSheet].data['11,2']; render(); });   /* 足した マスは ファイルに 無い＝消して から 保存（残すと 保存が 止める） */

    // T6 C5 に 7 Tab → 1つ 右（D5）・Shift+Tab は 今のまま 動かない
    await 押す(4, 2); await 打つ('7'); await 鍵('Tab');
    x = await 見る('4,2');
    T('T6 Tab で 1つ 右', x.sel[0] === 4 && x.sel[1] === 3, JSON.stringify(x.sel));
    await 押す(5, 2); await 打つ('7'); await 鍵('Shift+Tab');
    x = await 見る('5,2');
    T('T6 Shift+Tab は 今のまま（C6）', x.sel[0] === 5 && x.sel[1] === 2, JSON.stringify(x.sel));

    // T7 古い 始め が 残らない：A10 F2 Esc → C10 に 0 を 打つ ＝ 書く ／ B1 F2 Esc → C11 に =A1+1 ＝ 書く
    await 押す(9, 0); await 鍵('F2'); await 鍵('Escape');
    await 押す(9, 2); await 打つ('0'); await 鍵('Enter');
    x = await 見る('9,2');
    T('T7 F2 Esc の 後に 打った 0 は 書く', x.o && x.o.v === '0', JSON.stringify(x));
    await 押す(0, 1); await 鍵('F2'); await 鍵('Escape');
    await 押す(10, 2); await 打つ('=A1+1'); await 鍵('Enter');
    x = await 見る('10,2');
    T('T7 F2 Esc の 後に 打った 式は 書く', x.o && x.o.f === '=A1+1', JSON.stringify(x));

    // 書き出して 読み直す
    const 落とし物 = page.waitForEvent('download', { timeout: 120000 }).catch(() => null);
    await page.evaluate(() => { window.saveOpenedBook(); });
    await page.waitForTimeout(1200);
    const 窓 = await page.evaluate(() => { const go = document.getElementById('diffGo'); return !!(go && go.offsetWidth > 0); });
    if (窓) await page.click('#diffGo');
    const dl = await 落とし物;
    const 保存の帯 = await page.evaluate(() => { const t = document.getElementById('toast'); return t ? String(t.textContent || '').trim() : ''; });
    T('書き出せる', !!dl, '帯 ' + 保存の帯.slice(0, 200) + ' 窓 ' + 窓);
    if (dl) {
      const 出た = path.join(落とし先, '出.xlsx');
      await dl.saveAs(出た);
      const ws = XLSX.read(fs.readFileSync(出た), { type: 'buffer', cellNF: true }).Sheets['Sheet1'];
      const 数 = (a, v) => T('保存 ' + a + ' ＝ 数 ' + v, !!ws[a] && ws[a].t === 'n' && ws[a].v === v, JSON.stringify(ws[a]));
      数('A1', 0); 数('A2', 5); 数('A3', 0); 数('A6', 0); 数('A7', 0); 数('A8', 9); 数('A9', 9); 数('A11', 0); 数('A14', 1); 数('C10', 0);
      T('保存 B1 ＝ 式 A1+1', !!ws.B1 && ws.B1.f === 'A1+1', JSON.stringify(ws.B1));
    }
  } finally {
    await page.close().catch(() => {});
    配信.閉じる();
  }
  return { pass, fail };
}

const wk = await borrow('kieru-hensyu', 'webkit');
const browser = await launch('kieru-hensyu', wk, {}, 'webkit');
let 終 = 0;
try {
  const 元 = fs.readFileSync(本の道, 'utf8');
  if (!自己) {
    console.log('[kieru-hensyu] ★開いた 本の マスを F2・帯で 触っても 0・値・式が 消えないか★' + (bi > 0 ? '（--book ' + 本の道 + '）' : ''));
    const { pass, fail } = await 走らせる(browser, 元, '');
    console.log('\nkieru-hensyu: ' + pass + ' ok / ' + fail + ' NG');
    終 = fail ? 1 : 0;
  } else {
    console.log('[kieru-hensyu --self-test] ★1か所ずつ 壊して どれも 赤か★（' + 壊す.length + '本）');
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
    console.log('\nkieru-hensyu --self-test: ' + (素通し ? '★素通し ' + 素通し + '本★' : '全部 赤（正しい）'));
    終 = 素通し ? 1 : 0;
  }
} finally {
  await browser.close().catch(() => {});
}
process.exit(終);
