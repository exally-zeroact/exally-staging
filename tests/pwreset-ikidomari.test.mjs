/* pwreset-ikidomari.test.mjs — ★パスワード再設定のリンクで 行き止まりに ならないか★（2026-12-07）
 *
 *  なぜ（テスト版で 本物の 再設定リンクを 開いて 測った・12-07）
 *    A. 普通のリンク＝supabase-js が URL から 先に セッションを 作る → 起動の getSession が「入っている」→ afterLogin → hide()
 *       ＝再設定の 欄は 作られているのに 窓が 隠れたまま（入ってしまい 新しいパスワードを 決められない）
 *    B. 期限切れ・使用済みの リンク＝セッション 無し・URL に ?pwreset=1 が 残る → 再設定の 欄が 出たまま
 *       決めても 通らず 戻る釦も 無い・読み直しても 同じ（二度と ログインの 画面に 戻れない）
 *  ⇒ js/auth.js だけで 直す（共通部品 js/exally-login.js は 変えない）。
 *    ★他の タブを 奪わない★＝PASSWORD_RECOVERY の 合図で 窓を 開けない（auth-js が 全タブへ 流す）。
 *
 *  使い方: node tests/pwreset-ikidomari.test.mjs [--self-test]
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(__dirname, '..');

/* ★守り★＝この字を 抜くと 赤に なる事を --self-test で 数える（空振りの 試験に しない） */
const 守り = {
  '印で 起こす': ['    if (再設定の印) { 再設定で起こす(s); return; }\n', ''],
  '印だけ＝印を 消す': ['      印を消す(false);\n      mountLogin(sb);', '      mountLogin(sb);'],
  '期限切れの 掃除': ['      印を消す(false);\n    }\n  })();', '    }\n  })();'],
  '鍵の 予約': ['    if (!document.body) {\n      鍵の予約 = true;', '    if (false) {\n      鍵の予約 = true;'],
  '切れたら 読み直す': ['    if (再設定の窓) { 再設定の窓 = false; 印を消す(false); global.Auth.読み直す(); return; }\n', ''],
  '印を 戻す': ['印を消す(true);   /* # の', 'void 0;   /* # の'],
  /* 本番だけ（穴11 の 今の人 が 在る）＝再設定の 窓の 間に 別の人へ 替わったら 読み直す */
  '再設定で 違う人': ['if (人の印(s.user) !== 再設定の人) { 再設定の窓 = false; 印を消す(false); 読み直す(); }', 'void 0;'],
  /* auth.js の「遅れて 作った 時の 訳の 字（出す字）」は ここに 置かない＝jsdom は 読み込みを 一気に 終える ので
     「body が 出来る 前に getSession が 返る」順を 作れない（抜いても 赤に ならない 守りを 数に 入れない） */
};
if (process.argv.includes('--self-test')) {
  const { spawnSync } = await import('node:child_process');
  let 抜けない = 0;
  for (const 名 of Object.keys(守り)) {
    const r = spawnSync(process.execPath, [fileURLToPath(import.meta.url), '--self-test=' + 名], { encoding: 'utf8' });
    const 赤 = (r.stdout.match(/^\s+NG /mg) || []).length;
    console.log((r.status === 1 && 赤 > 0 ? '  ok   ' : '  NG   ') + '守り「' + 名 + '」を 抜く→赤 ' + 赤 + (r.status === 2 ? '（抜く字が 見つからない）' : ''));
    if (!(r.status === 1 && 赤 > 0)) 抜けない++;
  }
  console.log(抜けない ? '\n★守りを 抜いても 赤に ならない 物が ' + 抜けない + '本＝試験が 空振り★' : '\n守り ' + Object.keys(守り).length + '本 全部 赤');
  process.exit(抜けない ? 1 : 0);
}
const 抜く名 = (process.argv.find((a) => a.startsWith('--self-test=')) || '').slice('--self-test='.length);
let authSrc = fs.readFileSync(path.join(ROOT, 'js/auth.js'), 'utf8');
if (抜く名) {
  const [元, 代わり] = 守り[抜く名] || [];
  if (!元 || !authSrc.includes(元)) { console.log('★抜く字が 見つからない: ' + 抜く名); process.exit(2); }
  authSrc = authSrc.replace(元, 代わり);
}
const loginSrc = fs.readFileSync(path.join(ROOT, 'js/exally-login.js'), 'utf8');

let JSDOM;
try { ({ JSDOM } = await import('jsdom')); }
catch { console.log('★jsdomが入っていません（SKIPを緑と呼ばない）。npm ci してください。'); process.exit(1); }

let pass = 0, fail = 0;
const T = async (n, fn) => { try { await fn(); pass++; console.log('  ok   ' + n); } catch (e) { fail++; console.log('  NG   ' + n + '\n       ' + (e && e.message)); } };
const ok = (c, m) => { if (!c) throw new Error(m || 'expected truthy'); };
const eq = (a, b, m) => { if (a !== b) throw new Error((m ? m + ': ' : '') + '期待=' + JSON.stringify(b) + ' 実際=' + JSON.stringify(a)); };
const 待つ = (ms = 40) => new Promise((r) => setTimeout(r, ms));

/* ★作り物の 倉庫★ 入っている人は session で 決める。合図は 見張りへ 流せる（他の タブから 流れて来るのと 同じ形） */
function 作る(w, session, 遅らせる, 消す) {
  const 見張り = [];
  const sb = {
    auth: {
      getSession: () => new Promise((r) => setTimeout(() => r({ data: { session } }), 遅らせる || 0)),
      onAuthStateChange: (cb) => { 見張り.push(cb); return { data: { subscription: { unsubscribe() {} } } }; },
      updateUser: () => Promise.resolve({ data: { user: (session && session.user) || null }, error: session ? null : { message: 'Auth session missing!' } }),
      signInWithPassword: () => Promise.resolve({ data: null, error: { message: 'no' } }),
      signUp: () => Promise.resolve({ data: null, error: { message: 'no' } }),
      signOut: () => Promise.resolve({ error: null }),
      resetPasswordForEmail: () => Promise.resolve({ error: null }),
    },
  };
  w.SUPA = { url: 'https://x.supabase.co', key: 'k' };
  /* 消す＝本物の auth-js と 同じく 作る 中で # を 消す（URL を 写す 順の 守り） */
  w.supabase = { createClient: () => { if (消す) w.history.replaceState(null, '', w.location.pathname + w.location.search); return sb; } };
  w.__合図 = (名, s) => 見張り.forEach((cb) => cb(名, s));
}

/* ★2つの 起き方★ body が 在る 時に 読む（すぐ mount）／<head> で 読む（body を 待って mount＝本物の book.html の 形） */
async function 開く(url, session, { 頭で = false, 遅らせる = 0, 消す = false, 見る = null } = {}) {
  const 札 = '<script>' + loginSrc.replace(/<\/script/gi, '<\\/script') + '</script><script>' + authSrc.replace(/<\/script/gi, '<\\/script') + '</script>';
  const html = 頭で ? '<!doctype html><html><head>' + 札 + '</head><body><div id="app">中身</div></body></html>'
    : '<!doctype html><html><head></head><body><div id="app">中身</div>' + 札 + '</body></html>';
  const dom = new JSDOM(html, {
    url, runScripts: 'dangerously', pretendToBeVisual: true,
    beforeParse(w) {
      作る(w, session, 遅らせる, 消す); w.fetch = () => Promise.reject(new Error('no net'));
      w.__読み直した = 0; w.Auth = { 読み直す: () => { w.__読み直した++; } };
      if (見る) w.document.addEventListener('DOMContentLoaded', () => setTimeout(() => 見る(w), 0));
    },
  });
  await 待つ(遅らせる + 40);
  const doc = dom.window.document;
  return {
    w: dom.window, doc,
    窓: () => { const o = doc.getElementById('loginOv'); return !!(o && o.classList.contains('open')); },
    鍵: () => doc.body.classList.contains('exally-locked'),
    再設定: () => !!doc.getElementById('loginReset'),
    ログイン欄: () => !!doc.getElementById('btnLogin'),
    字: () => ((doc.getElementById('loginErr') || {}).textContent || ''),
    URL: () => dom.window.location.href,
  };
}
const 人 = { user: { id: 'uid-a', email: 'a@example.com' } };
const 本 = 'https://exally.example/hub.html';
const 期限切れ = '#error=access_denied&error_code=otp_expired&error_description=Email+link+is+invalid+or+has+expired';

console.log('');
console.log('[pwreset-ikidomari] ★再設定の リンクで 行き止まりに ならないか★');

for (const 頭で of [false, true]) {
  const 名 = 頭で ? '（<head> で 読む）' : '（body で 読む）';

  await T('A ★普通の リンク＝入っていても 再設定の 窓を 出す★' + 名, async () => {
    const p = await 開く(本 + '?pwreset=1#access_token=t&refresh_token=r&type=recovery', 人, { 頭で });
    ok(p.再設定(), '再設定の 欄が 無い');
    ok(p.窓(), '★窓が 隠れている＝入ってしまい パスワードを 決められない★');
    ok(p.鍵(), '★鍵が 外れている＝中身が 見えている★');
    p.doc.getElementById('loginNew').value = 'atarashii-1';
    p.doc.getElementById('btnSetPass').click();
    await 待つ();
    ok(!p.窓() && !p.鍵(), '決めた後に 中へ 入れない');
    ok(!/pwreset=1/.test(p.URL()), '決めた後も URL に 目印が 残る（読み直すと また 出る）');
  });

  await T('A2 ★目印が 無くても type=recovery だけで 窓を 出す★' + 名, async () => {
    const p = await 開く(本 + '#access_token=t&refresh_token=r&type=recovery', 人, { 頭で });
    ok(p.窓() && p.鍵() && p.再設定(), '★type=recovery だけの 時に 入ってしまう★');
  });

  await T('B ★期限切れ・入っていない＝ログインの 欄＋訳の 字・URL を 掃除★' + 名, async () => {
    const p = await 開く(本 + '?pwreset=1' + 期限切れ, null, { 頭で });
    ok(p.窓(), '窓が 出ていない');
    ok(p.ログイン欄(), '★ログインの 欄が 無い＝戻れない★');
    ok(!p.再設定(), '★再設定の 欄が 出たまま（セッションが 無いので 決められない）★');
    ok(/使えません/.test(p.字()) && /パスワードを忘れた/.test(p.字()), '訳の 字が 出ていない: ' + JSON.stringify(p.字()));
    ok(!/pwreset=1|error/.test(p.URL()), '★URL が 掃除されていない（読み直すと また 行き止まり）★ ' + p.URL());
  });

  await T('B2 ★期限切れ・この端末で 入っている＝邪魔しない（普通に 入る）★' + 名, async () => {
    const p = await 開く(本 + '?pwreset=1' + 期限切れ, 人, { 頭で });
    ok(!p.窓() && !p.鍵(), '★入っている人が 締め出された★');
    ok(!/pwreset=1|error/.test(p.URL()), 'URL が 掃除されていない');
  });

  await T('E ★印だけ（履歴・# が 落ちた）・入っていない＝ログインの 欄＋訳の 字・URL を 掃除★' + 名, async () => {
    const p = await 開く(本 + '?pwreset=1&x=1', null, { 頭で });
    ok(p.窓() && p.ログイン欄() && !p.再設定(), '★再設定の 欄が 出たまま＝決められない★');
    ok(/パスワードを忘れた/.test(p.字()), '訳の 字が 無い: ' + JSON.stringify(p.字()));
    eq(p.URL(), 本 + '?x=1', '印だけ 消す（他の 引数は 残す）');
  });

  await T('F ★再設定の 窓の 間に 別の タブで ログアウト＝印を 消して 読み直す★' + 名, async () => {
    const p = await 開く(本 + '?pwreset=1#access_token=t&type=recovery', 人, { 頭で });
    ok(p.窓() && p.再設定(), '前提: 再設定の 窓');
    p.w.__合図('SIGNED_OUT', null);
    await 待つ();
    eq(p.w.__読み直した, 1, '★決められない 窓に 置き去り★');
    ok(!/pwreset=1/.test(p.URL()), '印が 残る（読み直すと また 再設定の 窓）');
  });

  await T('H ★auth-js が # を 消しても type=recovery の リンクで 再設定の 窓（URL を 先に 写す）★' + 名, async () => {
    const p = await 開く(本 + '#access_token=t&type=recovery', 人, { 頭で, 消す: true });
    ok(p.窓() && p.鍵() && p.再設定(), '★# が 消えた 後に 見て 入ってしまう★');
  });

  await T('C ★普通に 開く（目印 無し・入っている）＝今まで 通り 入る★' + 名, async () => {
    const p = await 開く(本 + '?sheet=2#a1', 人, { 頭で });
    ok(!p.窓() && !p.鍵(), '★普通に 開いたのに 窓が 出た★');
    eq(p.URL(), 本 + '?sheet=2#a1', '★普通の URL を 書き換えた★');
  });

  await T('C2 ★普通に 開く（入っていない）＝ログインの 欄・字 無し★' + 名, async () => {
    const p = await 開く(本, null, { 頭で });
    ok(p.窓() && p.ログイン欄() && !p.再設定(), 'ログインの 欄が 出ない');
    eq(p.字(), '', '要らない 字が 出た');
  });

  await T('D ★他の タブの 合図（PASSWORD_RECOVERY）で この タブを 奪わない★' + 名, async () => {
    const p = await 開く(本, 人, { 頭で });
    ok(!p.窓(), '前提: 入っている');
    p.w.__合図('PASSWORD_RECOVERY', 人);
    await 待つ();
    ok(!p.窓() && !p.鍵(), '★他の タブの リンクで この タブに 窓が 出た（打っていた 仕事が 止まる）★');
  });

  /* ★本番だけ（穴11＝今の人）と 重なる 所★ */
  const 人B = { user: { id: 'uid-b', email: 'b@example.com' } };
  await T('I ★再設定の 窓の 間に 別の タブで 別の人が 入った＝その人の パスワードを 決めさせず 鍵の まま 読み直す★' + 名, async () => {
    const p = await 開く(本 + '?pwreset=1#access_token=t&type=recovery', 人, { 頭で });
    ok(p.窓() && p.再設定(), '前提: 再設定の 窓');
    p.w.__合図('SIGNED_IN', 人B);
    await 待つ();
    eq(p.w.__読み直した, 1, '★別の人の パスワードを 決める 窓が 残った★');
    ok(p.鍵(), '★読み直す 間に 鍵が 外れた★');
    ok(!/pwreset=1/.test(p.URL()), '印が 残る（読み直すと また 再設定の 窓）');
  });

  await T('I2 ★再設定の 窓の 間に 同じ人の 合図（USER_UPDATED・TOKEN_REFRESHED）＝窓は そのまま★' + 名, async () => {
    const p = await 開く(本 + '?pwreset=1#access_token=t&type=recovery', 人, { 頭で });
    p.w.__合図('TOKEN_REFRESHED', 人);
    p.w.__合図('USER_UPDATED', 人);
    await 待つ();
    eq(p.w.__読み直した, 0, '★同じ人なのに 読み直した（決める 前に 窓が 消える）★');
    ok(p.窓() && p.再設定() && p.鍵(), '★同じ人の 合図で 窓が 消えた★');
  });

  await T('J ★決めた 後は 今の人＝その後に 別の人へ 替わったら 読み直す（穴11 の まま）★' + 名, async () => {
    const p = await 開く(本 + '?pwreset=1#access_token=t&type=recovery', 人, { 頭で });
    p.doc.getElementById('loginNew').value = 'atarashii-1';
    p.doc.getElementById('btnSetPass').click();
    await 待つ();
    ok(!p.窓() && !p.鍵(), '前提: 決めて 入った');
    p.w.__合図('USER_UPDATED', 人);
    await 待つ();
    eq(p.w.__読み直した, 0, '同じ人で 読み直した');
    p.w.__合図('SIGNED_IN', 人B);
    await 待つ();
    eq(p.w.__読み直した, 1, '★決めた 後に 今の人が 無く 前の人の 板が 別の人に 見えた★');
    ok(p.鍵(), '読み直す 間に 鍵が 外れた');
  });
}

await T('G ★<head> で 読む 画面＋印＋getSession が 遅い＝その 間も 鍵★', async () => {
  let 間の鍵 = null;
  const p = await 開く(本 + '?pwreset=1#access_token=t&type=recovery', 人, { 頭で: true, 遅らせる: 300, 見る: (w) => { 間の鍵 = w.document.body.classList.contains('exally-locked'); } });
  eq(間の鍵, true, '★getSession を 待つ 間 表が 丸見え★');
  ok(p.窓() && p.再設定(), '答えの 後に 再設定の 窓');
});

console.log('');
console.log(fail ? '★赤 ' + fail + ' 件★（緑 ' + pass + '）' : '全部 緑 ' + pass + ' 件');
process.exit(fail ? 1 : 0);
