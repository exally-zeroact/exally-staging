/* pwreset-ikidomari.test.mjs — ★パスワード再設定のリンクで 行き止まりに ならないか★（2026-12-07）
 *
 *  なぜ（テスト版で 本物の 再設定リンクを 開いて 測った・12-07）
 *    A. 普通のリンク＝supabase-js が URL から 先に セッションを 作る → 起動の getSession が「入っている」→ afterLogin → hide()
 *       ＝再設定の 欄は 作られているのに 窓が 隠れたまま（入ってしまい 新しいパスワードを 決められない）
 *    B. 期限切れ・使用済みの リンク＝セッション 無し・URL に ?pwreset=1 が 残る → 再設定の 欄が 出たまま
 *       決めても 通らず 戻る釦も 無い・読み直しても 同じ（二度と ログインの 画面に 戻れない）
 *  ★2026-12-25 PWRESET-HITO★ 12-07 の 直しは「今 入っている 人」の 券で 送っていた＝札の 間に 別の タブで B が 入ると
 *    ★B の パスワードが 変わる★（コードで 見つけた）。⇒ リンクの 券を createClient より 前に 控え、その 券だけで 直に 送る。
 *    誰も ログインさせない・今 入っている 人に 触らない。ここは ★誰の 券で 送ったか★を 偽の 倉庫の 受け口で 数える。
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
  '券を 控える': ['券を置く(h.access_token); 印を消す(); return;', 'return;'],
  '券の リンクの URL を 掃除': ['券を置く(h.access_token); 印を消す(); return;', '券を置く(h.access_token); return;'],
  '期限切れの 掃除': ['預かる字 = 印 ? 再設定の使えない字 : 使えない字; 印を消す(); return;', '預かる字 = 印 ? 再設定の使えない字 : 使えない字; return;'],
  '期限切れで 古い 券を 捨てる': ["if (だめ) { 券を置く('');", 'if (だめ) {'],
  '印だけの 訳の 字': ['if (!券) 預かる字 = 再設定の使えない字;', ''],
  '読み直しで 続く': ["try { 券 = sessionStorage.getItem(券の置き場) || ''; }", 'try { }'],
  '札の 間は 入れない': ['    if (札のタブ) return;   /* ★札の 間は', '    /* ★札の 間は'],
  '札の タブに 入る 時は 読み直す': ['if (札のタブ) { 読み直す(); return; } afterLogin', 'afterLogin'],
  'やめたら 券を 捨てる': ["quit: function () { 券を置く('');", 'quit: function () {'],
  '終わったら 券を 捨てる': ["end: function () { 券を置く(''); },", 'end: function () { },'],
  '鍵の 予約': ['    if (!document.body) {\n      鍵の予約 = true;', '    if (false) {\n      鍵の予約 = true;'],
  '切れたら 前の 起動は 鍵を 外さない': ['        if (始めの回 !== 切れた回) return;', '       '],
  /* 部品（js/exally-login.js） */
  'リンクの 券で 送る': ['"Bearer " + o.link.token', '"Bearer " + window.__今の券', 'login'],
  '送る 間の Enter を 止める': ['if ($("btnSetPass").disabled) return;', '', 'login'],
  '401・403 は 切れた': ['if (r.status === 401 || r.status === 403) return "dead";', '', 'login'],
  '429・5xx は つながらない': ['if (r.status === 429 || r.status >= 500) return friendly("Failed to fetch");', '', 'login'],
  '同じ 字は 決まった': ['if (r.status === 422 && j.error_code === "same_password") return "ok";', '', 'login'],
  '30秒で 諦める': ['stop.abort(); }, 30000)', '}, 30000)', 'login'],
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
let loginSrc = fs.readFileSync(path.join(ROOT, 'js/exally-login.js'), 'utf8');
if (抜く名) {
  const [元, 代わり, 部品] = 守り[抜く名] || [];
  if (!元 || !(部品 ? loginSrc : authSrc).includes(元)) { console.log('★抜く字が 見つからない: ' + 抜く名); process.exit(2); }
  if (部品) loginSrc = loginSrc.replace(元, () => 代わり); else authSrc = authSrc.replace(元, () => 代わり);
}

let JSDOM, VirtualConsole;
try { ({ JSDOM, VirtualConsole } = await import('jsdom')); }
catch { console.log('★jsdomが入っていません（SKIPを緑と呼ばない）。npm ci してください。'); process.exit(1); }

let pass = 0, fail = 0;
const T = async (n, fn) => { try { await fn(); pass++; console.log('  ok   ' + n); } catch (e) { fail++; console.log('  NG   ' + n + '\n       ' + (e && e.message)); } };
const ok = (c, m) => { if (!c) throw new Error(m || 'expected truthy'); };
const eq = (a, b, m) => { if (a !== b) throw new Error((m ? m + ': ' : '') + '期待=' + JSON.stringify(b) + ' 実際=' + JSON.stringify(a)); };
const 待つ = (ms = 40) => new Promise((r) => setTimeout(r, ms));

/* ★作り物の 倉庫★ 入っている人は w.__今 で 決める。合図は 見張りへ 流せる（他の タブから 流れて来るのと 同じ形）
   ★本物の auth-js と 同じく、作る 時に # に 券が 残っていれば その人で 入り # を 消す★＝先に 控えて 外したかが 分かる。
   updateUser は「今 入っている 人の 券」で 送る（本物と 同じ）＝戻ったら 送った 券で 赤に なる */
const 券を作る = (人) => ['{"alg":"HS256"}', JSON.stringify({ sub: 人.user.id, email: 人.user.email }), 'sig'].map((x) => Buffer.from(x).toString('base64url')).join('.');
function 作る(w, session, 遅らせる, 返事) {
  const 見張り = [];
  w.__今 = session; w.__送った = []; w.__今の券 = session ? 券を作る(session) : 'dare-mo-inai';
  const 送る = (券, body) => { w.__送った.push({ 券, 字: body.password }); return 返事.length ? 返事.shift() : [200]; };
  const sb = {
    auth: {
      getSession: () => new Promise((r) => setTimeout(() => r({ data: { session: w.__今 } }), 遅らせる || 0)),
      onAuthStateChange: (cb) => { 見張り.push(cb); return { data: { subscription: { unsubscribe() {} } } }; },
      updateUser: (o) => { 送る(w.__今の券, o); return Promise.resolve({ data: { user: w.__今 && w.__今.user }, error: null }); },
      signInWithPassword: ({ email }) => { const u = email === 人.user.email ? 人 : 人B; w.__合図('SIGNED_IN', u); return Promise.resolve({ data: { user: u.user }, error: null }); },
      signUp: () => Promise.resolve({ data: null, error: { message: 'no' } }),
      signOut: () => Promise.resolve({ error: null }),
      resetPasswordForEmail: () => Promise.resolve({ error: null }),
    },
  };
  w.SUPA = { url: 'https://x.supabase.co', key: 'k' };
  w.supabase = { createClient: () => {
    if (/access_token=/.test(w.location.hash)) { w.__今 = 人; w.__今の券 = 'URL-kara-haitta'; w.history.replaceState(null, '', w.location.pathname + w.location.search); }
    return sb;
  } };
  w.__合図 = (名, s) => { w.__今 = s; w.__今の券 = s ? 券を作る(s) : 'dare-mo-inai'; 見張り.forEach((cb) => cb(名, s)); };
  w.fetch = (url, o) => {
    if (!/\/auth\/v1\/user$/.test(url)) return Promise.reject(new Error('no net'));
    const 答え = 送る(String(o.headers.Authorization).replace('Bearer ', ''), JSON.parse(o.body));
    const [番, 名] = 答え;
    if (番 === '返らない') return new Promise((_, ng) => o.signal.addEventListener('abort', () => ng(new Error('abort'))));
    if (!番) return Promise.reject(new TypeError('Failed to fetch'));
    return new Promise((r) => setTimeout(() => r({ ok: 番 === 200, status: 番, json: () => Promise.resolve({ error_code: 名, msg: 名 === 'weak_password' ? 'Password should be at least 6 characters.' : 'x' }) }), 20));
  };
}

/* ★2つの 起き方★ body が 在る 時に 読む（すぐ mount）／<head> で 読む（body を 待って mount＝本物の book.html の 形） */
async function 開く(url, session, { 頭で = false, 遅らせる = 0, 見る = null, 返事 = [], 前の券 = '', 部品なし = false, ハブ = null } = {}) {
  const 札 = (部品なし ? '' : '<script>' + loginSrc.replace(/<\/script/gi, '<\\/script') + '</script>') + '<script>' + authSrc.replace(/<\/script/gi, '<\\/script') + '</script>';
  const html = 頭で ? '<!doctype html><html><head>' + 札 + '</head><body><div id="app">中身</div></body></html>'
    : '<!doctype html><html><head></head><body><div id="app">中身</div>' + 札 + '</body></html>';
  const dom = new JSDOM(html, {
    url, runScripts: 'dangerously', pretendToBeVisual: true,
    ...(部品なし ? { virtualConsole: new VirtualConsole() } : {}),
    beforeParse(w) {
      作る(w, session, 遅らせる, 返事);
      if (ハブ) w.Hub = ハブ(w);
      if (前の券) w.sessionStorage.setItem('exally-pwreset-ken', 前の券);
      w.__読み直した = 0; w.Auth = { 読み直す: () => { w.__読み直した++; } };
      /* 30秒の 諦めだけ すぐ 鳴らす */
      const 元 = w.setTimeout.bind(w); w.setTimeout = (f, ms, ...a) => 元(f, ms === 30000 ? 60 : ms, ...a);
      if (見る) w.document.addEventListener('DOMContentLoaded', () => 元(() => 見る(w), 0));
    },
  });
  await 待つ(遅らせる + 40);
  const doc = dom.window.document, $ = (id) => doc.getElementById(id);
  return {
    w: dom.window, doc,
    窓: () => !!($('loginOv') && $('loginOv').classList.contains('open')),
    鍵: () => doc.body.classList.contains('exally-locked'),
    再設定: () => !!$('loginReset'),
    ログイン欄: () => !!$('btnLogin'),
    字: () => ((($('loginErr') || $('loginResetErr')) || {}).textContent || ''),
    URL: () => dom.window.location.href,
    控え: () => dom.window.sessionStorage.getItem('exally-pwreset-ken') || '',
    決める: async (字 = 'atarashii-1') => { $('loginNew').value = 字; $('btnSetPass').click(); await 待つ(120); },
    入る: async (メール) => { $('loginEmail').value = メール; $('loginPass').value = 'atarashii-1'; $('btnLogin').click(); await 待つ(); },
  };
}
const 人 = { user: { id: 'uid-a', email: 'a@example.com' } };
const 人B = { user: { id: 'uid-b', email: 'b@example.com' } };
const Aの券 = 券を作る(人);
const リンク = '#access_token=' + Aの券 + '&refresh_token=r&type=recovery';
const 本 = 'https://exally.example/hub.html';
const 期限切れ = '#error=access_denied&error_code=otp_expired&error_description=Email+link+is+invalid+or+has+expired';

console.log('');
console.log('[pwreset-ikidomari] ★再設定の リンクで 行き止まりに ならないか★');

for (const 頭で of [false, true]) {
  const 名 = 頭で ? '（<head> で 読む）' : '（body で 読む）';
  /* 札を 開いて「A の 券で 1回だけ 送った」までを 見る 共通の 形 */
  const Aだけ = (p, 字 = 'atarashii-1') => {
    eq(p.w.__送った.length, 1, '送った 回数');
    eq(p.w.__送った[0].券, Aの券, '★リンクの 人（A）で ない 券で 送った★');
    eq(p.w.__送った[0].字, 字, '送った 字');
  };

  for (const [誰, 今] of [['誰も 入っていない', null], ['★別の 人 B が 入っている★', 人B], ['同じ 人が 入っている', 人]]) {
    await T('A ★リンク＝札・メール・URL を 掃除／リンクの 券で 送る／今 入っている 人に 触らない★ ' + 誰 + 名, async () => {
      const p = await 開く(本 + '?pwreset=1&x=1' + リンク, 今, { 頭で });
      ok(p.窓() && p.鍵() && p.再設定(), '★札が 出ていない★');
      ok(p.doc.getElementById('loginReset').textContent.includes('a@example.com'), '誰の パスワードかが 出ていない');
      eq(p.URL(), 本 + '?x=1', '★券か 印が URL に 残る★');
      eq(p.w.__今, 今, '★リンクで 入っている 人が 替わった★');
      await p.決める();
      Aだけ(p);
      eq(p.w.__今, 今, '★決めたら 入っている 人が 替わった★');
      ok(p.窓() && p.鍵() && p.ログイン欄() && !p.再設定(), 'ログインの 欄に 戻らない');
      ok(/パスワードを決めました/.test(p.字()), '決まったと 言わない: ' + p.字());
      eq(p.doc.getElementById('loginEmail').value, 'a@example.com', 'メールが 入っていない');
      eq(p.控え(), '', '★決めた 後も 券が 残る（読み直すと また 札）★');
      eq(p.w.__読み直した, 0, '勝手に 読み直した');
      await p.入る('a@example.com');
      eq(p.w.__読み直した, 1, '★札の タブに 読み直さず 入った（札の 裏で 読んだ 別の 人の 物と 混ざる）★');
      ok(p.鍵(), '読み直す 間に 鍵が 外れた');
    });
  }

  await T('A2 目印が 無くても type=recovery だけで 札' + 名, async () => {
    const p = await 開く(本 + リンク, 人, { 頭で });
    ok(p.窓() && p.鍵() && p.再設定(), '★type=recovery だけの 時に 札が 出ない★');
  });

  await T('I ★未ログインの タブに 札→別の タブで B が 入る→押す＝変わるのは A だけ★' + 名, async () => {
    const p = await 開く(本 + '?pwreset=1' + リンク, null, { 頭で });
    p.w.__合図('SIGNED_IN', 人B); await 待つ();
    ok(p.窓() && p.鍵() && p.再設定(), '札が 消えた');
    await p.決める();
    Aだけ(p);
    eq(p.w.__今, 人B, 'B が 追い出された');
  });

  await T('D ★他の タブの 合図（PASSWORD_RECOVERY）で 札を 出さない（入っている・入っていない）★' + 名, async () => {
    const p = await 開く(本, 人, { 頭で });
    p.w.__合図('PASSWORD_RECOVERY', 人); await 待つ();
    ok(!p.窓() && !p.鍵(), '★打っていた 仕事が 止まる★');
    const q = await 開く(本, null, { 頭で });
    q.w.__合図('PASSWORD_RECOVERY', 人); await 待つ();
    ok(!q.再設定() && q.ログイン欄(), '★入っていない タブに 札が 残る（後から 入った 人の パスワードが 変わる）★');
  });

  await T('F 札の 間に 別の タブで ログアウト＝札は そのまま・A の 券で 決められる' + 名, async () => {
    const p = await 開く(本 + '?pwreset=1' + リンク, 人B, { 頭で });
    p.w.__合図('SIGNED_OUT', null); await 待つ();
    ok(p.窓() && p.再設定(), '札が 消えた');
    await p.決める();
    Aだけ(p);
  });

  await T('B ★期限切れ・入っていない＝ログインの 欄＋訳の 字・URL を 掃除・前の 券も 捨てる★' + 名, async () => {
    const p = await 開く(本 + '?pwreset=1' + 期限切れ, null, { 頭で, 前の券: Aの券 });
    ok(p.窓() && p.ログイン欄() && !p.再設定(), '★ログインの 欄が 無い＝戻れない★');
    ok(/使えません/.test(p.字()) && /パスワードを忘れた/.test(p.字()), '訳の 字が 出ていない: ' + JSON.stringify(p.字()));
    eq(p.URL(), 本, '★URL が 掃除されていない★');
    eq(p.控え(), '', '★前の 券が 残る★');
  });

  await T('B2 ★期限切れ・この端末で 入っている＝邪魔しない（普通に 入る）★' + 名, async () => {
    const p = await 開く(本 + '?pwreset=1' + 期限切れ, 人, { 頭で });
    ok(!p.窓() && !p.鍵(), '★入っている人が 締め出された★');
    eq(p.URL(), 本, 'URL が 掃除されていない');
  });

  await T('E ★印だけ（履歴・# が 落ちた）＝入っていない 人は ログインの 欄＋訳・入っている 人は 塞がない★' + 名, async () => {
    const p = await 開く(本 + '?pwreset=1&x=1', null, { 頭で });
    ok(p.窓() && p.ログイン欄() && !p.再設定(), '★札が 出た＝決められない★');
    ok(/パスワードを忘れた/.test(p.字()), '訳の 字が 無い: ' + JSON.stringify(p.字()));
    eq(p.URL(), 本 + '?x=1', '印だけ 消す（他の 引数は 残す）');
    const q = await 開く(本 + '?pwreset=1', 人B, { 頭で });
    ok(!q.窓() && !q.鍵() && !q.再設定(), '★印だけで 入っている 人が 塞がれた★');
  });

  await T('K 読み直し＝札が 続く（URL は きれいな まま）／［やめる］＝券を 捨てて 読み直す・送らない' + 名, async () => {
    const p = await 開く(本 + '?pwreset=1' + リンク, 人B, { 頭で });
    eq(p.控え(), Aの券, '券を 控えていない');
    const q = await 開く(本, 人B, { 頭で, 前の券: p.控え() });
    ok(q.窓() && q.鍵() && q.再設定(), '★読み直したら 札が 消えた★');
    q.doc.getElementById('btnQuitReset').click(); await 待つ();
    eq(q.控え(), '', '★やめても 券が 残る＝読み直しても 札から 出られない★');
    eq(q.w.__読み直した, 1, '読み直さない');
    eq(q.w.__送った.length, 0, 'やめたのに 送った');
    eq(q.w.__今, 人B, 'B が 追い出された');
  });

  for (const [何, 答え, 札, 字] of [
    ['401', [401], false, /このリンクは使えません.*パスワードを忘れた/], ['403', [403], false, /このリンクは使えません.*パスワードを忘れた/],
    ['切断', [0], true, /つながりませんでした/], ['30秒 返らない', ['返らない'], true, /つながりませんでした/],
    ['429', [429], true, /つながりませんでした/], ['500', [500], true, /つながりませんでした/],
    ['422 weak_password', [422, 'weak_password'], true, /6文字以上/], ['422 same_password', [422, 'same_password'], false, /パスワードを決めました/],
  ]) {
    await T('L 倉庫の 返事 ' + 何 + '＝' + (札 ? '札は 残る・もう一度で 決まる' : 'ログインの 欄') + 名, async () => {
      const p = await 開く(本 + '?pwreset=1' + リンク, null, { 頭で, 返事: [答え] });
      await p.決める();
      eq(p.再設定(), 札, '札の 出方'); eq(p.ログイン欄(), !札, 'ログインの 欄の 出方');
      ok(字.test(p.字()), '字が 違う: ' + p.字());
      eq(p.控え(), 札 ? Aの券 : '', '券の 残し方');
      if (!札) return;
      ok(!p.doc.getElementById('btnSetPass').disabled && !p.doc.getElementById('btnQuitReset').disabled, '★釦が 押せない まま★');
      await p.決める();
      ok(p.ログイン欄() && /パスワードを決めました/.test(p.字()), 'もう一度 押しても 決まらない');
    });
  }

  await T('M 二度押し・送る 間の Enter＝送るのは 1回' + 名, async () => {
    const p = await 開く(本 + '?pwreset=1' + リンク, null, { 頭で });
    const 欄 = p.doc.getElementById('loginNew'), 釦 = p.doc.getElementById('btnSetPass');
    欄.value = 'atarashii-1'; 釦.click(); 釦.click();
    欄.dispatchEvent(new p.w.KeyboardEvent('keydown', { key: 'Enter' }));
    eq(p.w.__送った.length, 1, '★送る 間に もう1回 送った★');
    await 待つ(120);
    Aだけ(p);
  });

  await T('C ★普通に 開く（目印 無し・入っている）＝今まで 通り 入る★' + 名, async () => {
    const p = await 開く(本 + '?sheet=2#a1', 人, { 頭で });
    ok(!p.窓() && !p.鍵(), '★普通に 開いたのに 窓が 出た★');
    eq(p.URL(), 本 + '?sheet=2#a1', '★普通の URL を 書き換えた★');
  });

  await T('C2 ★普通に 開く（入っていない）＝ログインの 欄・字 無し・入ると 読み直さず 中へ★' + 名, async () => {
    const p = await 開く(本, null, { 頭で });
    ok(p.窓() && p.ログイン欄() && !p.再設定(), 'ログインの 欄が 出ない');
    eq(p.字(), '', '要らない 字が 出た');
    await p.入る('a@example.com');
    ok(!p.窓() && !p.鍵(), '入れない'); eq(p.w.__読み直した, 0, '普通の ログインで 読み直した');
  });
}

await T('G ★<head> で 読む 画面＋リンク＋getSession が 遅い＝その 間も 鍵★', async () => {
  let 間の鍵 = null;
  const p = await 開く(本 + '?pwreset=1' + リンク, 人, { 頭で: true, 遅らせる: 300, 見る: (w) => { 間の鍵 = w.document.body.classList.contains('exally-locked'); } });
  eq(間の鍵, true, '★getSession を 待つ 間 表が 丸見え★');
  ok(p.窓() && p.再設定(), '答えの 後に 札');
});
await T('G2 ★<head> で 読む 画面＋リンク＋ログインの 部品が 読めない＝それでも 鍵★', async () => {
  let 間の鍵 = null;   /* getSession の 答えの 後は 別の 道で 鍵が 掛かる＝答えの 前を 見る */
  await 開く(本 + リンク, null, { 頭で: true, 部品なし: true, 遅らせる: 300, 見る: (w) => { 間の鍵 = w.document.body.classList.contains('exally-locked'); } });
  eq(間の鍵, true, '★部品が 無い 時に 表が 丸見え★');
});
await T('N 壊れた 券・日本語の メール＝札は 出る（読めなければ メールを 出さない）', async () => {
  const p = await 開く(本 + '#access_token=kowareta&type=recovery', null);
  ok(p.再設定() && !/undefined|null/.test(p.doc.getElementById('loginReset').textContent), '壊れた 券で 札が 崩れた');
  const q = await 開く(本 + '#access_token=' + 券を作る({ user: { id: 'x', email: '山田@例え.jp' } }) + '&type=recovery', null);
  ok(q.doc.getElementById('loginReset').textContent.includes('山田@例え.jp'), '日本語の メールが 化けた');
});

await T('O ★起動の 途中で ログインが 切れた（パスワードを 変えて 古い ログインが 消えた）＝中を 開かない・入り直せば 開く★', async () => {
  let 回 = 0;
  const p = await 開く(本, 人, { ハブ: (w) => ({ attach: () => new Promise((r) => setTimeout(() => {
    if (++回 === 1) w.__合図('SIGNED_OUT', null);   /* getUser の 403＝合図が 先・起動の 終わりが 後 */
    r(null);
  }, 5)) }) });
  eq(回, 1, '前提: 起動が 1回'); ok(p.窓() && p.鍵() && p.ログイン欄(), '★切れたのに 中が 開いた★');
  await p.入る(人.user.email);
  eq(回, 2, '入り直しの 起動'); ok(!p.窓() && !p.鍵(), '入り直しても 開かない');
});
await T('O2 停止の 画面も 切れた 後は 出さない（ログインの 欄の まま）', async () => {
  const p = await 開く(本, 人, { ハブ: (w) => { w.Access = { accessState: () => ({ ok: false }) };
    return { attach: () => Promise.resolve({ entitlements: { get: () => new Promise((r) => setTimeout(() => { w.__合図('SIGNED_OUT', null); r({}); }, 5)) } }) }; } });
  ok(p.窓() && p.鍵() && p.ログイン欄(), 'ログインの 欄が 消えた');
});

console.log('');
console.log(fail ? '★赤 ' + fail + ' 件★（緑 ' + pass + '）' : '全部 緑 ' + pass + ' 件');
process.exit(fail ? 1 : 0);
