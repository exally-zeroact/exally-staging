/* login-gate.test.mjs — ★表の画面(book.html)にも ログインを掛けたか／忘れた人の逃げ道が在るか★
 *
 *  なぜ（2026-08-23 指示役の実測）
 *    ・★book.html は ログインを1本も読んでいなかった＝素通り★
 *      ⇒ ★誰の回数か 数えられない＝人ごとの上限が掛けられない★
 *    ・★「パスワードを忘れた」が 0件★
 *      ⇒ ★忘れた人は 二度と自分のデータに入れない（気づけないまま行き止まり）★
 *      ⇒ 昨日 独自SMTPが入って ★メールが本当に届くようになった＝今日から実際に押される★
 *
 *  ★包み直さない★＝book.html は body の直下に箱が並ぶ作り。丸ごと1つに包むと表の高さが崩れる。
 *  だから ★body に印を付けて CSS で隠す★（隠す1行が 実在するかも ここで数える）。
 *
 *  使い方: node tests/login-gate.test.mjs [--self-test]
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { 注記を外す } from '../scripts/lib/chuki.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(__dirname, '..');
const SELF = process.argv.includes('--self-test');
const OVERRIDE = process.env.EXALLY_GATE_OVERRIDE ? JSON.parse(process.env.EXALLY_GATE_OVERRIDE) : {};
const 読む = (rel) => fs.readFileSync(OVERRIDE[rel] || path.join(ROOT, rel), 'utf8');

let JSDOM;
try { ({ JSDOM } = await import('jsdom')); }
catch { console.log('★jsdomが入っていません。この検証は飛ばせません（SKIPを緑と呼ばない）'); process.exit(1); }

let pass = 0, fail = 0;
const T = (n, fn) => { try { fn(); pass++; console.log('  ok   ' + n); } catch (e) { fail++; console.log('  NG   ' + n + '\n       ' + (e && e.message)); } };
const AT = async (n, fn) => { try { await fn(); pass++; console.log('  ok   ' + n); } catch (e) { fail++; console.log('  NG   ' + n + '\n       ' + (e && e.message)); } };
const ok = (c, m) => { if (!c) throw new Error(m || 'expected truthy'); };
const eq = (a, b, m) => { if (a !== b) throw new Error((m ? m + ': ' : '') + '期待=' + JSON.stringify(b) + ' 実際=' + JSON.stringify(a)); };

console.log('');
console.log('[login-gate] ★表の画面にも ログインを掛けたか／忘れた人の逃げ道★');

const book = 読む('book.html');
const loginJs = 読む('js/exally-login.js');
const authJs = 読む('js/auth.js');

/* ── ① 表の画面に 掛かっているか ── */
T('★book.html が ログインの部品を 4本とも読んでいる★', () => {
  /* ★字が在るだけでは 読んでいない★＝注に「js/auth.js の 門」と書くと indexOf は 緑のまま（11-14 穴9 で 壊しが 素通り）。
     注を 外した 所の script の src だけを 数える */
  const 動く所 = 注記を外す(book, { html: true });
  const 読む札 = [...動く所.matchAll(/<script\b[^>]*\bsrc\s*=\s*["']([^"']+)["']/g)].map(m => m[1]);
  for (const 要る of ['supabase-js@2', 'js/supa-config.js', 'js/exally-login.js', 'js/auth.js']) {
    ok(読む札.some(src => src.indexOf(要る) >= 0), '★' + 要る + ' を読んでいない＝素通り★');
  }
});
T('★ログインが済むまで 中身を隠す1行が 実在する★', () => {
  const 動く所 = 注記を外す(book, { html: true });
  ok(/body\.exally-locked\s*>\s*\*:not\(#loginOv\)\s*\{[^}]*display\s*:\s*none\s*!important/.test(動く所),
    '★隠す1行が無い（ログイン前に 表が見えてしまう）★');
});
T('★auth.js が body に印を付ける（#app が無い画面でも隠せる）★', () => {
  /* ★字が在るだけでは 付けていない★＝鍵の門も exally-locked を 読む（11-14 穴9）。lockBody の 中で 付け外しする事を 見る */
  ok(/function\s+lockBody/.test(authJs), 'lockBody が無い');
  ok(/function\s+lockBody\s*\([^)]*\)\s*\{[^}]*classList\s*\[[^\]]*'add'[^\]]*'remove'[^\]]*\]\s*\(\s*'exally-locked'\s*\)/.test(authJs),
    '★印を付けていない（lockBody が body に exally-locked を付け外ししていない）＝book.html では隠れない★');
});

/* ── ② 忘れた人の逃げ道 ── */
T('★「パスワードを忘れた」ボタンが 在る★', () => {
  ok(loginJs.indexOf('パスワードを忘れた') >= 0, '★逃げ道が無い＝二度と入れない★');
  ok(loginJs.indexOf('btnForgot') >= 0, 'ボタンのidが無い');
});
T('★倉庫が resetPasswordForEmail を持つ時だけ 出す（押しても何も起きない物を出さない）★', () => {
  ok(/sb && sb\.auth && sb\.auth\.resetPasswordForEmail[\s\S]{0,200}btnForgot/.test(loginJs),
    '★持っていない時も 出している★');
});
T('★再設定は リンクの 券だけで 送る（今 入っている 人の updateUser・全タブへ 流れる 合図を 使わない）★', () => {
  /* 2026-12-25：updateUser＝今 入っている 人の 券。合図 PASSWORD_RECOVERY＝別の タブにも 札が 出る ⇒ 別の 人の パスワードが 変わった */
  const 動く所 = 注記を外す(loginJs);
  ok(!/updateUser\s*\(/.test(動く所), '★updateUser で 送っている＝今 入っている 人の パスワードが 変わる★');
  ok(!/PASSWORD_RECOVERY|onAuthStateChange/.test(動く所), '★合図で 札を 出している＝別の タブに 札が 残る★');
  const a = 注記を外す(authJs);
  ok(a.indexOf('券を置く(h.access_token)') > 0 && a.indexOf('券を置く(h.access_token)') < a.indexOf('.createClient('), '★券を createClient より 後で 控えている＝supabase-js が 先に その人で 入る★');
});
T('★送った時は「送った」だけ言う（その住所が登録されているかを 教えない）★', () => {
  const i = loginJs.indexOf('loginResetSent');
  ok(i > 0, '送った画面が無い');
  const 画面 = loginJs.slice(i, i + 700);
  for (const だめ of ['登録されています', '登録されていません', '見つかりません']) {
    ok(画面.indexOf(だめ) < 0, '★' + だめ + ' と言っている（当てられてしまう）★');
  }
});
T('★見た目は Exally のまま（他アプリの名前・色を持ってこない）★', () => {
  for (const よそ of ['Rakually', 'ラクアリー', 'Castally', 'ダイコメ']) {
    ok(loginJs.indexOf(よそ) < 0, '★' + よそ + ' が混ざっている★');
  }
  const i = loginJs.indexOf('loginReset');
  ok(loginJs.slice(i - 400, i + 900).indexOf('Exally') >= 0, '足した画面に Exally の名前が無い');
});

/* ── ③ 本物の画面で 押す ── */
const 画面を作る = (url) => {
  /* ★runScripts を付けないと 部品が window に付かない★（最初これで6本 落ちた） */
  const dom = new JSDOM('<!doctype html><html><head></head><body><div id="x">中身</div></body></html>',
    { url, runScripts: 'dangerously' });
  const w = dom.window;
  const el = w.document.createElement('script');
  el.textContent = loginJs;
  w.document.body.appendChild(el);
  return w;
};
await AT('★実際に載せる：忘れたボタンを押すと 送った画面になる（ログイン画面に戻さない）★', async () => {
  const w = 画面を作る('https://exally.vercel.app/book.html');
  let 送った = null;
  const sb = { auth: {
    resetPasswordForEmail: async (mail, o) => { 送った = { mail, o }; return {}; },
    signInWithPassword: async () => ({ data: {} }),
  } };
  const L = w.ExallyLogin.mount({ app: '表', sb, onLogin() {} });
  const btn = w.document.getElementById('btnForgot');
  ok(btn, '★ボタンが 画面に出ていない★');
  w.document.getElementById('loginEmail').value = 'a@example.com';
  btn.click();
  await new Promise((r) => setTimeout(r, 20));
  ok(送った, '★送っていない★');
  eq(送った.mail, 'a@example.com');
  ok(String(送った.o.redirectTo).indexOf('pwreset=1') >= 0, '★戻り先に 目印が無い★：' + 送った.o.redirectTo);
  ok(String(送った.o.redirectTo).indexOf('exally.vercel.app') >= 0, '★戻り先が 自分のページでない★');
  ok(w.document.getElementById('loginResetSent'), '★送った画面になっていない★');
  ok(!w.document.getElementById('btnLogin'), '★ログイン画面に戻している★');
});
/* 再設定の リンクから 来た 人の 札（券は js/auth.js が 渡す） */
const 札を作る = (url, link = {}) => {
  const w = 画面を作る(url), 送った = [], 起きた = [];
  w.fetch = async (u, o) => { 送った.push({ u, o }); return { ok: true, status: 200 }; };
  w.ExallyLogin.mount({ app: '表', onLogin() { 起きた.push('login'); },
    sb: { auth: { resetPasswordForEmail: async () => ({}), updateUser: async () => { 起きた.push('updateUser'); return { data: {} }; } } },
    link: Object.assign({ token: 'KEN-A', email: 'a@example.com', url: 'https://x.supabase.co', key: 'k', dead: '切れた', end() { 起きた.push('end'); }, quit() { 起きた.push('quit'); } }, link) });
  return { w, 送った, 起きた, $: (id) => w.document.getElementById(id) };
};
await AT('★券つきで戻ってきたら いきなり「決める画面」→リンクの 券で 1回 送り ログインの 欄へ★', async () => {
  const { w, 送った, 起きた, $ } = 札を作る('https://exally.vercel.app/book.html');
  ok($('loginReset'), '★決める画面が出ていない（袋小路）★');
  ok(!$('btnLogin'), 'ログイン画面のままになっている');
  ok($('loginReset').textContent.includes('a@example.com'), '誰の パスワードかが 出ていない');
  $('loginNew').value = 'abcdef';
  $('btnSetPass').click();
  await new Promise((r) => setTimeout(r, 20));
  eq(送った.length, 1, '送った 回数');
  eq(送った[0].u, 'https://x.supabase.co/auth/v1/user'); eq(送った[0].o.method, 'PUT');
  eq(送った[0].o.headers.Authorization, 'Bearer KEN-A', '★リンクの 券で 送っていない★');
  eq(送った[0].o.headers.apikey, 'k');
  eq(JSON.parse(送った[0].o.body).password, 'abcdef', '★新しいパスワードを 決めていない★');
  eq(起きた.join(), 'end', '★今 入っている 人に 触った／券を 捨てていない★');
  ok($('btnLogin') && $('loginEmail').value === 'a@example.com' && /パスワードを決めました/.test($('loginErr').textContent), '★決まったと 言って ログインの 欄を 出していない★');
});
await AT('★［やめる］で 抜けられる（送らない）★', async () => {
  const { 送った, 起きた, $ } = 札を作る('https://exally.vercel.app/book.html');
  ok($('btnQuitReset'), '★抜ける 釦が 無い＝札から 出られない★');
  $('btnQuitReset').click();
  eq(起きた.join(), 'quit'); eq(送った.length, 0);
});
await AT('★券が 無ければ 印（pwreset=1・type=recovery）だけでは 決める画面に しない★', async () => {
  for (const 印 of ['?pwreset=1', '#type=recovery']) {
    const w = 画面を作る('https://exally.vercel.app/book.html' + 印);
    w.ExallyLogin.mount({ app: '表', sb: { auth: {} }, onLogin() {} });
    ok(!w.document.getElementById('loginReset') && w.document.getElementById('btnLogin'), '★' + 印 + ' だけで 札が 出た★');
  }
});
await AT('★倉庫が古くて resetPasswordForEmail が無い時は ボタンを出さない★', async () => {
  const w = 画面を作る('https://exally.vercel.app/book.html');
  w.ExallyLogin.mount({ app: '表', sb: { auth: { signInWithPassword: async () => ({}) } }, onLogin() {} });
  ok(!w.document.getElementById('btnForgot'), '★押しても何も起きないボタンを 出している★');
  ok(w.document.getElementById('btnLogin'), 'ログイン画面が 出ていない');
});
await AT('★6文字未満は 断る（境界：6文字は通る）★', async () => {
  for (const [pw, 通る] of [['abcde', false], ['abcdef', true]]) {
    const { 送った, $ } = 札を作る('https://exally.vercel.app/book.html');
    $('loginNew').value = pw;
    $('btnSetPass').click();
    await new Promise((r) => setTimeout(r, 20));
    eq(!!送った.length, 通る, pw + ' の扱いが違う');
  }
});

console.log('');
console.log('  ' + pass + ' 緑 / ' + fail + ' 赤');

if (SELF) {
  const { spawnSync } = await import('node:child_process');
  const os = await import('node:os');
  const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-gate-'));
  console.log('');
  console.log('[self-test] わざと壊して 赤くなるかを数える（★repo は読むだけ★）');
  const BREAKS = [
    ['book.html', '★表の画面から ログインを外す★', (s) => s.replace('<script src="js/auth.js', '<script src="js/auth-none.js')],
    ['book.html', '★隠す1行を消す（ログイン前に 表が見える）★', (s) => s.replace(/body\.exally-locked[^\n]*\n/, '')],
    ['js/auth.js', '★body に印を付けない（book.html では隠れない）★', (s) => s.replace("document.body.classList[on ? 'add' : 'remove']('exally-locked');", '')],
    ['js/exally-login.js', '★忘れたボタンを 消す★', (s) => s.replace('id="btnForgot">パスワードを忘れた', 'id="btnForgotX">忘れない')],
    ['js/exally-login.js', '★倉庫が持っていなくても ボタンを出す★', (s) => s.replace('(sb && sb.auth && sb.auth.resetPasswordForEmail', '(true')],
    ['js/exally-login.js', '★今 入っている 人の updateUser で 送る★', (s) => s.replace('var r = await sendNewPass(pw);', 'var r = (await sb.auth.updateUser({ password: pw })).error ? "x" : "ok";')],
    ['js/exally-login.js', '★リンクの 券で 送らない★', (s) => s.replace('"Bearer " + o.link.token', '"Bearer " + o.link.key')],
    ['js/exally-login.js', '★合図(PASSWORD_RECOVERY)で 札を 出す★', (s) => s.replace('    if (o.link) showResetForm();', '    if (sb && sb.auth && sb.auth.onAuthStateChange) sb.auth.onAuthStateChange(function (ev) { if (ev === "PASSWORD_RECOVERY") showResetForm(); });\n    if (o.link) showResetForm();')],
    ['js/exally-login.js', '★決めた後に 券を 捨てない（読み直すと また 札）★', (s) => s.replace('      o.link.end();\n', '')],
    ['js/exally-login.js', '★決めた後に 札の まま（ログインの 欄へ 戻さない）★', (s) => s.replace('      o.link.end();\n      showLoginForm();', '      o.link.end(); return;')],
    ['js/exally-login.js', '★抜ける 釦を 消す★', (s) => s.replace('id="btnQuitReset">やめる', 'id="btnQuitResetX">やめる')],
    ['js/auth.js', '★券を 控えない（supabase-js に リンクを 読ませる）★', (s) => s.replace('券を置く(h.access_token); 印を消す(); return;', 'return;')],
    ['js/exally-login.js', '★戻り先に 目印を付けない★', (s) => s.replace('var back = location.origin + location.pathname + "?" + RESET_MARK;', 'var back = location.origin + location.pathname;')],
    ['js/exally-login.js', '★送った画面で 登録の有無を 教える★', (s) => s.replace('<div class="login-title">パスワードの再設定メールを送りました</div>', '<div class="login-title">登録されています</div>')],
    ['js/exally-login.js', '★5文字でも 通す（境界を外す）★', (s) => s.replace('if (!pw || pw.length < 6)', 'if (!pw)')],
    ['js/auth.js', '★鍵を 外さない（ログインしても 開けない）★', (s) => s.replace("classList[on ? 'add' : 'remove']('exally-locked')", "classList['add']('exally-locked')")],
    ['js/exally-login.js', '★他アプリの名前を 持ってくる★', (s) => s.replace('<div class="login-logo">Exally <span>エクサリー</span></div>', '<div class="login-logo">Rakually <span>ラクアリー</span></div>')],
  ];
  let red = 0;
  for (const [rel, name, brk] of BREAKS) {
    const orig = fs.readFileSync(path.join(ROOT, rel), 'utf8');
    const bad = brk(orig);
    if (bad === orig) { console.log('  ★置換できず★  ' + name); continue; }
    const tmpFile = path.join(TMP, rel.replace(/[\\/]/g, '_'));
    fs.writeFileSync(tmpFile, bad, 'utf8');
    const env = Object.assign({}, process.env, { EXALLY_GATE_OVERRIDE: JSON.stringify({ [rel]: tmpFile }) });
    const r = spawnSync(process.execPath, [path.join(__dirname, 'login-gate.test.mjs')], { encoding: 'utf8', env });
    if (r.status !== 0) { red++; console.log('  赤くなった  ' + name); }
    else console.log('  ★素通り★  ' + name);
  }
  for (const rel of ['book.html', 'js/auth.js', 'js/exally-login.js']) {
    const now = fs.readFileSync(path.join(ROOT, rel), 'utf8');
    if (now.includes('auth-none.js') || now.includes('btnForgotX')) {
      console.log('  ★NG★ ' + rel + ' に わざと壊した物が残っている'); process.exit(1);
    }
  }
  try { fs.rmSync(TMP, { recursive: true, force: true }); } catch (e) { /* 消せなくても検査は済んでいる */ }
  console.log('');
  console.log('  ' + red + '/' + BREAKS.length + ' 通りで赤くなった');
  process.exit(red === BREAKS.length ? 0 : 1);
}

process.exit(fail ? 1 : 0);
