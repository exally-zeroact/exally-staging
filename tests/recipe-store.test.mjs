/* recipe-store.test.mjs — ★覚えた手順を 倉庫から 読む（12-16 RECIPE）★
 *  ★読めたか を 状態で 返す＝画面は 読めない時に 黙って AIを使わない★
 *  ★状態の決め（12-16 テスト線と本番で 測った）★ 無い表＝404 PGRST205／anon＝401 42501（権限＝期限切れではない）
 *  使い方: node tests/recipe-store.test.mjs [--self-test]
 */
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(__dirname, '..');
const SELF = process.argv.includes('--self-test');
const SRC = process.env.EXALLY_RECIPESTORE_OVERRIDE || path.join(ROOT, 'js/recipe-store.js');
const 字 = fs.readFileSync(SRC, 'utf8');

let pass = 0, fail = 0;
const T = async (n, fn) => { try { await fn(); pass++; console.log('  ok   ' + n); } catch (e) { fail++; console.log('  NG   ' + n + '\n       ' + (e && e.message)); } };
const ok = (c, m) => { if (!c) throw new Error(m || 'expected truthy'); };
const eq = (a, b, m) => { if (a !== b) throw new Error((m ? m + ': ' : '') + '期待=' + JSON.stringify(b) + ' 実際=' + JSON.stringify(a)); };

/** 偽の 倉庫で 動かす。答え(u, k) が {status, body} か 'throw' か 'never' を返す */
function 台(答え, opt) {
  opt = opt || {};
  const 呼んだ = [];
  const fetch = (u, o) => {
    const k = 呼んだ.length; 呼んだ.push(u);
    const a = 答え(u, k);
    if (a === 'throw') return Promise.reject(new Error('通信切れ'));
    if (a === 'never') return new Promise((_, ng) => { if (o && o.signal) o.signal.addEventListener('abort', () => ng(new Error('abort'))); });
    const body = typeof a.body === 'string' ? a.body : JSON.stringify(a.body);
    return Promise.resolve({ status: a.status, ok: a.status >= 200 && a.status < 300, text: () => Promise.resolve(body) });
  };
  const ctx = { fetch, AbortController, setTimeout, clearTimeout, Promise, JSON, Date, Object, String, Number, Array, Error };
  ctx.SUPA = opt.SUPA === null ? undefined : { url: 'https://x.example', key: 'k' };
  const sess = opt.token === null ? null : { access_token: 't' };
  ctx.Auth = opt.Auth === null ? undefined : { sb: { auth: { getSession: opt.getSession || (() => Promise.resolve({ data: { session: sess } })) } } };
  ctx.globalThis = ctx;
  vm.createContext(ctx);
  vm.runInContext(字, ctx);
  return { RS: ctx.RecipeStore, 呼んだ };
}
const 行 = (n, from) => Array.from({ length: n }, (_, i) => ({ itsu: '2026-12-01', na: 'r' + (from + i), tanomi: 'q', shimon: 's' + (from + i), yoyaku: {}, tejun: [] }));
const 頁で = (全) => (u) => {
  const off = Number(/offset=(\d+)/.exec(u)[1]);
  return { status: 200, body: 行(Math.max(0, Math.min(500, 全 - off)), off) };
};

console.log('\n[recipe-store] ★覚えた手順を 全部 読む・読めない事を 隠さない★');

await T('★状態の字は 1か所（RecipeStore.状態）★', () => {
  const { RS } = 台(頁で(0));
  ok(RS.状態 && Object.isFrozen(RS.状態), '★状態の一覧が 無い★');
  eq(Object.keys(RS.状態).sort().join(','), ['ok', '切れた', 'ログインなし', '表なし', 'ログイン切れ', '読めない'].sort().join(','));
});
await T('★1200行＝4回 取って 全部（空の頁まで 読む）★', async () => {
  const { RS, 呼んだ } = 台(頁で(1200));
  const r = await RS.覚えた物();
  eq(r.状態, RS.状態.ok); eq(r.レシピたち.length, 1200); eq(呼んだ.length, 4);
  ok(呼んだ.every((u) => u.indexOf('order=itsu.desc,id.desc') > 0), '★並びに id が 無い（頁の境目で 割れる）★');
});
await T('★無い表（404 PGRST205）＝表なし（今の本番）★', async () => {
  const { RS } = 台(() => ({ status: 404, body: { code: 'PGRST205' } }));
  eq((await RS.覚えた物()).状態, RS.状態.表なし);
});
await T('★42P01 は 測っていない＝表なしにしない★', async () => {
  const { RS } = 台(() => ({ status: 404, body: { code: '42P01' } }));
  eq((await RS.覚えた物()).状態, RS.状態.読めない);
});
await T('★ただの 404（HTML）＝読めない★', async () => {
  const { RS } = 台(() => ({ status: 404, body: '<html>not found</html>' }));
  eq((await RS.覚えた物()).状態, RS.状態.読めない);
});
await T('★401 PGRST303＝ログイン切れ／401 42501（権限）＝読めない★', async () => {
  const a = 台(() => ({ status: 401, body: { code: 'PGRST303' } }));
  eq((await a.RS.覚えた物()).状態, a.RS.状態.ログイン切れ);
  const b = 台(() => ({ status: 401, body: { code: '42501' } }));
  eq((await b.RS.覚えた物()).状態, b.RS.状態.読めない);
});
await T('★2頁目が 500＝読めない・1頁目の 500行は 捨てない★', async () => {
  const { RS } = 台((u, k) => k === 0 ? { status: 200, body: 行(500, 0) } : { status: 500, body: {} });
  const r = await RS.覚えた物();
  eq(r.状態, RS.状態.読めない); eq(r.レシピたち.length, 500);
});
await T('★2頁目で 通信が 切れても 1頁目の 500行は 捨てない★', async () => {
  const { RS } = 台((u, k) => k === 0 ? { status: 200, body: 行(500, 0) } : 'throw');
  const r = await RS.覚えた物();
  eq(r.状態, RS.状態.読めない); eq(r.レシピたち.length, 500);
});
await T('★通信が 投げても reject しない＝読めない★', async () => {
  const { RS } = 台(() => 'throw');
  eq((await RS.覚えた物()).状態, RS.状態.読めない);
});
await T('★返事が 来ない＝待つ秒で 切って 読めない★', async () => {
  const { RS } = 台(() => 'never');
  const t0 = Date.now();
  const r = await RS.覚えた物({ 待つ秒: 0.1 });
  eq(r.状態, RS.状態.読めない); ok(Date.now() - t0 < 2000, '★止まり続けた★');
});
await T('★40頁で 止めて 切れた（2万件）★', async () => {
  const { RS, 呼んだ } = 台(頁で(25000));   /* ★2万5千件＝上限が無いと 50頁 読んで ok になる★ */
  const r = await RS.覚えた物();
  eq(r.状態, RS.状態.切れた); eq(呼んだ.length, 40); eq(r.レシピたち.length, 20000);
});
await T('★合言葉が無い＝ログインなし（AIへは 画面が 止める）★', async () => {
  const { RS, 呼んだ } = 台(頁で(0), { token: null });
  eq((await RS.覚えた物()).状態, RS.状態.ログインなし); eq(呼んだ.length, 0);
});
await T('★200 でも 配列でない＝読めない★', async () => {
  const { RS } = 台(() => ({ status: 200, body: {} }));
  eq((await RS.覚えた物()).状態, RS.状態.読めない);
});

console.log('\n  ' + pass + ' 緑 / ' + fail + ' 赤');

if (SELF) {
  const { spawnSync } = await import('node:child_process');
  const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-recipestore-'));
  const f = path.join(TMP, 'recipe-store.js');
  const 回す = () => spawnSync(process.execPath, [fileURLToPath(import.meta.url)], { encoding: 'utf8', env: Object.assign({}, process.env, { EXALLY_RECIPESTORE_OVERRIDE: f }) });
  console.log('\n[self-test] わざと壊して 赤くなるかを数える（★repo は読むだけ★）');
  fs.writeFileSync(f, 字, 'utf8');
  if (回す().status !== 0) { console.log('  ★壊していない 写しが 赤★'); process.exit(1); }
  const BREAKS = [
    ['★42P01 も 表なしにする★', (s) => s.replace("code === 'PGRST205')", "(code === 'PGRST205' || code === '42P01'))")],
    ['★401 は 全部 ログイン切れ★', (s) => s.replace("r.status === 401 && /^PGRST30[123]$/.test(code)", 'r.status === 401')],
    ['★1頁だけで 止める★', (s) => s.replace('return 次(k + 1);', "return 返す(読んだ, 状態.ok);")],
    ['★時間切れを 外す★', (s) => s.replace('return Promise.race([取る, 切れ])', 'return Promise.race([取る])')],
    ['★並びの id を 外す★', (s) => s.replace('order=itsu.desc,id.desc', 'order=itsu.desc')],
    ['★失敗の時 読めた分を 捨てる★', (s) => s.replace("}, function () { return 返す(読んだ, 状態.読めない); });", "}, function () { return 返す([], 状態.読めない); });")],
    ['★上限を 外す★', (s) => s.replace('if (k >= 最大頁)', 'if (false)')],
  ];
  let red = 0, n = 0;
  for (const [name, brk] of BREAKS) {
    const bad = brk(字);
    if (bad === 字) { console.log('  ★置換できず★  ' + name); continue; }
    n++; fs.writeFileSync(f, bad, 'utf8');
    if (回す().status !== 0) { red++; console.log('  赤くなった  ' + name); } else console.log('  ★素通り★  ' + name);
  }
  try { fs.rmSync(TMP, { recursive: true, force: true }); } catch (e) { /* 消せなくても 結果は 出す */ }
  console.log('  ' + red + ' / ' + BREAKS.length + ' 赤');
  if (red !== BREAKS.length || n !== BREAKS.length) process.exit(1);
}
if (fail) process.exit(1);
