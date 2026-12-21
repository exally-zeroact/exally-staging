/* shard-cover.test.mjs — ★割った 脚で 名簿の 全部が ちょうど 1回ずつ 走るか★（CI-WARI 2026-12-21）
 *
 *  ★なぜ★ CI の 総なめ（tests/run.js）と WebKit の 名簿の 段を matrix の 脚に 割った（scripts/shard.cjs）。
 *    割りを 間違えると ★どの 脚でも 走らない 試験★ が 出て、CI は 緑の まま 黙る（試験を 減らした のと 同じ）。
 *  ★数える 物★
 *    ① ci.yml の job exally-tests と webkit.yml の job webkit に matrix shard 1..N と EXALLY_SHARD=${{ matrix.shard }}/${{ strategy.job-total }} が 在る
 *    ② ci.yml の exally-tests が node tests/run.js を・webkit.yml が node scripts/run-webkit-tests.mjs を 回す
 *    ③ その N で 割ると、名簿の どの 札も ちょうど 1本の 脚に 入る（抜け 0・重なり 0）
 *    ④ 「--part=i/N」の 札は 1/N〜N/N が 全部 名簿に 在る（壊しの 組が 抜けない）
 *    ⑤ run.js・run-webkit-tests.mjs が 割った 名簿（割り.名簿）を 回している（割りを 呼ぶだけで 全部 回す／何も 回さない を 止める）
 *  ★--self-test★ 写しを 1か所ずつ 壊して どれも 赤に なるか（repo は 読むだけ）
 *  走らせ方: node tests/shard-cover.test.mjs [--self-test]（CI の job test の 段）
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { createRequire } from 'node:module';
import { webkitの名簿 } from '../scripts/run-webkit-tests.mjs';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const require_ = createRequire(pathToFileURL(path.join(ROOT, 'package.json')));
const 割り道具 = require_(path.join(ROOT, 'scripts/shard.cjs'));
const 読む = (p) => fs.readFileSync(path.join(ROOT, p), 'utf8');

/* yml の job の 塊（次の 2字下げの job まで） */
function job塊(yml, 名) {
  const L = yml.split(/\r?\n/); const 頭 = L.findIndex((l) => l === '  ' + 名 + ':');
  if (頭 < 0) return null;
  let 終 = L.length; for (let i = 頭 + 1; i < L.length; i++) if (/^  [A-Za-z0-9_-]+:\s*$/.test(L[i])) { 終 = i; break; }
  return L.slice(頭, 終).join('\n');
}
function matrixのN(塊) {
  const m = /\n\s+shard:\s*\[([^\]]*)\]/.exec(塊 || '');
  if (!m) return null;
  const v = m[1].split(',').map((x) => Number(x.trim()));
  for (let i = 0; i < v.length; i++) if (v[i] !== i + 1) return null;   /* 1..N で なければ 割りの i が 外れる */
  return v.length;
}
function 割りの抜け(名簿, N, 表, 札名) {
  const 回数 = new Array(名簿.length).fill(0);
  for (const 脚 of 割り道具.割る(名簿, N, 表)) for (const k of 脚.番) 回数[k]++;
  const 赤 = [];
  回数.forEach((n, k) => { if (n !== 1) 赤.push(札名 + ' ' + 割り道具.札の名(名簿[k]) + ' が ' + n + '回'); });
  return 赤;
}

export function 数える(材) {
  const 赤 = [];
  const ENV = /EXALLY_SHARD:\s*\$\{\{\s*matrix\.shard\s*\}\}\/\$\{\{\s*strategy\.job-total\s*\}\}/;
  const ci = job塊(材.ci, 'exally-tests'), wk = job塊(材.wk, 'webkit');
  const Nci = matrixのN(ci), Nwk = matrixのN(wk);
  if (!ci) 赤.push('① ci.yml に job exally-tests が 無い');
  if (!wk) 赤.push('① webkit.yml に job webkit が 無い');
  if (!Nci) 赤.push('① ci.yml exally-tests の matrix shard が 1..N で ない');
  if (!Nwk) 赤.push('① webkit.yml webkit の matrix shard が 1..N で ない');
  if (ci && !ENV.test(ci)) 赤.push('① ci.yml exally-tests に EXALLY_SHARD=matrix.shard/strategy.job-total が 無い');
  if (wk && !ENV.test(wk)) 赤.push('① webkit.yml webkit に EXALLY_SHARD=matrix.shard/strategy.job-total が 無い');
  if (ci && !/^\s*(-\s*)?run:\s*node tests\/run\.js\s*$/m.test(ci)) 赤.push('② ci.yml exally-tests が node tests/run.js を 回して いない');
  if (wk && !/^\s*(-\s*)?run:\s*node scripts\/run-webkit-tests\.mjs\s*$/m.test(wk)) 赤.push('② webkit.yml webkit が node scripts/run-webkit-tests.mjs を 回して いない');
  /* 1本の job の 中で 総なめを 2回（割らずに）回して いないか＝job test に 残って いないか */
  const test塊 = job塊(材.ci, 'test');
  if (test塊 && /^\s*(-\s*)?run:\s*node tests\/run\.js\s*$/m.test(test塊)) 赤.push('② job test が まだ 割らずに node tests/run.js を 回す（2回 走る・遅い まま）');
  /* ③ */
  if (Nci) 赤.push(...割りの抜け(材.FILES, Nci, 材.表.ci, '③ ci'));
  const 個別 = new Set((材.wk.match(/run:\s*node\s+tests\/([A-Za-z0-9_.\/-]+\.mjs)/g) || []).map((s) => /tests\/([A-Za-z0-9_.\/-]+\.mjs)/.exec(s)[1]));
  const wk名簿 = webkitの名簿(材.FILES, 材.読む).filter((f) => !個別.has(f[0]));
  if (!wk名簿.length) 赤.push('③ webkit の 名簿が 0本（拾えて いない）');
  if (Nwk) 赤.push(...割りの抜け(wk名簿, Nwk, 材.表.webkit, '③ webkit'));
  /* ④ */
  const 組 = {};
  for (const f of 材.FILES) {
    const 名 = 割り道具.札の名(f); const m = /^(.*) --part=(\d+)\/(\d+)$/.exec(名);
    if (!m) continue;
    (組[m[1]] = 組[m[1]] || { N: new Set(), i: [] }).N.add(+m[3]); 組[m[1]].i.push(+m[2]);
  }
  for (const [基, g] of Object.entries(組)) {
    if (g.N.size !== 1) { 赤.push('④ ' + 基 + ' の --part の N が 揃って いない'); continue; }
    const N = [...g.N][0]; const s = g.i.slice().sort((a, b) => a - b).join(',');
    const 欲 = Array.from({ length: N }, (_, k) => k + 1).join(',');
    if (s !== 欲) 赤.push('④ ' + 基 + ' の --part が ' + s + '（' + 欲 + ' の はず）');
  }
  /* ⑤ */
  if (!/require\('\.\.\/scripts\/shard\.cjs'\)\.絞る\(FILES, 'ci'\)/.test(材.run) || !/for \(const f of 割り\.名簿\)/.test(材.run)) 赤.push('⑤ tests/run.js が 割った 名簿を 回して いない');
  if (!/\.絞る\(全名簿, 'webkit'\)/.test(材.wkRun) || !/const 名簿 = 割り\.名簿;/.test(材.wkRun)) 赤.push('⑤ run-webkit-tests.mjs が 割った 名簿を 回して いない');
  return { 赤, Nci, Nwk, ci本: 材.FILES.length, wk本: wk名簿.length, 組: Object.keys(組).length };
}

function 本物() {
  const { FILES } = require_(path.join(ROOT, 'tests/run.js'));
  return { ci: 読む('.github/workflows/ci.yml'), wk: 読む('.github/workflows/webkit.yml'), FILES,
    表: JSON.parse(読む('scripts/shard-weights.json')), run: 読む('tests/run.js'), wkRun: 読む('scripts/run-webkit-tests.mjs'),
    読む: (f) => 読む('tests/' + f) };
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const 材 = 本物();
  if (!process.argv.includes('--self-test')) {
    const r = 数える(材);
    console.log('[shard-cover] ★割った 脚で 名簿の 全部が ちょうど 1回★');
    r.赤.forEach((x) => console.log('  ✗ ' + x));
    console.log((r.赤.length ? '  ✗ 赤 ' + r.赤.length : '  ✓ 赤 0') + ' ／ ci ' + r.ci本 + '本を ' + r.Nci + '脚・webkit ' + r.wk本 + '本を ' + r.Nwk + '脚・--part の 組 ' + r.組);
    process.exit(r.赤.length || !r.ci本 || !r.wk本 ? 1 : 0);
  }
  /* ── 自己確認：写しを 1か所ずつ 壊す ── */
  const 壊し = [
    ['ci の 脚から 総なめを 外す', (m) => ({ ...m, ci: m.ci.replace(/(\n  exally-tests:[\s\S]*?)\n\s+run: node tests\/run\.js/, '$1\n        run: echo 何もしない') })],
    ['ci の EXALLY_SHARD を 消す', (m) => ({ ...m, ci: m.ci.replace(/\n\s+EXALLY_SHARD:[^\n]*/, '') })],
    ['ci の matrix が 1..N で ない', (m) => ({ ...m, ci: m.ci.replace(/shard: \[1, 2/, 'shard: [2, 2') })],
    ['webkit の EXALLY_SHARD を 消す', (m) => ({ ...m, wk: m.wk.replace(/\n\s+EXALLY_SHARD:[^\n]*/, '') })],
    ['job test に 割らない 総なめが 残る', (m) => ({ ...m, ci: m.ci.replace('      - name: ★割りの 抜け', '      - run: node tests/run.js\n      - name: ★割りの 抜け') })],
    ['割りが 1本 落とす', (m) => { const 元 = 割り道具.割る; return { ...m, 後: () => { 割り道具.割る = 元; }, 前: () => { 割り道具.割る = (a, N, t) => { const r = 元(a, N, t); r[0].番 = r[0].番.slice(1); return r; }; } }; }],
    ['--part の 組が 1つ 抜ける', (m) => ({ ...m, FILES: m.FILES.filter((f) => 割り道具.札の名(f) !== 'kiritori-webkit.mjs --self-test --part=3/4') })],
    ['run.js が 全部 回す', (m) => ({ ...m, run: m.run.replace('for (const f of 割り.名簿)', 'for (const f of FILES)') })],
    ['webkit が 全部 回す', (m) => ({ ...m, wkRun: m.wkRun.replace('const 名簿 = 割り.名簿;', 'const 名簿 = 全名簿;') })],
  ];
  let 赤 = 0;
  const 素 = 数える(材);
  if (素.赤.length) { console.log('  ✗ 壊す 前から 赤 ' + 素.赤.join('／')); process.exit(1); }
  for (const [名, f] of 壊し) {
    const 写 = f(材);
    if (写.前) 写.前();
    let r; try { r = 数える(写); } finally { if (写.後) 写.後(); }
    const 変わった = 写.前 || 写.ci !== 材.ci || 写.wk !== 材.wk || 写.FILES !== 材.FILES || 写.run !== 材.run || 写.wkRun !== 材.wkRun;
    if (!変わった) { console.log('  ✗ 壊せない ' + 名); continue; }
    if (r.赤.length) { 赤++; console.log('  ✓ 壊すと 赤: ' + 名 + '（' + r.赤[0] + '）'); } else console.log('  ✗ 壊しても 緑: ' + 名);
  }
  console.log('shard-cover --self-test: ' + 赤 + '/' + 壊し.length + ' 赤');
  process.exit(赤 === 壊し.length ? 0 : 1);
}
