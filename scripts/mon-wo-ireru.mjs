/* mon-wo-ireru.mjs — ★押す 前の 門（.githooks/pre-push）を この 複製に 入れる★（2026-12-20 KINSHI-LOCAL）
 *
 *  ★なぜ★ 門の 本体（.githooks/ の 4本）は 10-11〜10-20 から 追跡物に 在ったが、入れる 道具が 無く、
 *    この 複製の .git/hooks/pre-push は 10-11 の メールの 門（noreply）だけの 版の まま＝押す commit の 中身の 門は 1回も 走らなかった。
 *    12-20 c0j-c1（b7d6fa0b）で Excel が 作った 試験の 本の 作者・保存した 場所の 道が 公開 repo へ 出て、CI だけが 赤で 拾った。
 *    （手元の kinshi-ji は git ls-files の 道を 見る＝add 前の 新しい 本は 見えない。add 後は 同じ 赤 4件を 出すと 測った）
 *  ★置き方★ core.hooksPath は 使わない（共有の config に 置くと .githooks の 無い 古い 作業木の 押しが 門 無しで 通る＝.githooks/pre-push の 頭の 決め）。
 *    git の 共有の hooks（git rev-parse --git-common-dir の hooks/pre-push）に ★包み★ を 置く＝全部の 作業木で 走り、
 *    その 作業木の .githooks/pre-push を 呼ぶ。★本体が 無い 作業木からは 押さない★（黙って 門 無しで 通さない）。
 *    前の 物が 包みで なければ hooks/pre-push.mae-<日> に 控えて から 置く（消さない）。
 *  ★新しい 複製★ package.json の prepare（npm install で 走る）から 呼ぶ。
 *  使い方：node scripts/mon-wo-ireru.mjs            ... 入れる（もう 同じ 包みなら 何も しない）
 *          node scripts/mon-wo-ireru.mjs --check    ... 入って いるか だけ 見る（無い・違う は exit 1）
 *          node scripts/mon-wo-ireru.mjs --self-test ... 一時の repo で「作業木を 作った 直後に 門が 走る」を 数える
 *  門の 外（直さない）：--no-verify・GitHub の 画面での 編集・npm install を しない 新しい 複製（CI の kinshi が 最後の 網）。
 */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync, spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

export const 印 = '# exally-mon-tsutsumi v1（scripts/mon-wo-ireru.mjs が 置いた 包み）';
export const 包み = [
  '#!/bin/sh',
  印,
  '# その 作業木の .githooks/pre-push（追跡物）を 呼ぶ。無ければ 押さない。',
  'top=$(git rev-parse --show-toplevel 2>/dev/null) || { echo "★門：作業木が 分からない＝押さない★" >&2; exit 1; }',
  'if [ -f "$top/.githooks/pre-push" ]; then exec sh "$top/.githooks/pre-push" "$@"; fi',
  'echo "★門の 本体（.githooks/pre-push）が この 作業木に 無い＝押さない（新しい 枝に してから 押す）★" >&2',
  'exit 1',
  '',
].join('\n');

function 共有のhooks(cwd) {
  const env = { ...process.env };
  const d = execFileSync('git', ['rev-parse', '--git-common-dir'], { cwd, encoding: 'utf8', env }).trim();
  return path.join(path.resolve(cwd, d), 'hooks');
}

export function 入れる(cwd, { check = false, 日 = new Date().toISOString().slice(0, 10) } = {}) {
  const dir = 共有のhooks(cwd);
  const f = path.join(dir, 'pre-push');
  const 今 = fs.existsSync(f) ? fs.readFileSync(f, 'utf8') : null;
  if (今 === 包み) return { code: 0, 言う: '門は 入って いる（' + f + '）' };
  if (check) return { code: 1, 言う: '★門が 入って いない★（' + (今 === null ? '無い' : '別の 物') + '）＝node scripts/mon-wo-ireru.mjs' };
  fs.mkdirSync(dir, { recursive: true });
  let 控え = '';
  if (今 !== null && !今.includes(印)) {
    控え = f + '.mae-' + 日;
    if (!fs.existsSync(控え)) fs.copyFileSync(f, 控え);
  }
  fs.writeFileSync(f, 包み);
  try { fs.chmodSync(f, 0o755); } catch { /* Windows は 見ない */ }
  return { code: 0, 言う: '門を 入れた（' + f + '）' + (控え ? '・前の 物は ' + path.basename(控え) + ' に 控えた' : '') };
}

/* ---------- 自己確認（一時の repo だけ。★GIT_* を 外す★＝作業木から 呼ばれても 主の .git を 触らない） ---------- */
function selfTest() {
  const env = {};
  for (const [k, v] of Object.entries(process.env)) if (!k.startsWith('GIT_')) env[k] = v;
  const T0 = fs.mkdtempSync(path.join(os.tmpdir(), 'mon-wo-ireru-'));
  const g = (cwd, ...a) => spawnSync('git', ['-c', 'user.email=1+t@users.noreply.github.com', '-c', 'user.name=t', '-c', 'init.defaultBranch=main', ...a], { cwd, env, encoding: 'utf8' });
  let pass = 0, fail = 0;
  const T = (n, ok, why = '') => { if (ok) { pass++; console.log('  ✓ ' + n); } else { fail++; console.log('  ✗ ' + n + (why ? '（' + why + '）' : '')); } };
  try {
    const 遠く = path.join(T0, 'tooku.git'), 主 = path.join(T0, 'omo'), 木 = path.join(T0, 'ki2');
    g(T0, 'init', '-q', '--bare', 遠く);
    g(T0, 'init', '-q', 主);
    /* 本体の 代わり：印を 書いて 止める（7）＝呼ばれたか を 数える */
    fs.mkdirSync(path.join(主, '.githooks'));
    fs.writeFileSync(path.join(主, '.githooks', 'pre-push'), '#!/bin/sh\necho "$(pwd)" > "$(git rev-parse --show-toplevel)/../yobareta-$(basename "$(git rev-parse --show-toplevel)")"\nexit 7\n');
    fs.writeFileSync(path.join(主, 'a.txt'), 'a\n');
    g(主, 'add', '-A'); g(主, 'commit', '-qm', 'a');
    g(主, 'remote', 'add', 'origin', 遠く);
    const 前 = path.join(共有のhooks(主), 'pre-push');
    fs.writeFileSync(前, '#!/bin/sh\nexit 0\n');   /* 古い 門（10-11 の 様な 物） */

    /* ⑴ 入れる 前＝本体は 呼ばれない（今の 穴の 写し） */
    let r = g(主, 'push', '-q', 'origin', 'HEAD:main');
    T('入れる 前は 本体が 呼ばれない（穴の 写し＝押せて しまう）', r.status === 0 && !fs.existsSync(path.join(T0, 'yobareta-omo')), 'exit ' + r.status);

    /* ⑵ 入れる・前の 物を 控える・2回目は 同じ */
    const a = 入れる(主, { 日: 'T' });
    T('入れると 包みが 置かれる', fs.readFileSync(前, 'utf8') === 包み, a.言う);
    T('前の 門は 控えに 残る（消さない）', fs.existsSync(前 + '.mae-T') && fs.readFileSync(前 + '.mae-T', 'utf8').includes('exit 0'));
    T('--check は 緑', 入れる(主, { check: true }).code === 0);

    /* ⑶ 作業木を 作った 直後＝何も せずに 門が 走る（本体が 7 で 止める） */
    g(主, 'worktree', 'add', '-q', '-b', 'eda2', 木);
    fs.writeFileSync(path.join(木, 'b.txt'), 'b\n'); g(木, 'add', '-A'); g(木, 'commit', '-qm', 'b');
    r = g(木, 'push', '-q', 'origin', 'HEAD:main');
    T('★作業木を 作った 直後の 押しで その 木の .githooks/pre-push が 走り 止める★', r.status !== 0 && fs.existsSync(path.join(T0, 'yobareta-ki2')), 'exit ' + r.status);
    r = g(主, 'push', '-q', 'origin', 'HEAD:main');
    T('主の 木の 押しでも 走る', r.status !== 0 && fs.existsSync(path.join(T0, 'yobareta-omo')), 'exit ' + r.status);

    /* ⑷ 本体が 無い 作業木（古い 枝）からは 押さない */
    fs.rmSync(path.join(木, '.githooks'), { recursive: true, force: true });
    r = g(木, 'push', '-q', 'origin', 'HEAD:main');
    T('本体の 無い 作業木からは 押さない（黙って 通さない）', r.status !== 0 && /門の 本体/.test(r.stderr), 'exit ' + r.status);

    /* ⑸ 壊すと 赤：包みが 本体を 呼ばない 形なら ⑶ が 通る＝見張りが 空振り しない */
    fs.writeFileSync(前, '#!/bin/sh\nexit 0\n');
    T('--check は 別の 物を 赤に する', 入れる(主, { check: true }).code === 1);
    fs.rmSync(path.join(T0, 'yobareta-omo'), { force: true });
    r = g(主, 'push', '-q', 'origin', 'HEAD:refs/heads/x2');
    T('壊した 包みでは 本体が 呼ばれない（⑶ の 赤が 本物）', r.status === 0 && !fs.existsSync(path.join(T0, 'yobareta-omo')), 'exit ' + r.status);
  } finally {
    try { fs.rmSync(T0, { recursive: true, force: true }); } catch { /* 残っても 一時 */ }
  }
  console.log('mon-wo-ireru: ' + pass + ' 緑 / ' + fail + ' 赤');
  console.log('自己確認: ' + pass + '/' + (pass + fail));
  return fail || pass === 0 ? 1 : 0;
}

const SELF = fileURLToPath(import.meta.url);
if (process.argv[1] && path.resolve(process.argv[1]) === SELF) {
  if (process.argv.includes('--self-test')) process.exit(selfTest());
  if (process.env.CI) { console.log('CI では 入れない（門は 手元の 押しの 為）'); process.exit(0); }
  if (process.env.VERCEL) { console.log('配信の 組み立てでは 入れない'); process.exit(0); }
  let r;
  try { r = 入れる(process.cwd(), { check: process.argv.includes('--check') }); }
  catch (e) { r = { code: process.argv.includes('--check') ? 1 : 0, 言う: '★git の 木で ない＝門を 入れられない（npm install は 止めない）★' }; }
  console.log(r.言う);
  process.exit(r.code);
}
