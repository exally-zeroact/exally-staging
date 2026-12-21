/* shard.cjs — ★試験の 名簿を 測った 時間で N 本の 脚に 割る★（2026-12-21 CI-WARI・コンサル「時間かかりすぎ」）
 *
 *  ★なぜ★ テスト線の 1押しが 約45分＝CI の「Exally tests」1段が 43分・WebKit も 48分（測った run 50732697672／50732697717）。
 *    1本の job で 全部を 順に 回していた。⇒ matrix の 脚に 割って 並べて 回す（試験は 1本も 減らさない）。
 *  ★割り方★ 重い 順に 1本ずつ、今 一番 軽い 脚へ 入れる（LPT・同じ 名簿なら 毎回 同じ 割り）。
 *    重さ＝scripts/shard-weights.json（CI の 記録から 測った 秒）。無い 札＝10秒・「--part=i/N」の 札＝親の 秒 ÷ N。
 *    重さは 釣り合いにしか 使わない＝古くても 抜けは 出ない（抜け・重なりは tests/shard-cover.test.mjs が 数える）。
 *  ★使い方★ 環境 EXALLY_SHARD="i/N"（無い 時は 割らない＝手元は 今まで 通り 全部）。
 */
'use strict';
const fs = require('fs');
const path = require('path');

function 札の名(f) { return (Array.isArray(f) ? f : [f]).filter(function (x) { return x !== null && x !== undefined; }).join(' '); }

function 重さ表(どこ) {
  const 表 = JSON.parse(fs.readFileSync(path.join(__dirname, 'shard-weights.json'), 'utf8'));
  if (!表[どこ]) throw new Error('shard-weights.json に ' + どこ + ' が 無い');
  return 表[どこ];
}
function 重さ(名, 表) {
  if (Object.prototype.hasOwnProperty.call(表, 名)) return 表[名];
  const m = /^(.*) --part=(\d+)\/(\d+)$/.exec(名);
  if (m && Object.prototype.hasOwnProperty.call(表, m[1])) return 表[m[1]] / Number(m[3]);
  return 10;
}
/** 名簿 → N 本の 脚（各 脚は 名簿の 元の 順の 番号の 並び） */
function 割る(名簿, N, 表) {
  const 並び = 名簿.map(function (f, i) { return { i: i, 名: 札の名(f), w: 重さ(札の名(f), 表) }; });
  並び.sort(function (a, b) { return (b.w - a.w) || (a.i - b.i); });
  const 脚 = []; for (let k = 0; k < N; k++) 脚.push({ 計: 0, 番: [] });
  for (const x of 並び) {
    let 軽 = 0; for (let k = 1; k < N; k++) if (脚[k].計 < 脚[軽].計) 軽 = k;
    脚[軽].計 += x.w; 脚[軽].番.push(x.i);
  }
  脚.forEach(function (l) { l.番.sort(function (a, b) { return a - b; }); });
  return 脚;
}
/** "i/N" を 読む（無い・空＝null）。形が 違えば 投げる（黙って 全部や 0本に しない） */
function 割りを読む(字) {
  if (字 === undefined || 字 === null || 字 === '') return null;
  const m = /^(\d+)\/(\d+)$/.exec(String(字).trim());
  if (!m || +m[1] < 1 || +m[1] > +m[2]) throw new Error('EXALLY_SHARD の 形が 違う: ' + 字 + '（i/N・1≦i≦N）');
  return { i: +m[1], N: +m[2] };
}
/** 環境の 割りで 名簿を 絞る。割り 無し＝そのまま */
function 絞る(名簿, どこ, 字) {
  const 割り = 割りを読む(字 === undefined ? process.env.EXALLY_SHARD : 字);
  if (!割り) return { 名簿: 名簿, 印: '' };
  const 脚 = 割る(名簿, 割り.N, 重さ表(どこ))[割り.i - 1];
  return { 名簿: 脚.番.map(function (k) { return 名簿[k]; }),
    印: '★割り ' + 割り.i + '/' + 割り.N + '★ ' + 脚.番.length + '本／全 ' + 名簿.length + '本（見込み ' + Math.round(脚.計) + '秒）' };
}
module.exports = { 札の名, 重さ表, 重さ, 割る, 割りを読む, 絞る };
