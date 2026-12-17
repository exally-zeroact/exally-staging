/* ayamari-teisuu.js — ★定数の 誤り（#N/A などを 値として 持つ マス）の 一覧は ここ 1か所★（2026-12-17）
 *
 * ★なぜ 要るか★
 *   Excel の マスは 式で なくても 誤りを 値として 持てます（=VLOOKUP の #N/A を 値で 貼る・#N/A と 打つ）。
 *   前は 保存の 道が '#' で 始まる 値を 1つも 書かず（js/book-open.js changedCells）、
 *   並べ替えで 動いた #N/A の 先に ★元の 行の 値が 黙って 残り 同じ 金額が 2行★ に なりました。
 *   新しい 本（lib/grid-xlsx.js）は 字（t:'s'）で 書き、開き直すと 合計に 入りませんでした。
 *
 * ★一覧（Excel COM で 測った・errlit.ps1）★
 *   Excel が 打った字を 誤りの 定数に する のは 下の 7つ と #GETTING_DATA だけ（大文字小文字は 問わない）。
 *   #GETTING_DATA は 入れません＝計算の 借り物（HF）が 持てない・Excel でも 読み込み中だけの 物。
 *   #SPILL! #CALC! #FIELD! '#N/A ' '#NA' などは Excel でも ★字★。
 *   番号は Excel の 誤りの 番号（SheetJS の t:'e' の v）。
 *
 * ★使う 所★ js/book-open.js（保存）・開く・lib/shiki-hyou.js（台）・book.html toHFVal（HF）・lib/recipe.js（値だけ写す）・lib/grid-xlsx.js（新しい 本）・lib/hairanai.js（.xlsb で 入らない 数）
 * 守り: tests/ayamari-teisuu-hozon.test.mjs（保存）・tests/ayamari-teisuu-keisan.test.mjs（計算）
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.AyamariTeisuu = factory();
}(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var 番号表 = {
    '#NULL!': 0, '#DIV/0!': 7, '#VALUE!': 15, '#REF!': 23,
    '#NAME?': 29, '#NUM!': 36, '#N/A': 42
  };

  /** 誤りの 定数の 字なら 大文字の 形を、そうでなければ null */
  function 字(v) {
    if (typeof v !== 'string') return null;
    var u = v.toUpperCase();
    return Object.prototype.hasOwnProperty.call(番号表, u) ? u : null;
  }
  function 誤りの定数か(v) { return 字(v) !== null; }
  function 番号(v) { var u = 字(v); return u === null ? null : 番号表[u]; }

  /** ★マスが 誤りの 定数を 持つか★
   *  式（f が '=' 始まり）・溢れ先（_溢れ元）・ファイルの 字の マス（d字＝'#N/A を 字で 持つ）は 違う */
  function マスか(cell) {
    if (!cell) return false;
    if (typeof cell.f === 'string' && cell.f.charAt(0) === '=') return false;
    if (Object.prototype.hasOwnProperty.call(cell, '_溢れ元')) return false;
    if (cell.d字) return false;
    return 誤りの定数か(cell.v);
  }

  return { 字: 字, 誤りの定数か: 誤りの定数か, 番号: 番号, マスか: マスか };
}));
