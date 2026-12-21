/* clip-text.js — ★写した時に OS の クリップボードへ 書く 字（純関数）★（KIERU-2b-2x-b1・2026-12-21・紙 sadame_exally_kieru2b2x_b1）
 *
 *  ★実Excel 16 を COM で 動かして 測った 真値★（Range.Copy の 後の text/plain）
 *    ① 字は ★画面の 字★（書式の 付いた 字・ゼロを 隠す 板は ''・数式を 表示中は 式）。★幅は 見ない★
 *       （細い 列で 0.33・1235・#### と 出ていても 写すのは 0.333333333・1234.5・2026/12/21）＝作るのは 呼ぶ側（画面の字）
 *    ② 範囲は ★左上から 使った範囲の 終わりまで★（始まりは 削らない）。1行・1列は 必ず 残す
 *         A1:E6（使った B2:C3）→ 3行×3列（A1 から）／ D5:E6 → "\r\n"／ E2:F3 → "\r\n\r\n"／ B5:C6 → "\t\r\n"
 *    ③ ★隠れた 行・列は 入れない★（手で 隠した・絞り込み・列）。全部 隠れて いたら "\r\n"
 *    ④ マスの 中に タブ・改行（\r か \n）が 在る 時だけ 両端を " で 包み、中の " は "" に する（'say "hi"'・'"q' は そのまま）
 *       区切りは タブ・★行の 終わりは 必ず \r\n（最後の 行も）★
 *  ★見張り★ tests/clip-text.test.mjs（--self-test で わざと 壊すと 赤）
 */
(function (root) {
  function 包む(s) {
    s = (s === undefined || s === null) ? '' : String(s);
    if (/[\t\r\n]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
    return s;
  }
  /** o = { r1, c1, r2, c2, UR, UC, 行が見えるか(r), 列が見えるか(c), 字(r,c) }
   *  UR/UC＝使った範囲の 最後の 行・列（無い 板は -1）。 */
  function 作る(o) {
    var r2 = Math.max(o.r1, Math.min(o.r2, o.UR));
    var c2 = Math.max(o.c1, Math.min(o.c2, o.UC));
    var cols = [];
    for (var c = o.c1; c <= c2; c++) if (o.列が見えるか(c)) cols.push(c);
    var out = [];
    if (cols.length) {
      for (var r = o.r1; r <= r2; r++) {
        if (!o.行が見えるか(r)) continue;
        var f = [];
        for (var i = 0; i < cols.length; i++) f.push(包む(o.字(r, cols[i])));
        out.push(f.join('\t') + '\r\n');
      }
    }
    return out.length ? out.join('') : '\r\n';
  }
  var api = { 作る: 作る, 包む: 包む };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.ClipText = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
