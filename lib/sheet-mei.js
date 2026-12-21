/* sheet-mei.js — ★アプリが 作る シート名を Excel が 開ける 名に する（純関数）★（NAME-LEGAL A・2026-12-22・紙 sadame_exally_namelegal_a_v7）
 *
 *  ★Windows の Excel を COM で 動かして 測った★（tests/fixtures/sheet-mei/com-nl3〜8.txt・作り方 mk4〜8.cjs）
 *    ① 半角 と ★全角★ の : \ / ? * [ ] ： ＼ ／ ？ ＊ ［ ］ が 在ると 開けない ⇒ '・' に 替える（客の 字の 意味を 残す）
 *    ② 端の ' ／ 31字（UTF-16）を 越える ／ 'History' ⇒ 開けない
 *    ③ 同じ名 ＝ 大小（ß/SS ẞ/ß K/k Ω/ω）・合成と分解（データ é）・合字（Æ/AE ﬁ ﬆ þ/th）・SHY・ZWJ を ★区別しない★
 *       アクセント・全角半角・ひらがなとカタカナ・ZWSP・NBSP は 区別する
 *       ⇒ ★鍵は Excel より 広く 取る★（広すぎても (2) が 付くだけ。狭いと 開けない 本に なる）
 *    ④ U+0085・U+007F は 開くが Excel の 見せる 名が 変わる ⇒ 制御字は 落とす
 *  ★名には NFKC を かけない★（「①売上」「ｶﾞｽ代」を 客の 字の まま 残す）。NFKC は 鍵の 中だけ。
 *  ★型は 元の字だけ 持ち、使う 度に new RegExp★（/g の lastIndex を 持ち越さない）
 *  ★見張り★ tests/sheet-mei.test.mjs（--self-test で わざと 壊すと 赤）
 */
(function (root) {
  var 改行の字 = '[\\t\\r\\n\\u0085\\u2028\\u2029]';
  var 落とす字 = '[\\p{Cc}\\p{Cf}\\p{Cn}\\p{Co}\\p{Cs}\\p{Default_Ignorable_Code_Point}\\p{Emoji_Modifier}\\u0640]';
  var 禁じ字 = '[:\\\\/?*\\[\\]：＼／？＊［］]';
  var 逃がしの下線 = '_(?=x[0-9A-Fa-f]{4}_)';
  var 印 = '[\\p{Mn}\\p{Me}]';
  var 上限 = 31;

  function 名を洗う(s) {
    s = (s === undefined || s === null) ? '' : String(s);
    return s.replace(new RegExp(改行の字, 'g'), ' ')
      .replace(new RegExp(落とす字, 'gu'), '')
      .replace(new RegExp(禁じ字, 'g'), '・');
  }

  function 同じ名の鍵(s) {
    var t = 名を洗う(s).normalize('NFKC').normalize('NFD');
    t = t.replace(new RegExp(印, 'gu'), function (m) {
      return (m === '\u3099' || m === '\u309A') ? m : '';
    });
    t = t.toLowerCase().toUpperCase().toLowerCase();
    t = t.replace(/æ/g, 'ae').replace(/œ/g, 'oe').replace(/þ/g, 'th');
    return t.normalize('NFKC');
  }

  function 同じ名か(a, b) { return 同じ名の鍵(a) === 同じ名の鍵(b); }

  function 端のアポを剥がす(s) { return s.replace(/^'+/, '').replace(/'+$/, ''); }

  function 空か(s) { return 同じ名の鍵(s).replace(/\s/g, '') === ''; }

  /* 長さを 上限に 合わせて 切る（★サロゲートの 対を 割らない★） */
  function 切る(s, 長さ) {
    if (長さ < 0) 長さ = 0;
    if (s.length <= 長さ) return s;
    var t = s.slice(0, 長さ);
    var c = t.charCodeAt(t.length - 1);
    if (c >= 0xD800 && c <= 0xDBFF) t = t.slice(0, -1);
    return t;
  }

  function 取られているか(名, 在る名たち) {
    if (同じ名か(名, 'History')) return true;
    for (var i = 0; i < 在る名たち.length; i++) if (同じ名か(名, 在る名たち[i])) return true;
    return false;
  }

  /** 名 → Excel が 開ける・在る名たちと 重ならない 名 */
  function シート名を作る(名, 在る名たち) {
    在る名たち = 在る名たち || [];
    var 元 = 名を洗う(名).replace(new RegExp(逃がしの下線, 'gi'), '＿');
    元 = 端のアポを剥がす(元);
    if (空か(元)) 元 = 'シート';
    for (var n = 1; ; n++) {
      var 尾 = n === 1 ? '' : '(' + n + ')';
      var 頭 = 端のアポを剥がす(切る(元, 上限 - 尾.length));
      if (空か(頭)) 頭 = 'シート';
      var 候補 = 頭 + 尾;
      if (!取られているか(候補, 在る名たち)) return 候補;
    }
  }

  /** 名を 順に 決める（決めた 名も 次の 名の「在る名」に 入れる） */
  function 名たちを決める(元の名たち, 在る名たち) {
    var 在る = (在る名たち || []).slice(), 出 = [];
    for (var i = 0; i < 元の名たち.length; i++) {
      var 名 = シート名を作る(元の名たち[i], 在る);
      出.push(名);
      在る.push(名);
    }
    return 出;
  }

  var api = {
    名を洗う: 名を洗う, 同じ名の鍵: 同じ名の鍵, 同じ名か: 同じ名か,
    シート名を作る: シート名を作る, 名たちを決める: 名たちを決める,
    型: { 改行の字: 改行の字, 落とす字: 落とす字, 禁じ字: 禁じ字, 逃がしの下線: 逃がしの下線 }
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.SheetMei = api;
})(typeof window !== 'undefined' ? window : globalThis);
