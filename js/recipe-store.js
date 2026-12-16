/* recipe-store.js — ★覚えた手順（レシピ）の置き場＝倉庫（会社の物）★
 *
 *  ★決まり（司さん 2026-08-22／指示役 08-26・08-27）★
 *    ・★覚えるのは「手順」だけ★＝客の中身（見本の行・金額）は 1つも 置かない。
 *      ＝倉庫が漏れても 客の数字は 出ない。lib/recipe.js の レシピを作る が 見本を落としている。
 *    ・★倉庫に置く★＝端末を変えても 残る（競合は 客のブラウザの中だけ＝端末を変えると消える）。
 *    ・★本人の物だけ 見える★＝RLS（倉庫の側で 締める）。
 *    ・★倉庫が使えない時も 画面は動く★（その時だけ この画面の中に持つ＝消える事は 客に言う）。
 *
 *  ★向き先は js/supa-config.js だけが持つ★（この画面は 名前を持たない）
 */
(function (root) {
  'use strict';

  var 部屋 = 'exally';
  var 表 = 'recipe';
  var 仮置き = [];              /* ★倉庫が使えない時の 逃げ場（この画面を閉じると消える）★ */
  var 倉庫が使えるか = null;    /* null=まだ分からない（★0件・異常なしにしない★） */

  function つなぎ() {
    var SUPA = root.SUPA;
    if (!SUPA || !SUPA.url || !SUPA.key) return null;
    var sb = (root.Auth && root.Auth.sb) || null;
    if (!sb) return null;
    return { url: String(SUPA.url).replace(/\/+$/, ''), key: SUPA.key, sb: sb };
  }

  function 頭(つ, tk, 足す) {
    var h = {
      apikey: つ.key,
      'Accept-Profile': 部屋,
      'Content-Profile': 部屋,
      'Content-Type': 'application/json',
    };
    if (tk) h.Authorization = 'Bearer ' + tk;
    for (var k in (足す || {})) if (Object.prototype.hasOwnProperty.call(足す, k)) h[k] = 足す[k];
    return h;
  }

  function 合言葉(つ) {
    return つ.sb.auth.getSession().then(function (r) {
      return (r && r.data && r.data.session && r.data.session.access_token) || null;
    }).catch(function () { return null; });
  }

  function 物にする(レシピ) {
    /* ★12-17★ itsu は 送らない＝倉庫の now()（端末の時計を 信じない）。名前は lib/recipe.js の レシピを作る が 落とした形 */
    return {
      na: String(レシピ.名 || ''),
      tanomi: String(レシピ.頼み || ''),
      shimon: String(レシピ.指紋 || ''),
      yoyaku: レシピ.要約 || {},      /* ★列の名前と並びだけ（見本は入っていない）★ */
      tejun: レシピ.手順 || [],
    };
  }
  function 直す(r) {
    return {
      いつ: r.itsu,
      名: r.na,
      頼み: r.tanomi,
      指紋: r.shimon,
      要約: r.yoyaku || {},
      手順: r.tejun || [],
    };
  }

  /** ★1本 覚える★（倉庫が駄目でも 画面は止めない・その時は この画面の中に持つ） */
  function 覚える(レシピ) {
    var 物 = 物にする(レシピ);
    var つ = つなぎ();
    if (!つ) { 仮置き.push(物); 倉庫が使えるか = false; return Promise.resolve(false); }
    return 合言葉(つ).then(function (tk) {
      if (!tk) { 仮置き.push(物); 倉庫が使えるか = false; return false; }
      return fetch(つ.url + '/rest/v1/' + 表, {
        method: 'POST',
        headers: 頭(つ, tk, { Prefer: 'return=minimal' }),
        body: JSON.stringify(物),
      }).then(function (res) {
        倉庫が使えるか = !!res.ok;
        if (!res.ok) 仮置き.push(物);
        return !!res.ok;
      });
    }).catch(function () { 仮置き.push(物); 倉庫が使えるか = false; return false; });
  }

  /** ★覚えた物を 全部 読む★（★倉庫が読めない事は 隠さない★）
   *  ★12-16 直した★ 前は 新しい200件だけ 読んで 黙って 切っていた
   *    ＝古い手順が 当たらず ★0円で済む物に AIを また 使っていた★。
   *  ⇒ ①500件ずつ ★空の頁が 来るまで★ 読む（サーバの上限に 頼らない）
   *    ②並びは itsu.desc,id.desc（同じ時刻でも 頁の境目で 割れない）
   *    ③1頁ごとに 時間切れ（既定10秒）＝返事が来ないまま 止まり続けない
   *    ④★読めた か どうかを 状態で 返す★（画面は 読めない時に 黙って AIを呼ばない）
   *  状態：'ok'／'切れた'（40頁＝2万件で 止めた）／'ログインなし'／
   *        '表なし'（404 かつ code が PGRST205 の時だけ＝今の本番）／
   *        'ログイン切れ'（401 かつ PGRST301〜303）／'読めない'（それ以外の 全部）
   *  ★reject しない★（どの道も 中で 受ける）
   *  @returns {Promise<{レシピたち:Array, 状態:string, 倉庫:boolean}>}
   */
  var 状態 = Object.freeze({ ok: 'ok', 切れた: '切れた', ログインなし: 'ログインなし', 表なし: '表なし', ログイン切れ: 'ログイン切れ', 読めない: '読めない' });
  var 一頁 = 500, 最大頁 = 40;
  function 時間切れつき(u, 頭たち, 秒) {
    var AC = (typeof AbortController !== 'undefined') ? new AbortController() : null;
    var 札 = null;
    var 切れ = new Promise(function (_, ng) {
      札 = setTimeout(function () { if (AC) { try { AC.abort(); } catch (e) { /* 止められなくても 下で 切れにする */ } } ng(new Error('時間切れ')); }, 秒 * 1000);
    });
    /* ★返事の中身を 読む所まで 同じ 時間切れの中★（頭だけ来て 中身が来ない時も 止まらない） */
    var 取る = fetch(u, AC ? { headers: 頭たち, signal: AC.signal } : { headers: 頭たち }).then(function (res) {
      return res.text().then(function (t) {
        var j = null;
        try { j = t ? JSON.parse(t) : null; } catch (e) { j = undefined; }
        return { status: res.status, ok: !!res.ok, j: j };
      });
    });
    return Promise.race([取る, 切れ]).then(function (r) { clearTimeout(札); return r; },
      function (e) { clearTimeout(札); throw e; });
  }
  function 覚えた物(opt) {
    opt = opt || {};
    var 秒 = Number(opt.待つ秒) > 0 ? Number(opt.待つ秒) : 10;
    var 仮 = 仮置き.map(直す);
    var 返す = function (行, st) {
      倉庫が使えるか = (st === 状態.ok || st === 状態.切れた);
      return { レシピたち: 行.concat(仮), 状態: st, 倉庫: 倉庫が使えるか };
    };
    var つ;
    try { つ = つなぎ(); } catch (e) { return Promise.resolve(返す([], 状態.読めない)); }
    if (!つ) return Promise.resolve(返す([], 状態.ログインなし));
    return 合言葉(つ).then(function (tk) {
      if (!tk) return 返す([], 状態.ログインなし);
      var 読んだ = [];
      var 次 = function (k) {
        if (k >= 最大頁) return 返す(読んだ, 状態.切れた);
        var u = つ.url + '/rest/v1/' + 表 + '?select=*&order=itsu.desc,id.desc&limit=' + 一頁 + '&offset=' + (k * 一頁);
        return 時間切れつき(u, 頭(つ, tk), 秒).then(function (r) {
          if (!r.ok) {
            var code = r.j && typeof r.j === 'object' ? String(r.j.code || '') : '';
            /* ★12-16 測った★ 無い表＝404 PGRST205（テスト線・本番 とも）。42P01 は 測っていない＝表なしにしない */
            if (r.status === 404 && code === 'PGRST205') return 返す(読んだ, 状態.表なし);
            /* ★401 でも 42501（権限）は 期限切れではない★＝合言葉（JWT）の 切れ・壊れ だけ ログイン切れ */
            if (r.status === 401 && /^PGRST30[123]$/.test(code)) return 返す(読んだ, 状態.ログイン切れ);
            return 返す(読んだ, 状態.読めない);
          }
          if (!Array.isArray(r.j)) return 返す(読んだ, 状態.読めない);
          if (!r.j.length) return 返す(読んだ, 状態.ok);
          読んだ = 読んだ.concat(r.j.map(直す));
          return 次(k + 1);
        }, function () { return 返す(読んだ, 状態.読めない); });   /* ★時間切れ・通信切れでも 読めた分は 捨てない★ */
      };
      return 次(0);
    }).catch(function () { return 返す([], 状態.読めない); });
  }

  var api = {
    状態: 状態,
    覚える: 覚える,
    覚えた物: 覚えた物,
    倉庫が使えるか: function () { return 倉庫が使えるか; },
    __仮置き: function () { return 仮置き; },
    __空にする: function () { 仮置き = []; 倉庫が使えるか = null; },
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.RecipeStore = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
