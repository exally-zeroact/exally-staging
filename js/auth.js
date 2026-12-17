/* auth.js — ログイン(メール+パスワード/Supabase auth) ＋ 利用権ゲート。hub.js の後に読み込む。
 * Kyually(payslip-app/js/auth.js)と同じ流儀・同じ倉庫・★同じアカウント★＝1ログインで両方使える。
 * Supabase未設定(window.SUPA や supabase-js が無い)なら、ログイン画面を出したまま何もしない
 *   ＝中身を1バイトも出さない(未ログインでデータ画面を見せない)。
 */
(function (global) {
  'use strict';
  var hasSupa = !!(global.SUPA && global.SUPA.url && global.SUPA.key && global.supabase);

  /* ★鍵の間は ログインの窓（#loginOv）の外へ 何も入れない★（2026-11-14 穴9）
     鍵（body.exally-locked）は 中身を display:none で 隠すだけ＝隠れた欄・ボタンに focus が 残ると、
     キー・字・貼り付け・落とし物・押しが 板へ 入った（受け手は 名前を 変えて 何本も 付く＝数えて 門を 置くと 漏れる）。
     ⇒ ★入口1か所★＝window の capture（document の capture や 的の 受け手より 必ず 先）で 止める。
       ・止める＝stopImmediatePropagation（後の 受け手を 全部 止める）
       ・既定も 止めるのは 字・貼り付け・落とし物・押し だけ（key 系は 止めない＝Tab・F5・Ctrl+R は 効く）
       ・focus・blur・composition* は 止めない（鍵の時の 確定の 動きと 変換の 旗は 今のまま）
       ・hasSupa の 判じより 前に 付ける（接続設定が 無い 端末でも 鍵は 鍵） */
  var 鍵で止める型 = ['keydown', 'keyup', 'keypress', 'beforeinput', 'input', 'paste', 'cut', 'drop', 'dragover', 'dragenter',
    'click', 'dblclick', 'auxclick', 'contextmenu', 'change', 'submit', 'mousedown', 'pointerdown'];
  var 既定も止める型 = { beforeinput: 1, paste: 1, cut: 1, drop: 1, dragover: 1, click: 1, submit: 1, contextmenu: 1, dblclick: 1, auxclick: 1 };
  function 鍵の門(e) {
    var 止める;
    try {
      var b = document.body;
      if (!b || !b.classList.contains('exally-locked')) return;
      var lo = document.getElementById('loginOv');
      止める = !(lo && e.target && e.target.nodeType === 1 && lo.contains(e.target));
    } catch (err) { 止める = true; }   /* 判じが 転んだら 止める 側 */
    if (!止める) { ログインの窓に栓(lo); return; }
    e.stopImmediatePropagation();
    if (既定も止める型[e.type] && e.cancelable) e.preventDefault();
  }
  /* ★ログインの窓の 中の 事は 窓の 縁で 泡立ちを 止める★（9版の直し2・試験で 見つけた）
     窓の 中の 受け手（ログインの 欄・ボタン）は そのまま 走るが、そこから document・window の 受け手
     （板の 短縮キー onKD＝Enter で 選びを 動かす・Ctrl+V で 貼る 等／hub・台帳の click）へ 上がっていた。
     縁（#loginOv 自身の 泡立ちの 受け手）で stopPropagation＝上の 受け手の 数を 数えなくて よい。
     document の capture の 受け手（book の _リボンキー）は 縁より 先に 走る＝そちらは 自分で 鍵を 見る。 */
  function ログインの窓に栓(lo) {
    if (!lo || lo.__鍵の栓) return;
    lo.__鍵の栓 = true;
    鍵で止める型.forEach(function (t) {
      lo.addEventListener(t, function (e) {
        if (document.body && document.body.classList.contains('exally-locked')) e.stopPropagation();
      }, false);
    });
  }
  鍵で止める型.forEach(function (t) { global.addEventListener(t, 鍵の門, true); });
  global.__鍵で止める型 = 鍵で止める型.slice();   /* 試験が 表を 読む（書き換えても 門は 変わらない） */

  // ログイン画面は全アプリ共通の部品(js/exally-login.js)。見た目も文言もそこが一次情報。
  var LOGIN = null;
  var 出す待ち = false;      /* ★body が出来る前に show() が来た時の 預かり★ */
  var ov = null;
  function mountLogin(sbForLogin) {
    if (LOGIN) return LOGIN;
    /* ★body がまだ無い時に 作ると 落ちる★（実測 2026-08-28・司さんが iPhone と PC の両方で見た）
         TypeError: Cannot read properties of null (reading 'appendChild')
         ＝この <script> は <head> に在るので、読み込んだ時点では body が まだ無い。
       ★共通部品（js/exally-login.js）は 触らない★（全アプリの唯一の正）。
       ⇒ ★呼ぶ側で body を待つ★。待っている間に show() が来ても 覚えておいて 後で出す。 */
    if (!document.body) {
      document.addEventListener('DOMContentLoaded', function () {
        mountLogin(sbForLogin);
        if (出す待ち) { 出す待ち = false; show(); }
      });
      return null;
    }
    LOGIN = global.ExallyLogin.mount({
      app: 'ホーム',
      sb: sbForLogin,
      note: '売上管理・代行請求・給料明細も、同じメールとパスワードで入れます。',
      onLogin: function (user) { 再設定の窓 = false; afterLogin(user || null); }
    });
    ov = LOGIN.el;
    if (出す字) { LOGIN.error(出す字); 出す字 = ''; }   /* ★遅れて 作った 時も 訳の 字を 落とさない★（PWRESET） */
    return LOGIN;
  }

  function $(id) { return document.getElementById(id); }
  // ★中身(.app)はログインが済むまで hidden のまま＝未ログインで画面を見せない
  /* ★#app を持たない画面（book.html＝表そのもの）でも 中身を見せない★（2026-08-23）
     book.html は body の直下に25個の箱が並ぶ作りで、★丸ごと1つに包み直すと 表の高さの計算が崩れる★。
     だから ★body に印を付けて CSS で隠す★（包み直さない）。
     隠す1行は その画面の <style> に置く（[hidden] は class の display に負けるため）。 */
  function lockBody(on) {
    try { document.body.classList[on ? 'add' : 'remove']('exally-locked'); } catch (e) { /* 画面が無い時は何もしない */ }
  }
  /* ★body が まだ無い 時の 鍵の 予約★（2026-12-07 PWRESET・叩き直しの 止め）
     <head> で 読む 画面（book.html・mochikomi.html）では show() の 時に body が 無く、鍵（lockBody）が 黙って 空振りする。
     前は mount の 待ち（DOMContentLoaded）が 必ず 付いたので 後で 掛かったが、再設定の 印が 有る 時は mount を 遅らせる
     ＝★mount に 頼らず★ ここで DOMContentLoaded に 鍵を 予約する（間に hide() が 来たら 掛けない）。 */
  var 鍵の予約 = false, 予約の受け手 = false;
  function show() {
    /* ★まだ作れていない時は 覚えておく★＝出し忘れると 中身が 丸見えになる */
    if (!LOGIN) 出す待ち = true;
    if (LOGIN) LOGIN.show();
    var a = $('app'); if (a) a.hidden = true;
    lockBody(true);
    if (!document.body) {
      鍵の予約 = true;
      if (!予約の受け手) {
        予約の受け手 = true;
        document.addEventListener('DOMContentLoaded', function () {
          if (!鍵の予約) return;
          鍵の予約 = false;
          var b = $('app'); if (b) b.hidden = true;
          lockBody(true);
        });
      }
    }
  }
  function hide() { 鍵の予約 = false; if (LOGIN) LOGIN.hide(); var a = $('app'); if (a) a.hidden = false; lockBody(false); }

  /* ★パスワードの 再設定の リンクで 行き止まりに しない★（2026-12-07 PWRESET・テスト版で 本物の リンクを 開いて 測った）
     A. 普通の リンク＝supabase-js が URL から 先に セッションを 作る → 起動の getSession が「入っている」→ 中へ 入り、
        再設定の 窓が 隠れたまま（新しい パスワードを 決められない）。
     B. 期限切れ・使用済み・印だけ 残った（履歴・# が 落ちた）＝セッションが 無いのに 部品が 印だけで 再設定の 窓を 描く
        → 決めても 通らず 戻る 釦も 無い（読み直しても 同じ）。
     ⇒ ★URL は createClient の 前に 名前で 写す★（auth-js は 作る 中で # を 消す）。印が 有れば 読み込みで mount せず、
       getSession の 答えで 決める＝入っていれば 再設定の 窓／入っていなければ 印を 消して ログインの 窓＋訳の 字。
       ★他の タブを 奪わない★＝PASSWORD_RECOVERY の 合図では 窓を 開けない（auth-js が 全タブへ 流す）。
     共通部品 js/exally-login.js は 変えない（全アプリの 唯一の 正）。 */
  var 再設定の印 = false, 預かる字 = '', 出す字 = '', 再設定の窓 = false;
  var 使えない字 = 'このリンクは使えません（期限切れか使用済み）';
  var 再設定の使えない字 = 使えない字 + '。もう一度［パスワードを忘れた］から送ってください';
  function URLの引数() {
    var 名 = {};
    [String(location.search || '').replace(/^\?/, ''), String(location.hash || '').replace(/^#/, '')].forEach(function (q) {
      q.split('&').forEach(function (kv) {
        if (!kv) return;
        var i = kv.indexOf('='), k = i < 0 ? kv : kv.slice(0, i);
        try { k = decodeURIComponent(k); } catch (e) { /* そのまま */ }
        名[k] = i < 0 ? '' : kv.slice(i + 1);
      });
    });
    return 名;
  }
  var 消す名 = { pwreset: 1, error: 1, error_code: 1, error_description: 1 };
  function 印を消す(印を付ける) {
    try {
      var q = String(location.search || '').replace(/^\?/, '').split('&').filter(function (kv) {
        return kv && !消す名.hasOwnProperty(kv.split('=')[0]);
      });
      if (印を付ける) q.push('pwreset=1');
      history.replaceState(null, '', location.pathname + (q.length ? '?' + q.join('&') : ''));   /* # は 外す */
    } catch (e) { /* 消せなくても 先へ 進める */ }
  }
  function 字を出す(t) {
    if (!t) return;
    出す字 = t;
    if (LOGIN) { LOGIN.error(t); 出す字 = ''; }
  }
  (function 入口を写す() {
    var a = URLの引数(), 有る = function (k) { return Object.prototype.hasOwnProperty.call(a, k); };
    再設定の印 = a.pwreset === '1' || a.type === 'recovery';
    if (有る('error') || 有る('error_code') || 有る('error_description')) {
      預かる字 = 再設定の印 ? 再設定の使えない字 : 使えない字;
      再設定の印 = false;
      印を消す(false);
    }
  })();
  function msg(t, err) { if (err && LOGIN) LOGIN.error(t || ''); }
  function jpErr(s) {
    if (global.ExallyLogin) return global.ExallyLogin.friendly({ message: s });
    s = String(s || '');
    if (/Invalid login/i.test(s)) return 'メールかパスワードが違います';
    if (/already registered|User already/i.test(s)) return 'このメールは登録済みです。ログインしてください';
    if (/at least 6/i.test(s)) return 'パスワードは6文字以上にしてください';
    if (/valid email/i.test(s)) return 'メールアドレスの形式が正しくありません';
    if (/Failed to fetch|NetworkError/i.test(s)) return 'ネットに繋がりませんでした';
    return s;
  }

  var NG = function () {
    return Promise.resolve({ error: { message: '接続設定が読み込めませんでした' } });
  };
  if (!hasSupa) {
    if (再設定の印) 印を消す(false);   /* 接続の 無い 偽の 倉庫では 決められない＝再設定の 窓を 描かせない */
    mountLogin({ auth: { signInWithPassword: NG, signUp: NG } });
    show();
    msg('この端末では接続設定が読み込めませんでした', true);
    return;
  }

  var sb = global.supabase.createClient(global.SUPA.url, global.SUPA.key);
  /* ★4 事故止め（2026-08-25）★ AIの回数は ★人ごと★に数える。
     ★誰かを AIの窓口へ伝えるのに 入口が1本 要る★（同じ回線の人を まとめて1人にしないため）。
     ★出すのは この入れ物だけ★＝鍵や メールを 画面に置かない。 */
  global.Auth = global.Auth || {};
  global.Auth.sb = sb;
  if (再設定の印) show();   /* ★印が 有れば まだ 作らない★＝getSession の 答えで 窓を 決める（鍵は 先に） */
  else mountLogin(sb);
  var APP = 'suite';
  var curEmail = '';
  /* ★穴11（2026-11-14）★ このページの 本は 最初に 入った 人の 物＝今の人。
     前は ログインが 切れた後に 別の人が 入ると、鍵が 外れて 前の人の 板・取り消しの 控えが そのまま 見えた
     （本は 画面の 中だけに 在る＝作り直す 所が 無かった）。別の タブ・再設定の リンクで 切れずに 替わる 時も 同じ。
     ⇒ ★違う人なら 鍵を 掛けたまま 読み直す★（まっさらの 本で 入り直す）。★人が 分からない 時も 違う人に 倒す★。
     同じ人が 入り直した 時は 打った 物を 残す（切れただけで 仕事を 捨てない）。 */
  var 今の人 = '';
  var 再設定の人 = '';   /* ★再設定の 窓を 開けた 時の 人★（PWRESET・窓の 間に 別の人へ 替わったら 読み直す） */
  function 人の印(u) { return (u && (u.id || u.email)) || ''; }
  global.Auth.読み直す = global.Auth.読み直す || function () { location.reload(); };   /* 試験で 差し替える */
  function 読み直す() {
    show();                                   /* ★先に 鍵★＝読み直しが 終わるまで 前の人の 板を 見せない */
    global.Auth.読み直す();                   /* ★呼ぶ時に 引く★（試験で 差し替える） */
  }
  function 違う人() { if (今の人) 読み直す(); else show(); }

  // 利用権ゲート: 停止なら使わせない。取れなかった時は"締めない"(誤ロックで締め出さない)
  function gateCheck(sd) {
    if (!(sd && global.Access)) return Promise.resolve({ ok: true, reason: 'nogate' });
    return sd.entitlements.get(APP).then(function (acc) {
      if (!acc) return sd.entitlements.ensure(APP).then(function () { return { ok: true, reason: 'new' }; });
      return global.Access.accessState(acc);
    }).catch(function () { return { ok: true, reason: 'error' }; });
  }

  function showLock() {
    var m = (global.Access && global.Access.lockMessage) ? global.Access.lockMessage() : { title: 'このアカウントは現在ご利用いただけません', body: '' };
    ov.innerHTML = '<div class="login-card"><div class="login-logo">Exally <span>エクサリー</span></div>'
      + '<div class="login-mid" style="color:#92500A;font-weight:700">' + m.title + '</div>'
      + (m.body ? '<div class="login-note">' + m.body + '</div>' : '')
      + '<button class="login-btn login-btn-sub" style="margin-top:14px" id="auth-lock-out" type="button">別のアカウントでログイン</button></div>';
    show();
    var lo = $('auth-lock-out'); if (lo) lo.onclick = function () { sb.auth.signOut().then(function () { location.reload(); }); };
  }

  function showHeader() {
    var h = $('hd-user'); if (!h) return;
    // メールは1行で省略表示(誰で入っているか分かればよい)＋ログアウトは常に見える位置に
    h.innerHTML = '<span class="hd-mail" title="' + (curEmail || '') + '">' + (curEmail || '') + '</span>'
      + '<span class="hd-out" id="auth-logout">ログアウト</span>';
    var lo = $('auth-logout');
    if (lo) lo.onclick = function () { sb.auth.signOut().then(function () { location.reload(); }); };
  }

  function afterLogin(user) {
    var 印 = 人の印(user);
    if (!印) {
      /* ★人が 分からない（再設定の 窓は ok(null)）＝倉庫に 引き直して 決める・分からなければ 違う人★ */
      sb.auth.getSession().then(function (r) {
        var u = r && r.data && r.data.session && r.data.session.user;
        if (人の印(u)) afterLogin(u); else 違う人();
      }).catch(function () { 違う人(); });
      return;
    }
    if (今の人 && 印 !== 今の人) { 読み直す(); return; }
    今の人 = 印;
    curEmail = (user && user.email) || curEmail;
    if (!(global.Hub && global.Hub.attach)) { hide(); return; }
    global.Hub.attach(sb).then(function (sd) {
      return gateCheck(sd).then(function (gate) {
        if (gate && !gate.ok) { showLock(); return; }   // 停止アカウント=中身を触らせない
        hide();
        showHeader();
      });
    }).catch(function (e) { msg(jpErr(e && e.message), true); });
  }

  /* ★再設定の 印が 有る 時の 起こし方★ 入っていれば 再設定の 窓（中へは 入れない）／入っていなければ ログインの 窓＋訳の 字 */
  function 再設定で起こす(s) {
    if (s) {
      if (!/(^|[?&])pwreset=1(&|$)/.test(String(location.search || ''))) 印を消す(true);   /* # の type=recovery は auth-js が 消す＝部品が 見る 印を 戻す */
      再設定の窓 = true;
      再設定の人 = 人の印(s.user);
      mountLogin(sb);
      show();
    } else {
      印を消す(false);
      mountLogin(sb);
      show();
      字を出す(再設定の使えない字);
    }
  }
  // 起動時: セッションがあればそのまま、無ければログイン画面
  sb.auth.getSession().then(function (r) {
    var s = r && r.data && r.data.session;
    if (再設定の印) { 再設定で起こす(s); return; }
    if (s) afterLogin(s.user || null); else { show(); 字を出す(預かる字); }
  }).catch(function () {
    if (再設定の印) { 再設定で起こす(null); return; }
    show(); 字を出す(預かる字);
  });
  sb.auth.onAuthStateChange(function (_e, s) {
    if (!s) {
      /* ★再設定の 窓の 間に 切れた（別の タブで ログアウト）＝印を 消して 読み直す★（決められない 窓に 置き去りに しない） */
      if (再設定の窓) { 再設定の窓 = false; 印を消す(false); global.Auth.読み直す(); return; }
      show(); return;
    }
    /* ★切れずに 別の人へ 替わった（別の タブで 入った・再設定の リンク）＝鍵を 掛けて 読み直す★
       今の人が まだ 無い 時は 何もしない（1人目は afterLogin で 決める） */
    /* ★再設定の 窓の 間に 別の人へ 替わった（別の タブで 入った）＝その人の パスワードを 決めさせない・鍵の まま 読み直す★（PWRESET） */
    if (再設定の窓) {
      if (人の印(s.user) !== 再設定の人) { 再設定の窓 = false; 印を消す(false); 読み直す(); }
      return;
    }
    if (今の人 && 人の印(s.user) !== 今の人) 読み直す();
  });

})(window);
