/* exally-login.js — Exally 共通のログイン画面
 * ==================================================================
 * 全アプリ（売上管理・代行請求・給料明細…）で同じ見た目・同じ言い方にするための部品。
 * 画面の作りも文言もここが一次情報＝各アプリに書き写さない。
 *
 * 使い方:
 *   <script src="exally-login.js"></script>
 *   var LOGIN = ExallyLogin.mount({
 *     app: "売上管理",          // カードに出すアプリ名
 *     sb: SB,                   // supabase クライアント
 *     onLogin: function (user) {…}, // ログインできたら呼ばれる
 *   });
 *   LOGIN.show();  // ログイン画面を出す
 *   LOGIN.hide();  // 閉じる
 *   link: {token,email,url,key,dead,end,quit} を渡すと「新しいパスワードを決める」札で始まる（再設定メールのリンクから来た人）
 *
 * 出す要素のid（テストや他アプリからも触れるよう固定）:
 *   #loginOv / #loginEmail / #loginPass / #loginErr / #btnLogin / #btnSignup
 */
(function (root) {
  "use strict";

  var CSS_ID = "exally-login-css";
  var CSS = [
    ".login-ov{position:fixed;inset:0;background:#eef7f1;z-index:400;display:none;",
    "align-items:center;justify-content:center;overflow:auto;",
    "padding:24px 18px calc(24px + env(safe-area-inset-bottom));}",
    ".login-ov.open{display:flex;}",
    ".login-card{width:100%;max-width:380px;background:#ffffff;border:1px solid #d4eae0;",
    "border-radius:20px;box-shadow:0 6px 22px rgba(30,80,46,.10);padding:26px 20px 22px;",
    "text-align:center;box-sizing:border-box;}",
    ".login-logo{font-family:'DM Mono',ui-monospace,monospace;font-size:27px;letter-spacing:2px;",
    "color:#52b788;}",
    ".login-logo span{font-family:'Noto Sans JP',sans-serif;font-size:11px;letter-spacing:1px;",
    "color:#7aa08c;margin-left:6px;}",
    ".login-title{font-size:15px;font-weight:700;color:#2f5d45;margin:10px 0 2px;}",
    ".login-sub{font-size:12px;color:#7aa08c;margin-bottom:16px;overflow-wrap:anywhere;}",
    ".login-inp{width:100%;box-sizing:border-box;font-size:16px;padding:13px 14px;",
    "border:1px solid #d4eae0;border-radius:12px;background:#ffffff;color:#24422f;",
    "margin-bottom:10px;font-family:inherit;outline:none;-webkit-appearance:none;}",
    ".login-inp:focus{border-color:#52b788;}",
    /* ★パスワードを忘れた人の逃げ道★（これが無いと その人は 二度と自分のデータに入れない）
       押せる物なので色を付ける。★見た目は Exally の緑のまま★＝他アプリから持ってこない。 */
    ".login-forgot{background:none;border:0;padding:8px 4px 0;font-family:inherit;",
    "font-size:12px;color:#2f8f5b;text-decoration:underline;cursor:pointer;}",
    ".login-forgot:disabled{opacity:.55;}",
    ".login-err{min-height:18px;font-size:12px;color:#c0392b;margin-bottom:6px;white-space:pre-wrap;}",
    /* ログインと新規登録の間の案内。近い方（新規登録）に付いて見えるよう上を空けて下は詰める */
    ".login-mid{font-size:11.5px;color:#7aa08c;line-height:1.9;margin:16px 0 7px;word-break:keep-all;}",
    ".login-note{font-size:11px;color:#7aa08c;line-height:1.7;margin-top:14px;}",
    ".login-btn{width:100%;box-sizing:border-box;font-family:inherit;font-size:14px;",
    "font-weight:700;padding:14px 16px;border-radius:14px;cursor:pointer;border:1px solid transparent;}",
    ".login-btn-main{background:#2f8f5b;color:#ffffff;}",
    ".login-btn-sub{background:#eef7f1;color:#2f8f5b;border-color:#d4eae0;}",
    ".login-btn:disabled{opacity:.55;}",
    /* ★細い 画面（280px 幅）で パスワードの 欄の 字が 見切れる★（2026-12-08 測った：欄の 中 172px に「パスワード（6文字以上）」185px）
       ＝340px 以下だけ 外の 余白を 詰めて 欄の 中を 200px に する（字は 小さく しない・320px 以上は 今のまま） */
    "@media (max-width:340px){.login-ov{padding-left:10px;padding-right:10px;}",
    ".login-card{padding-left:14px;padding-right:14px;}}",
  ].join("");

  function injectCss() {
    if (document.getElementById(CSS_ID)) return;
    var st = document.createElement("style");
    st.id = CSS_ID;
    st.textContent = CSS;
    document.head.appendChild(st);
  }

  /* 再設定メールの 戻り先に 付ける 目印（# が 落ちた・期限切れの 時に「再設定で 来た」と 分かる＝読むのは js/auth.js） */
  var RESET_MARK = "pwreset=1";

  function esc(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  // 出す言葉は全アプリ共通。生のエラー文をそのまま見せない。
  function friendly(e) {
    var m = String((e && e.message) || e || "");
    if (/Invalid login credentials/i.test(m)) return "メールかパスワードが違います";
    if (/User already registered/i.test(m))
      return "そのメールはもう登録されています。ログインしてください";
    if (/Password should be at least/i.test(m)) return "パスワードは6文字以上にしてください";
    if (/Email not confirmed/i.test(m))
      return "メールの確認がまだです。届いたメールを開いてください";
    if (/Failed to fetch|NetworkError|fetch failed/i.test(m))
      return "つながりませんでした。電波を確かめてください";
    return m;
  }

  function mount(opt) {
    var o = opt || {};
    var sb = o.sb;
    injectCss();

    var ov = document.getElementById("loginOv");
    if (!ov) {
      ov = document.createElement("div");
      ov.className = "login-ov";
      ov.id = "loginOv";
      document.body.appendChild(ov);
    }
    /* ★画面は3枚（2026-08-23）★
         ①ログイン ②再設定メールを送った ③新しいパスワードを決める
       ★①の見た目は 1文字も変えていない★（②③を足しただけ） */
    function cardHTML() {
      return (
        '<div class="login-card">' +
        '<div class="login-logo">Exally <span>エクサリー</span></div>' +
        '<div class="login-title">' +
        esc(o.app || "") +
        "</div>" +
        '<div class="login-sub">メールでログイン</div>' +
        '<input class="login-inp" id="loginEmail" type="email" inputmode="email" ' +
        'autocomplete="email" placeholder="メールアドレス">' +
        '<input class="login-inp" id="loginPass" type="password" ' +
        'autocomplete="current-password" placeholder="パスワード（6文字以上）">' +
        '<div class="login-err" id="loginErr"></div>' +
        '<button class="login-btn login-btn-main" type="button" id="btnLogin">ログイン</button>' +
        // 折り返しの位置は自分で決める（機種任せだと語の途中で割れる）
        '<div class="login-mid">はじめての方は、メールとパスワードを<br>' +
        "入力してから新規登録ボタンを押して下さい</div>" +
        '<button class="login-btn login-btn-sub" type="button" id="btnSignup">新規登録</button>' +
        '<div class="login-note">' +
        esc(o.note || "一度ログインすれば、次からは自動で入れます。") +
        "</div>" +
        /* ★倉庫が resetPasswordForEmail を持つ時だけ 出す★
           ＝出来ない事のボタンを 見せない（押しても何も起きない物を 出さない） */
        (sb && sb.auth && sb.auth.resetPasswordForEmail
          ? '<div><button class="login-forgot" type="button" id="btnForgot">パスワードを忘れた</button></div>'
          : '') +
        "</div>"
      );
    }
    /* ★送った事だけを言う★＝「その住所が登録されているか」は言わない（当てられてしまう） */
    function sentHTML(email) {
      return '<div class="login-card" id="loginResetSent">' +
        '<div class="login-logo">Exally <span>エクサリー</span></div>' +
        '<div class="login-title">パスワードの再設定メールを送りました</div>' +
        '<div class="login-sub">' + esc(email) + '</div>' +
        '<div class="login-mid">このメールに届いた リンクを押すと<br>' +
        '新しいパスワードを決める画面が開きます。</div>' +
        '<button class="login-btn login-btn-sub" type="button" id="btnBackLogin">ログイン画面へ戻る</button>' +
        '<div class="login-note">メールが見つからない時は、迷惑メールの箱も見てください。</div>' +
        '</div>';
    }
    function resetHTML() {
      return '<div class="login-card" id="loginReset">' +
        '<div class="login-logo">Exally <span>エクサリー</span></div>' +
        '<div class="login-title">新しいパスワードを決める</div>' +
        '<div class="login-sub">' + (o.link.email ? esc(o.link.email) + "<br>" : "") + '6文字以上</div>' +
        '<input class="login-inp" id="loginNew" type="password" ' +
        'autocomplete="new-password" placeholder="新しいパスワード">' +
        '<div class="login-err" id="loginResetErr"></div>' +
        '<button class="login-btn login-btn-main" type="button" id="btnSetPass">これにする</button>' +
        '<button class="login-btn login-btn-sub" style="margin-top:10px" type="button" id="btnQuitReset">やめる</button>' +
        '</div>';
    }

    var $ = function (id) {
      return document.getElementById(id);
    };
    /* ★画面は3枚 在る（ログイン／送った／決める）★＝どの箱も 無い事が有る。
       ★無い箱に書こうとして 落ちると そこで行き止まり★（実際 決めた直後に落ちた・2026-08-23 検査で発見） */
    function err(msg, good) {
      var e = $("loginErr");
      if (!e) return;
      e.textContent = msg || "";
      e.style.color = good ? "#2f8f5b" : "";
    }
    function busy(on) {
      var a = $("btnLogin"), b = $("btnSignup"), c = $("btnForgot");
      if (a) a.disabled = on;
      if (b) b.disabled = on;
      if (c) c.disabled = on;
    }
    function ok(user) {
      err("");
      var pw = $("loginPass"); if (pw) pw.value = "";   /* ★決める画面には この箱が無い★ */
      hide();
      if (o.onLogin) o.onLogin(user);
    }
    function show() {
      ov.classList.add("open");
    }
    function hide() {
      ov.classList.remove("open");
    }

    async function login() {
      var email = $("loginEmail").value.trim();
      var pass = $("loginPass").value;
      if (!email || !pass) {
        err("メールとパスワードを入れてください");
        return;
      }
      err("");
      busy(true);
      var r = await sb.auth.signInWithPassword({ email: email, password: pass });
      busy(false);
      if (r.error) {
        err(friendly(r.error));
        return;
      }
      ok(r.data.user);
    }

    async function signup() {
      var email = $("loginEmail").value.trim();
      var pass = $("loginPass").value;
      if (!email || pass.length < 6) {
        err("メールと、6文字以上のパスワードを入れてください");
        return;
      }
      err("");
      busy(true);
      var r = await sb.auth.signUp({ email: email, password: pass });
      if (r.error) {
        busy(false);
        err(friendly(r.error));
        return;
      }
      // メール確認オフのときは、登録の直後にそのまま入れる
      if (r.data.session) {
        busy(false);
        ok(r.data.user);
        return;
      }
      var li = await sb.auth.signInWithPassword({ email: email, password: pass });
      busy(false);
      if (li.error) {
        err("登録できました。そのままログインしてください");
        return;
      }
      ok(li.data.user);
    }

    /* ★パスワードを忘れた（2026-08-23）★
       独自SMTPが入って ★メールが本当に届くようになった★ので 逃げ道を作る。
       これが無いと ★忘れた人は 二度と自分のデータに入れない★（気づけないまま行き止まり）。 */
    async function forgot() {
      var email = $("loginEmail").value.trim();
      if (!email) { err("メールアドレスを入れてから押してください"); return; }
      err("");
      busy(true);
      /* ★戻り先に 自分で目印を付ける★＝Supabase の付け方（# か ? か type=recovery）が
         版で変わっても こちらで拾えるようにする。
         ★このURLは倉庫の「戻ってよい一覧」に入っていないと弾かれる★（exally.vercel.app は登録済） */
      var back = location.origin + location.pathname + "?" + RESET_MARK;
      var r = await sb.auth.resetPasswordForEmail(email, { redirectTo: back });
      busy(false);
      if (r && r.error) { err(friendly(r.error)); return; }
      showResetSent(email);
    }

    /* ★リンクの 券で 直に 1回だけ 送る★（2026-12-25）＝sb.auth.updateUser は「今 入っている 人」の 券で 送る
       ＝別の タブで 入った 別の 人の パスワードが 変わる。ここでは 誰も ログインさせない・今 入っている 人に 触らない。
       返り: "ok"＝決まった ／ "dead"＝リンクが 切れた ／ ほか＝札に 出す 字 */
    function sendNewPass(pw) {
      var stop = new AbortController();
      var timer = setTimeout(function () { stop.abort(); }, 30000);
      return fetch(o.link.url + "/auth/v1/user", {
        method: "PUT",
        headers: { "Content-Type": "application/json", apikey: o.link.key, Authorization: "Bearer " + o.link.token },
        body: JSON.stringify({ password: pw }),
        signal: stop.signal,
      }).then(function (r) {
        if (r.ok) return "ok";
        if (r.status === 401 || r.status === 403) return "dead";
        if (r.status === 429 || r.status >= 500) return friendly("Failed to fetch");
        return r.json().then(function (j) {
          /* 前と 同じ 字＝もう その パスワードに なっている（返事だけ 失われて 押し直した 時） */
          if (r.status === 422 && j.error_code === "same_password") return "ok";
          return friendly({ message: j.msg || j.message }) || "決められませんでした。別のパスワードにしてください";
        });
      }).catch(function () { return friendly("Failed to fetch"); })
        .then(function (x) { clearTimeout(timer); return x; });
    }
    async function setNewPass() {
      if ($("btnSetPass").disabled) return;   /* ★送る 間の Enter も 止める★（釦は 押せないが 欄の Enter は 届く） */
      var pw = $("loginNew").value;
      if (!pw || pw.length < 6) { $("loginResetErr").textContent = "6文字以上で決めてください"; return; }
      $("loginResetErr").textContent = "";
      $("btnSetPass").disabled = $("btnQuitReset").disabled = true;
      var r = await sendNewPass(pw);
      $("btnSetPass").disabled = $("btnQuitReset").disabled = false;
      if (r !== "ok" && r !== "dead") { $("loginResetErr").textContent = r; return; }
      o.link.end();
      showLoginForm();
      $("loginEmail").value = o.link.email;
      if (r === "ok") err("パスワードを決めました。\n新しいパスワードで入ってください", true);
      else err(o.link.dead);
    }

    function showLoginForm() { ov.innerHTML = cardHTML(); bindCard(); }
    function showResetSent(email) {
      ov.innerHTML = sentHTML(email);
      $("btnBackLogin").onclick = showLoginForm;
    }
    function showResetForm() { ov.innerHTML = resetHTML(); bindReset(); }

    function bindCard() {
      $("btnLogin").onclick = login;
      $("btnSignup").onclick = signup;
      if ($("btnForgot")) $("btnForgot").onclick = forgot;
      $("loginPass").onkeydown = function (ev) { if (ev.key === "Enter") login(); };
    }
    function bindReset() {
      $("btnSetPass").onclick = setNewPass;
      $("btnQuitReset").onclick = o.link.quit;
      $("loginNew").onkeydown = function (ev) { if (ev.key === "Enter") setNewPass(); };
    }

    /* ★再設定の リンクの 券が 在る 時だけ「決める画面」★＝印や Supabase の 合図だけでは 出さない
       （合図は 全タブへ 流れる＝別の タブに 札が 残り、後から 入った 人の パスワードが 変わった・2026-12-25） */
    if (o.link) showResetForm();
    else showLoginForm();

    return { show: show, hide: hide, error: err, el: ov };
  }

  root.ExallyLogin = { mount: mount, friendly: friendly };
})(typeof window !== "undefined" ? window : this);
