/* ══ ★★c0i の 門（書けるか）★★（2026-12-22・紙 sadame_exally_c0i_b_v12 / a_v12 §1 canon）══
     開いた .xlsx の ファイルに 式の 無かった マスへ 打った 式を <f> で 書いて よいかを 決める（純粋な 関数・画面を 触らない）。
     ★許可表（W）に 無い 物は 全部 書かない★＝書かない 時は 今日 通り 答えだけ 書き、hairanai ①の5 が 数えて 言う。
     G1 関数と 引数の 数・形（S＝範囲の 無い 式／R＝範囲 か S／Ref＝番地 か 範囲だけ）
        範囲（A1:B3・A:A・1:1）は ★R か Ref の 引数 そのもの★ の 時だけ（演算子の 下・一番 上・( ) の 中・S は 不可）
     G2 シート名は 保存する 本に 在る 物（大小 無視）
     G3 HF validateFormula が 打った 字と canon の ★両方★ で true（N1）
     G5 長さ 8192・括弧の 深さ 64・字の 定数 255・引数 255
     G6 2つの 被演算子の 間の 空白は 不可（Excel では 交差・HF は #ERROR!＝hfsp.txt 11/11）
     G7 日付・時刻らしい 字の 定数は 不可（HF は DD/MM で 読み 日本の Excel と 違う）
     番地は 列 A..XFD・行 1..1048576（HF は ZZZ まで 通す＝Excel では 名前 #NAME?）
     答えが 表の 中で 溢れる・配列 等は 呼ぶ 側（book-open）が 先に 外す */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.C0iMon = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  /* ★W★ 名前 → { min, max, kind(i, n) }。数は Excel COM の 実測（reports/exally_c0i_measure/arity.tsv・pos.tsv）と 試験で 突き合わせる */
  function 全部(k) { return function () { return k; }; }
  var W = {};
  function 足す(names, min, max, kind, 数の決め) {
    names.forEach(function (n) { W[n] = { min: min, max: max, kind: kind, 数の決め: 数の決め || null }; });
  }
  足す(['SUM', 'PRODUCT', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'AND', 'OR'], 1, 255, 全部('R'));
  足す(['ROUND', 'ROUNDUP', 'ROUNDDOWN', 'MOD', 'TEXT', 'IFERROR', 'EDATE', 'EOMONTH'], 2, 2, 全部('S'));
  足す(['INT', 'ABS', 'NOT', 'LEN', 'TRIM', 'UPPER', 'LOWER', 'VALUE', 'YEAR', 'MONTH', 'DAY'], 1, 1, 全部('S'));
  足す(['IF'], 2, 3, 全部('S'));
  足す(['SUMIF', 'AVERAGEIF'], 2, 3, function (i) { return i === 1 ? 'S' : 'Ref'; });
  足す(['COUNTIF'], 2, 2, function (i) { return i === 1 ? 'S' : 'Ref'; });
  /* SUMIFS: 合計範囲, (範囲, 条件)+ ＝奇数 3..255・番地だけ 0,1,3,5..（pos.tsv SUMIFS 3->S{2}） */
  足す(['SUMIFS'], 3, 255, function (i) { return (i === 0 || i % 2 === 1) ? 'Ref' : 'S'; }, function (n) { return n % 2 === 1; });
  /* COUNTIFS: (範囲, 条件)+ ＝偶数 2..254・番地だけ 0,2,4.. */
  足す(['COUNTIFS'], 2, 254, function (i) { return i % 2 === 0 ? 'Ref' : 'S'; }, function (n) { return n % 2 === 0; });
  足す(['VLOOKUP', 'HLOOKUP'], 3, 4, function (i) { return i === 1 ? 'R' : 'S'; });
  足す(['MATCH'], 2, 3, function (i) { return i === 1 ? 'R' : 'S'; });
  足す(['LEFT', 'RIGHT', 'WEEKDAY'], 1, 2, 全部('S'));
  足す(['MID', 'DATE'], 3, 3, 全部('S'));
  足す(['CONCATENATE'], 1, 255, 全部('S'));
  足す(['TODAY', 'NOW'], 0, 0, 全部('S'));

  var 列の上 = 16384, 行の上 = 1048576;
  function 列の数(s) {
    var c = 0;
    for (var i = 0; i < s.length; i++) c = c * 26 + (s.charCodeAt(i) - 64);
    return c;
  }
  function 番地の内か(col, row) {
    if (col != null) { var c = 列の数(col.toUpperCase()); if (c < 1 || c > 列の上) return false; }
    if (row != null) { var r = parseInt(row, 10); if (!(r >= 1 && r <= 行の上)) return false; }
    return true;
  }
  function だめ(why) { var e = new Error(why); e.c0i = true; throw e; }

  /* ── 字を 切る ── */
  var 演算 = ['<=', '>=', '<>', '+', '-', '*', '/', '^', '&', '%', '=', '<', '>'];
  var 名の字 = /[A-Za-z0-9_.\u0080-\uFFFF]/;
  function 切る(s) {
    var out = [], i = 0, n = s.length, m;
    while (i < n) {
      var ch = s.charAt(i), rest = s.slice(i);
      if (/\s/.test(ch)) { m = /^\s+/.exec(rest); out.push({ t: 'ws', s: m[0] }); i += m[0].length; continue; }
      if (ch === '"') {
        var j = i + 1, val = '';
        for (;;) {
          if (j >= n) だめ('字の 定数が 閉じていない');
          if (s.charAt(j) === '"') { if (s.charAt(j + 1) === '"') { val += '"'; j += 2; continue; } break; }
          val += s.charAt(j); j++;
        }
        out.push({ t: 'str', s: s.slice(i, j + 1), v: val }); i = j + 1; continue;
      }
      if (ch === '(' || ch === ')' || ch === ',') { out.push({ t: ch, s: ch }); i++; continue; }
      if (ch === '{' || ch === '[' || ch === '#' || ch === '@' || ch === ';' || ch === '!') だめ('使えない 字 ' + ch);
      /* シートの 頭 '..'! または 名! */
      var 頭 = null, 頭字 = '', 頭名 = '';
      if (ch === "'") {
        var k = i + 1, nm = '';
        for (;;) {
          if (k >= n) だめ('シート名が 閉じていない');
          if (s.charAt(k) === "'") { if (s.charAt(k + 1) === "'") { nm += "'"; k += 2; continue; } break; }
          nm += s.charAt(k); k++;
        }
        if (s.charAt(k + 1) !== '!') だめ('引用符の 後に ! が 無い');
        頭 = 'q'; 頭字 = s.slice(i, k + 2); 頭名 = nm;
      } else if ((m = /^([A-Za-z_\u0080-\uFFFF][A-Za-z0-9_.\u0080-\uFFFF]*)!/.exec(rest))) {
        頭 = 'u'; 頭字 = m[0]; 頭名 = m[1];
      }
      if (頭) {
        i += 頭字.length;
        var r0 = 番地を読む(s.slice(i));
        if (!r0) だめ('シートの 後に 番地が 無い（3D・名前は 不可）');
        out.push({ t: r0.t, s: r0.s, 頭: 頭, 頭字: 頭字, 頭名: 頭名 }); i += r0.s.length; continue;
      }
      var r1 = 番地を読む(rest);
      if (r1) { out.push({ t: r1.t, s: r1.s }); i += r1.s.length; continue; }
      if ((m = /^(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?/.exec(rest))) {
        if (名の字.test(s.charAt(i + m[0].length) || '')) だめ('数の 後に 字');
        out.push({ t: 'num', s: m[0] }); i += m[0].length; continue;
      }
      if ((m = /^[A-Za-z][A-Za-z0-9.]*/.exec(rest))) {
        var up = m[0].toUpperCase(), nx = s.charAt(i + m[0].length);
        if (nx === '(') { out.push({ t: 'fn', s: m[0], 名: up }); i += m[0].length; continue; }
        if ((up === 'TRUE' || up === 'FALSE') && !名の字.test(nx || '')) { out.push({ t: 'bool', s: up }); i += m[0].length; continue; }
        だめ('名前は 不可 ' + m[0]);
      }
      var op = null;
      for (var q = 0; q < 演算.length; q++) if (rest.indexOf(演算[q]) === 0) { op = 演算[q]; break; }
      if (op) { out.push({ t: 'op', s: op }); i += op.length; continue; }
      だめ('使えない 字 ' + ch);
    }
    return out;
  }
  /* 番地・範囲（A1・$A$1・A1:B3・A:A・1:1）。後ろが 名の 字なら 番地では ない */
  function 番地を読む(rest) {
    var m, 後 = function (len) { return !名の字.test(rest.charAt(len) || '') && rest.charAt(len) !== '(' && rest.charAt(len) !== '!'; };
    if ((m = /^\$?([A-Za-z]{1,3})\$?(\d+):\$?([A-Za-z]{1,3})\$?(\d+)/.exec(rest)) && 後(m[0].length)) {
      if (!番地の内か(m[1], m[2]) || !番地の内か(m[3], m[4])) だめ('番地が 外 ' + m[0]);
      return { t: 'range', s: m[0] };
    }
    if ((m = /^\$?([A-Za-z]{1,3})\$?(\d+)/.exec(rest)) && 後(m[0].length)) {
      if (!番地の内か(m[1], m[2])) だめ('番地が 外 ' + m[0]);
      return { t: 'cell', s: m[0] };
    }
    if ((m = /^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})/.exec(rest)) && 後(m[0].length)) {
      if (!番地の内か(m[1], null) || !番地の内か(m[2], null)) だめ('列が 外 ' + m[0]);
      return { t: 'range', s: m[0] };
    }
    if ((m = /^\$?(\d+):\$?(\d+)/.exec(rest)) && 後(m[0].length)) {
      if (!番地の内か(null, m[1]) || !番地の内か(null, m[2])) だめ('行が 外 ' + m[0]);
      return { t: 'range', s: m[0] };
    }
    return null;
  }

  /* ── G6 と canon ── */
  function 被演算子の終わりか(x) { return !!x && (x.t === 'num' || x.t === 'str' || x.t === 'bool' || x.t === 'cell' || x.t === 'range' || x.t === ')'); }
  function 被演算子の始まりか(x) { return !!x && (x.t === 'num' || x.t === 'str' || x.t === 'bool' || x.t === 'cell' || x.t === 'range' || x.t === 'fn' || x.t === '('); }
  function 空白を落とす(toks) {
    var out = [];
    for (var i = 0; i < toks.length; i++) {
      if (toks[i].t !== 'ws') { out.push(toks[i]); continue; }
      var 前 = out[out.length - 1], 次 = toks[i + 1];
      if (被演算子の終わりか(前) && 被演算子の始まりか(次)) だめ('被演算子の 間の 空白（G6）');
    }
    return out;
  }
  function 字にする(x) {
    if (x.t === 'fn') return x.名;
    if (x.t === 'cell' || x.t === 'range') {
      var 頭 = '';
      if (x.頭 === 'q') 頭 = x.頭字;                                        /* 引用符の 中は バイト 同じ（'' も 残す） */
      else if (x.頭 === 'u') 頭 = "'" + x.頭名.replace(/'/g, "''") + "'!";  /* 引用符の 無い 名は 引用符で 包む */
      return 頭 + x.s.toUpperCase();
    }
    if (x.t === 'bool') return x.s.toUpperCase();
    return x.s;                                                            /* 字の 定数は 中身 そのまま */
  }

  /* ── 組み立て（G1・G5） ── */
  function 組む(toks) {
    var p = 0, 深さ = 0;
    function 見る() { return toks[p]; }
    function 取る(t) { var x = toks[p]; if (!x || (t && x.t !== t)) だめ('形が 違う'); p++; return x; }
    function 演算か(ops) { var x = toks[p]; return x && x.t === 'op' && ops.indexOf(x.s) >= 0; }
    function 二項(下, ops) {
      return function () {
        var l = 下();
        while (演算か(ops)) { p++; var r = 下(); 被演算子(l); 被演算子(r); l = { k: 'S' }; }
        return l;
      };
    }
    function 被演算子(n) { if (n.k === 'range') だめ('範囲が 演算子の 下（G1）'); }
    var 比べ, つなぎ, 足し, 掛け, 冪;
    function 前置() {
      if (演算か(['+', '-'])) { p++; var n = 前置(); 被演算子(n); return { k: 'S' }; }
      return 後置();
    }
    function 後置() {
      var n = 元();
      while (演算か(['%'])) { p++; 被演算子(n); n = { k: 'S' }; }
      return n;
    }
    function 元() {
      var x = 見る();
      if (!x) だめ('式が 途中で 終わる');
      if (x.t === 'num' || x.t === 'str' || x.t === 'bool') {
        p++;
        if (x.t === 'str') {
          if (x.v.length > 255) だめ('字の 定数が 255 を 超える（G5）');
          if (!/^[<>=]{0,2}-?\d+(\.\d+)?$/.test(x.v) && /\d\s*[\/\-:.年月日]|[\/\-:.年月日]\s*\d/.test(x.v)) だめ('日付らしい 字（G7）');
        }
        return { k: 'S' };
      }
      if (x.t === 'cell') { p++; return { k: 'cell', tok: x }; }
      if (x.t === 'range') { p++; return { k: 'range', tok: x }; }
      if (x.t === '(') {
        p++; 深さ++; if (深さ > 64) だめ('括弧が 深い（G5）');
        var n = 比べ();
        取る(')'); 深さ--;
        if (n.k === 'range') だめ('括弧の 中の 範囲（G1）');
        return { k: n.k === 'cell' ? 'S' : n.k };
      }
      if (x.t === 'fn') {
        p++;
        var w = W[x.名];
        if (!w) だめ('許可表に 無い 関数 ' + x.名);
        取る('('); 深さ++; if (深さ > 64) だめ('括弧が 深い（G5）');
        var 引数 = [];
        if (!(見る() && 見る().t === ')')) {
          for (;;) {
            if (見る() && (見る().t === ',' || 見る().t === ')')) だめ('空の 引数');
            引数.push(比べ());
            if (見る() && 見る().t === ',') { p++; continue; }
            break;
          }
        }
        取る(')'); 深さ--;
        var n2 = 引数.length;
        if (n2 > 255 || n2 < w.min || n2 > w.max || (w.数の決め && !w.数の決め(n2))) だめ('引数の 数 ' + x.名 + ' ' + n2);
        for (var i = 0; i < n2; i++) {
          var kind = w.kind(i, n2), a = 引数[i];
          if (kind === 'Ref' && !(a.k === 'cell' || a.k === 'range')) だめ(x.名 + ' の ' + (i + 1) + '番目は 番地だけ');
          if (kind === 'S' && a.k === 'range') だめ(x.名 + ' の ' + (i + 1) + '番目に 範囲（G1）');
        }
        return { k: 'S' };
      }
      だめ('形が 違う');
    }
    冪 = 二項(前置, ['^']);
    掛け = 二項(冪, ['*', '/']);
    足し = 二項(掛け, ['+', '-']);
    つなぎ = 二項(足し, ['&']);
    比べ = 二項(つなぎ, ['=', '<>', '<', '>', '<=', '>=']);
    var top = 比べ();
    if (p !== toks.length) だめ('余りが 在る');
    if (top.k === 'range') だめ('一番 上の 範囲（G1）');
    return toks;
  }

  /** text = 画面の 式（'=' で 始まる）。ctx = { sheets: [名], validate: function('=...') -> bool }
   *  返す { ok, why, canon }（canon は '=' 無し・ok の 時だけ） */
  function 書けるか(text, ctx) {
    try {
      if (typeof text !== 'string' || text.charAt(0) !== '=' || text.length < 2) return { ok: false, why: '式で ない' };
      if (!ctx || typeof ctx.validate !== 'function' || !Array.isArray(ctx.sheets)) return { ok: false, why: '門の 道具が 無い' };
      var 打った = text.slice(1);
      var toks = 空白を落とす(切る(打った));
      if (!toks.length) return { ok: false, why: '空' };
      組む(toks);
      var 名 = {};
      ctx.sheets.forEach(function (s) { 名[String(s).toLowerCase()] = true; });
      for (var i = 0; i < toks.length; i++) {
        if (toks[i].頭 && !名[toks[i].頭名.toLowerCase()]) return { ok: false, why: 'シートが 無い（G2）' };
      }
      var canon = toks.map(字にする).join('');
      if (canon.length > 8192) return { ok: false, why: '長い（G5）' };
      if (ctx.validate('=' + 打った) !== true || ctx.validate('=' + canon) !== true) return { ok: false, why: 'HF が 読めない（G3）' };
      return { ok: true, why: '', canon: canon };
    } catch (e) {
      return { ok: false, why: (e && e.c0i) ? e.message : '門が 投げた' };
    }
  }

  return { 書けるか: 書けるか, W: W, 切る: 切る };
});
