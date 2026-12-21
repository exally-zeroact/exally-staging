/* cond-format.js — ★条件付き書式の「当たり判定」だけ（純関数）★
 *
 *  真値 = tests/fixtures/cond-format-golden.json（実Excel 16.0.20228 を COM で動かして測った）
 *  ★測って分かった事（思い込みと違った所）★
 *    ・★文字は どんな数より大きい★  「あいう」は「25より大きい」に ★当たる★
 *    ・★空セルは 0★               「より大きい」に当たらず「より小さい」に ★当たる★
 *    ・★空文字を返す式★ =IF(1=1,"","x") は ★文字扱い★（空セルと違う）
 *    ・★エラー(#DIV/0! 等)は どのルールにも当たらない★
 *    ・★上位/下位は TopBottom 0＝下位 / 1＝上位★
 *    ・★2本 重なったら 番号の小さいルールが勝つ★
 *    ・★手で塗った色は 消えない（条件を外すと戻る）★＝ここでは「上に描く物」を返すだけ
 *    ・★計算には触らない★
 *
 *  ★ここは見た目だけ。値も式も 1バイトも変えない★
 */
(function (root) {
  'use strict';

  var ERR = /^#(DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|SPILL!|CALC!|GETTING_DATA)$/;

  function isError(t) { return ERR.test(String(t).trim()); }
  /** ★うちの計算は =1/0 で Infinity を返す事がある（2026-08-21 実測）＝エラー扱いにする★ */
  function isNotComputed(t) { return /^(-?Infinity|NaN)$/.test(String(t).trim()); }
  function isForcedText(cell) {
    return !!(cell && typeof cell.f === 'string' && cell.f.charAt(0) === "'");
  }

  /**
   * ★セルの「中身」を Excelの比べ方に合わせて1つに畳む★
   * @returns {{型:'数'|'文字'|'空'|'エラー', 数:number|null, 文字:string}}
   */
  function 読む(cell) {
    if (!cell) return { 型: '空', 数: 0, 文字: '' };
    var 生 = cell.v;
    /* ★実物のグリッドは f に「打った字そのもの」を入れる★（10 と打つと {v:'10', f:'10', d:'10'}）。
       ★f が在る＝式 と読むと、ただの数まで 文字扱いになり「25より大きい」に全部 当たる★
       （2026-08-22 本物の画面で押して見つけた。部品だけの検査では 出なかった） */
    var 式 = (typeof cell.f === 'string' && cell.f.charAt(0) === '=');

    if (式) {
      var d = cell.d;
      if (typeof d === 'number' && isFinite(d)) return { 型: '数', 数: d, 文字: String(d) };
      var ds = (d === undefined || d === null) ? '' : String(d);
      if (isError(ds) || isNotComputed(ds)) return { 型: 'エラー', 数: null, 文字: ds };
      /* ★空文字を返す式は 文字扱い（実測③・空セルと違う）★ */
      return { 型: '文字', 数: null, 文字: ds };
    }
    if (isForcedText(cell)) {
      var t0 = String(cell.f).slice(1);
      return { 型: '文字', 数: null, 文字: t0 };
    }
    if (typeof 生 === 'number' && isFinite(生)) return { 型: '数', 数: 生, 文字: String(生) };
    if (生 === undefined || 生 === null || 生 === '') return { 型: '空', 数: 0, 文字: '' };
    var s = String(生);
    if (isError(s) || isNotComputed(s)) return { 型: 'エラー', 数: null, 文字: s };
    var n = Number(s);
    if (s.trim() !== '' && !isNaN(n) && isFinite(n)) return { 型: '数', 数: n, 文字: s };
    return { 型: '文字', 数: null, 文字: s };
  }

  /**
   * ★Excelの並び★ 数 < 文字。空は 0（数）。
   * @returns {number|null} 中身 と しきい値 を比べた -1/0/1（比べられない時は null）
   */
  function 比べる(中身, しきい) {
    if (中身.型 === 'エラー') return null;               /* ★エラーは どれにも当たらない★ */
    var 相手 = (typeof しきい === 'number') ? { 型: '数', 数: しきい, 文字: String(しきい) }
      : 読む({ v: しきい });
    /* ★実測③＝「"" に等しい」は 空セルにも 空文字を返す式にも 当たる★
       （空セルを 0 として比べると「文字より小さい」になって 当たらなくなる） */
    if (typeof しきい === 'string' && しきい === '') {
      if (中身.型 === '空') return 0;
      if (中身.型 === '文字') return 中身.文字 === '' ? 0 : 1;
      return -1;                                       /* 数 は 文字より小さい */
    }
    var 左が文字 = (中身.型 === '文字');
    var 右が文字 = (相手.型 === '文字');
    if (左が文字 && 右が文字) {
      var a = 中身.文字.toLowerCase(), b = 相手.文字.toLowerCase();
      return a < b ? -1 : (a > b ? 1 : 0);
    }
    if (左が文字 && !右が文字) return 1;                 /* ★文字は どんな数より大きい（実測①）★ */
    if (!左が文字 && 右が文字) return -1;
    var x = 中身.数, y = 相手.数;                        /* 空は 0（実測②） */
    return x < y ? -1 : (x > y ? 1 : 0);
  }

  /**
   * ★1つのセルが そのルールに当たるか★
   * @param {Object} cell   セル（{v,f,d}）
   * @param {Object} ルール { 種類, 演算, 値1, 値2 }
   * @param {Object} 文脈   { 範囲の値たち:[…], 式で判定:function(cell)->bool }
   */
  function 当たるか(cell, ルール, 文脈) {
    ルール = ルール || {};
    文脈 = 文脈 || {};
    var 中身 = 読む(cell);
    if (中身.型 === 'エラー') return false;              /* ★エラーは どのルールにも当たらない★ */

    switch (ルール.種類) {
      case 'セルの値': {
        var c = 比べる(中身, ルール.値1);
        if (c === null) return false;
        switch (ルール.演算) {
          case 'より大きい': return c > 0;
          case 'より小さい': return c < 0;
          case '以上':       return c >= 0;
          case '以下':       return c <= 0;
          case '等しい':     return c === 0;
          case '等しくない': return c !== 0;
          case '範囲内': {
            var c2 = 比べる(中身, ルール.値2);
            if (c2 === null) return false;
            return c >= 0 && c2 <= 0;
          }
          default: return false;
        }
      }
      case '文字を含む': {
        if (中身.型 === '空') return false;
        var 探す = String(ルール.値1 === undefined || ルール.値1 === null ? '' : ルール.値1);
        if (探す === '') return false;
        /* ★実測⑥＝大文字小文字を区別しない・途中に在ってもよい★ */
        return 中身.文字.toLowerCase().indexOf(探す.toLowerCase()) >= 0;
      }
      case '重複する値':
      case '一意の値': {
        if (中身.型 === '空') return false;
        var 数え = 0;
        var 並び = 文脈.範囲の値たち || [];
        for (var i = 0; i < 並び.length; i++) {
          var o = 読む(並び[i]);
          if (o.型 === '空' || o.型 === 'エラー') continue;
          if (同じか(o, 中身)) 数え++;
        }
        return ルール.種類 === '重複する値' ? 数え >= 2 : 数え === 1;
      }
      case '上位下位': {
        if (中身.型 !== '数') return false;              /* 文字・空は 順位に入らない */
        var 数たち = [];
        var 並び2 = 文脈.範囲の値たち || [];
        for (var j = 0; j < 並び2.length; j++) {
          var o2 = 読む(並び2[j]);
          if (o2.型 === '数') 数たち.push(o2.数);
        }
        if (!数たち.length) return false;
        var n = Math.max(1, Number(ルール.値1) || 10);
        数たち.sort(function (a, b) { return a - b; });
        if (ルール.演算 === '下位') {
          var 境下 = 数たち[Math.min(n, 数たち.length) - 1];
          return 中身.数 <= 境下;
        }
        var 境上 = 数たち[Math.max(0, 数たち.length - n)];
        return 中身.数 >= 境上;
      }
      case '式': {
        /* ★式のルールは 計算する物を持っていない（ここは純関数）★
           呼ぶ側が 文脈.式で判定 を渡す＝本物の計算エンジンで測る。
           ★渡されなければ 当てない（決め打ちしない）★ */
        if (typeof 文脈.式で判定 !== 'function') return false;
        return !!文脈.式で判定(cell);
      }
      default: return false;
    }
  }

  function 同じか(a, b) {
    if (a.型 !== b.型) {
      /* 数の 10 と 文字の "10" は 別物（Excelの重複も 別物として扱う） */
      return false;
    }
    if (a.型 === '数') return a.数 === b.数;
    return a.文字.toLowerCase() === b.文字.toLowerCase();
  }

  /**
   * ★そのセルに 実際に描く書式★（番号の小さいルールが勝つ）
   * @param {Object} cell
   * @param {Array}  ルールたち  番号順（先頭が一番強い）。各 { …, 書式:{塗り,文字色,太字} }
   * @param {Object} 文脈
   * @returns {Object|null} { 塗り, 文字色, 太字 }（当たらなければ null）
   */
  function 効く書式(cell, ルールたち, 文脈) {
    var 出 = null;
    var 並び = ルールたち || [];
    for (var i = 0; i < 並び.length; i++) {
      if (!当たるか(cell, 並び[i], 文脈)) continue;
      var f = 並び[i].書式 || {};
      出 = 出 || {};
      /* ★番号の小さい方が勝つ＝先に決まった物は 上書きしない★
         ★項目が違えば 混ざる（塗りだけのルールと 文字色だけのルール）★ */
      if (出.塗り === undefined && f.塗り) 出.塗り = f.塗り;
      if (出.文字色 === undefined && f.文字色) 出.文字色 = f.文字色;
      if (出.太字 === undefined && f.太字 !== undefined) 出.太字 = !!f.太字;
    }
    return 出;
  }

  /** ★今 何個 当たるか（押す前に見せる数）★ */
  function 当たる数(ルール, セルたち, 文脈) {
    var n = 0;
    var 並び = セルたち || [];
    var c = 文脈 || { 範囲の値たち: 並び };
    if (!c.範囲の値たち) c.範囲の値たち = 並び;
    for (var i = 0; i < 並び.length; i++) if (当たるか(並び[i], ルール, c)) n++;
    return n;
  }

  /**
   * ★式のルールを そのセルの場所まで ずらす★
   *  実測⑤＝式は「範囲の左上のセル」から見て書く。$ で止めた所は動かない。
   *  例）=$A1>25 を A1:C3 に当てる → 3行目のセルでは =$A3>25 で判定される
   *  ★引用符の中（"A1" のような文字）は ずらさない★
   *
   *  ★2026-11-03 実Excel 16.0 に合わせて 直した（COM で .Copy と Range.Sort を押して 測った）★
   *    前は 18通り中 15通りが 実Excel と違った（=LOG10(A1) → =LOH11(B2) で #NAME?・
   *    ='Q1'!A1 → ='R2'!B2 で 黙って 別のシート・=SUM(A:A) が 動かない 等）。
   *    写す (+1,+1) の 真値：=LOG10(B2)／=DEC2BIN(B2)／='Q1'!B2／='FY2026'!B2／=給与R7!B2／
   *                          =SUM(B:B)／=SUM(2:2)／=SUM(B2:C3)／=C2
   *    写す (-1,-1) の 真値：=LOG10(#REF!)／='Q1'!#REF!／=SUM(#REF!)（範囲は ★丸ごと★ #REF!）／=#REF!
   *    ⇒ ★後ろが ( の名前は 関数★（ずらさない）／★シート名（'...'! と 名!）の 中は ずらさない★／
   *       ★列全体 A:A・行全体 1:1 も ずらす★／★範囲の 片方が 端を越えたら 範囲ごと #REF!★／
   *       ★XFD（16384列）を 越える 字は 番地ではなく 名前★（ずらさない）
   *  ★opt.シート名つきは動かさない★＝★並べ替え★の 決まり（実Excel の Range.Sort）
   *    4行目の =Kintai!C4・=Main!B4（自分のシート名つき）・=SUM(Kintai!C4:D4)・='R7'!A4 は
   *    2行目へ 並べ替えても ★そのまま★／シート名の無い =B4*2 だけが =B2*2 になる。
   *  ★opt.動かす★＝★切り取り→貼り付け★（CUT-1・2026-12-21 実Excel COM 53行に合わせた）
   *    { 元:{r1,c1,r2,c2}, 先:{同じ形}（行は1から・列は0から）, 元シート名, 式は元シート }
   *    全体は ずらさない。番地ごとに ①元の中→動かす ②端の帯が元の中→その端だけ動かす
   *    ③先の中→#REF! ④他は そのまま。列全体・行全体・3D（Sh1:Sh3!）が①〜③に当たる時は
   *    opt.動かす.できない に 訳を 入れて 元の字を 返す（呼ぶ側が 断る）。
   *  ★opt.挿入★＝★行・列を 丸ごと 挿入／削除★（INS-REF-1a0・2026-12-21 実Excel COM の I/D/C/E 行に合わせた）
   *    { 縦, 入れる, 上（0から）, 幅, 板名, 式は板 } → 新しい字。★できない時は null★（呼ぶ側が 断る）。
   *    当たる番地＝(シート名なし かつ 式は板) か (シート名＝板名・大小無視)。3D（Sh1:Sh3!）・外の本（[本]板!）は そのまま。
   *    $ は 関係なく 動く（$ の 印は 残す）。他の軸の 列全体／行全体（行の操作の A:A）は そのまま。
   *    入れる p,n：x≧p → x+n／範囲 a<p≦b → b+n／端を 越えた 終わり → 最後で 止める（E1 E2 E10）／
   *      1つの番地が 越える → #REF!（I10 C9 E3）／範囲の 頭も 越える → null（T5）。
   *    消す p..q：中の 1つ → #REF!／q より後 → x-n／範囲 丸ごと中 → #REF!／他は 縮める（D3-D7 E4 E6）。
   *    結果が その軸の 端から端（Excel は 形を 変える E8 E9）→ null。
   */
  function 挿入の一つ(挿, x) {
    var p = 挿.p, n = 挿.幅;
    if (挿.入れる) { if (x < p) return x; return x + n > 挿.最後 ? '#REF!' : x + n; }
    if (x < p) return x;
    if (x < p + n) return '#REF!';
    return x - n;
  }
  function 挿入の範囲(挿, a, b) {
    var p = 挿.p, n = 挿.幅, q = p + n - 1, a2, b2;
    if (a > b) { var t = a; a = b; b = t; }
    if (挿.入れる) {
      a2 = a >= p ? a + n : a;
      b2 = b >= p ? Math.min(b + n, 挿.最後) : b;
      if (a2 > 挿.最後) return null;
    } else {
      if (a >= p && b <= q) return '#REF!';
      a2 = a < p ? a : (a <= q ? p : a - n);
      b2 = b < p ? b : (b <= q ? p - 1 : b - n);
    }
    if (a2 === 挿.最初 && b2 === 挿.最後) return null;
    return [a2, b2];
  }
  function 動かす番地(動, R) {
    var 元 = 動.元, 先 = 動.先, dR = 先.r1 - 元.r1, dC = 先.c1 - 元.c1;
    function 中(a, b) { return a.r1 >= b.r1 && a.r2 <= b.r2 && a.c1 >= b.c1 && a.c2 <= b.c2; }
    if (中(R, 元)) return { r1: R.r1 + dR, r2: R.r2 + dR, c1: R.c1 + dC, c2: R.c2 + dC };
    var 辺 = [
      [{ r1: R.r1, r2: R.r1, c1: R.c1, c2: R.c2 }, !dC && dR, function () { return { r1: R.r1 + dR, r2: R.r2, c1: R.c1, c2: R.c2 }; }],
      [{ r1: R.r2, r2: R.r2, c1: R.c1, c2: R.c2 }, !dC && dR, function () { return { r1: R.r1, r2: R.r2 + dR, c1: R.c1, c2: R.c2 }; }],
      [{ r1: R.r1, r2: R.r2, c1: R.c1, c2: R.c1 }, !dR && dC, function () { return { r1: R.r1, r2: R.r2, c1: R.c1 + dC, c2: R.c2 }; }],
      [{ r1: R.r1, r2: R.r2, c1: R.c2, c2: R.c2 }, !dR && dC, function () { return { r1: R.r1, r2: R.r2, c1: R.c1, c2: R.c2 + dC }; }]
    ];
    for (var k = 0; k < 辺.length; k++) {
      if (!辺[k][1] || !中(辺[k][0], 元)) continue;
      var o = 辺[k][2]();
      if (o.r1 <= o.r2 && o.c1 <= o.c2) return o;
    }
    if (中(R, 先)) return '#REF!';
    return null;   /* そのまま */
  }
  function 式をずらす(式, 行ずれ, 列ずれ, opt) {
    var src = String(式 === undefined || 式 === null ? '' : 式);
    行ずれ = 行ずれ || 0; 列ずれ = 列ずれ || 0;
    var 挿 = null;
    if (opt && opt.挿入) {
      var 挿o = opt.挿入;
      挿 = { 縦: !!挿o.縦, 入れる: !!挿o.入れる, 幅: Number(挿o.幅) || 0, 板名: String(挿o.板名 || ''), 式は板: !!挿o.式は板,
        p: 挿o.縦 ? Number(挿o.上) + 1 : Number(挿o.上), 最初: 挿o.縦 ? 1 : 0, 最後: 挿o.縦 ? 1048576 : 16383, できない: null };
      if (!(挿.幅 > 0)) return src;
    }
    if (!行ずれ && !列ずれ && !挿) return src;
    var 動 = (opt && opt.動かす) || null;
    var 直前は外 = false;
    function 挿に当たる(名) {
      if (直前は外 && 直前がシート) return false;   /* ★外の 番地の 後の 自分の 番地は ずらす★（=[1]Sheet1!A6+A6・本番前 taiketsu P2） */
      if (名 === null) return 挿.式は板;
      return String(名).toLowerCase() === 挿.板名.toLowerCase();
    }
    var 直前のシート = null, 直前は3D = false;
    function 当てる(名) {   /* ★この番地は 動かす元の シートの物か★ */
      if (名 === null) return !!動.式は元シート;
      return String(名).toLowerCase() === String(動.元シート名 || '').toLowerCase();
    }
    function できない(訳) { if (!動.できない) 動.できない = 訳; }
    var シートは止める = !!(opt && opt.シート名つきは動かさない);
    var 最後の列 = 16383, 最後の行 = 1048576;
    var 出 = '', i = 0, 直前がシート = false;
    var 名の字 = /[A-Za-z0-9_.$\u0080-\uFFFF]/;
    function 列を動かす(止め, 字) {
      var n = 列番号(字);
      if (n > 最後の列) return undefined;            /* 番地ではない（名前） */
      if (止め) return 字.toUpperCase();
      n += 列ずれ;
      return (n < 0 || n > 最後の列) ? null : 列文字(n);
    }
    function 行を動かす(止め, 字) {
      var n = Number(字);
      if (止め) return String(n);
      n += 行ずれ;
      return (n < 1 || n > 最後の行) ? null : String(n);
    }
    while (i < src.length) {
      var ch = src.charAt(i);
      var 前 = src.charAt(i - 1) || '';
      var 残り = src.slice(i);
      /* ① 字（"..."・"" は 重ねた引用符）＝そのまま */
      if (ch === '"') {
        var j = i + 1;
        while (j < src.length) { if (src.charAt(j) === '"') { if (src.charAt(j + 1) === '"') { j += 2; continue; } break; } j++; }
        出 += src.slice(i, j + 1); i = j + 1; 直前がシート = false; continue;
      }
      /* ①' 構造化参照の [ ] の中（=Uriage[Q1]・[@Q1]・[[#This Row],[Q1]]）＝丸ごと そのまま
         （実Excel 16.0 の .Copy で 動かない・2026-11-03 対立役が 測った tk/edge2.out） */
      if (ch === '[') {
        var 深さ = 0, q = i;
        for (; q < src.length; q++) {
          var cq = src.charAt(q);
          if (cq === "'" ) { q++; continue; }          /* [ ] の中の ' は 次の 1字を 逃がす印 */
          if (cq === '[') 深さ++;
          else if (cq === ']') { 深さ--; if (深さ === 0) break; }
        }
        出 += src.slice(i, q + 1); i = q + 1; 直前がシート = false; continue;
      }
      /* ② 引用符つきの シート名（'...'!）＝中は ずらさない */
      if (ch === "'") {
        var k = i + 1;
        while (k < src.length) { if (src.charAt(k) === "'") { if (src.charAt(k + 1) === "'") { k += 2; continue; } break; } k++; }
        if (src.charAt(k + 1) === '!') {
          var 名q = src.slice(i + 1, k).replace(/''/g, "'");
          直前は3D = 名q.indexOf(':') >= 0; 直前のシート = 名q; 直前は外 = 名q.indexOf(']') >= 0;
          出 += src.slice(i, k + 2); i = k + 2; 直前がシート = true; continue;
        }
        出 += src.slice(i, k + 1); i = k + 1; 直前がシート = false; continue;
      }
      if (!名の字.test(前)) {
        /* ③ 引用符の無い シート名（Sheet2!・給与R7!）＝ずらさない */
        var sh = /^[A-Za-z_\u0080-\uFFFF][A-Za-z0-9_.\u0080-\uFFFF]*!/.exec(残り);
        if (sh) {
          直前は3D = 前 === ':' && /[A-Za-z0-9_.\u0080-\uFFFF]/.test(src.charAt(i - 2) || '');
          直前は外 = 前 === ']';
          直前のシート = sh[0].slice(0, -1);
          出 += sh[0]; i += sh[0].length; 直前がシート = true; continue;
        }
        var 止める = シートは止める && 直前がシート;
        /* ④ 番地・範囲（A1・A1:B2）。後ろが ( [ や 名の字なら 番地ではない（LOG10( ・T1[ ） */
        var m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?::(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7}))?(?![A-Za-z0-9_(\[.\u0080-\uFFFF])/.exec(残り);
        if (m && 挿 && 列番号(m[2]) <= 最後の列 && (!m[6] || 列番号(m[6]) <= 最後の列)) {
          var 名i = 直前がシート ? 直前のシート : null;
          if ((直前がシート && 直前は3D) || !挿に当たる(名i)) { 出 += m[0]; i += m[0].length; 直前がシート = false; continue; }
          var 行i = [+m[4], +(m[8] || m[4])], 列i = [列番号(m[2]), 列番号(m[6] || m[2])];
          var 軸 = 挿.縦 ? 行i : 列i, 新;
          if (m[6]) 新 = 挿入の範囲(挿, 軸[0], 軸[1]);
          else { var 一 = 挿入の一つ(挿, 軸[0]); 新 = 一 === '#REF!' ? 一 : [一, 一]; }
          if (新 === null) { 挿.できない = '端'; return null; }
          if (新 === '#REF!') 出 += '#REF!';
          else {
            if (挿.縦) 行i = 新; else 列i = 新;
            出 += m[1] + 列文字(列i[0]) + m[3] + 行i[0] + (m[6] ? ':' + m[5] + 列文字(列i[1]) + m[7] + 行i[1] : '');
          }
          i += m[0].length; 直前がシート = false; continue;
        }
        if (m && 動 && 列番号(m[2]) <= 最後の列 && (!m[6] || 列番号(m[6]) <= 最後の列)) {
          var 名m = 直前がシート ? 直前のシート : null, 三m = 直前がシート && 直前は3D;
          var Rm = { r1: +m[4], c1: 列番号(m[2]), r2: +(m[8] || m[4]), c2: 列番号(m[6] || m[2]) };
          if (Rm.r1 > Rm.r2) { var t1 = Rm.r1; Rm.r1 = Rm.r2; Rm.r2 = t1; }
          if (Rm.c1 > Rm.c2) { var t2 = Rm.c1; Rm.c1 = Rm.c2; Rm.c2 = t2; }
          var om = (三m || 当てる(名m)) ? 動かす番地(動, Rm) : null;
          if (om && 三m) { できない('3D'); om = null; }
          if (om === '#REF!') 出 += '#REF!';
          else if (om) 出 += m[6] ? (m[1] + 列文字(om.c1) + m[3] + om.r1 + ':' + m[5] + 列文字(om.c2) + m[7] + om.r2)
                                 : (m[1] + 列文字(om.c1) + m[3] + om.r1);
          else 出 += m[0];
          i += m[0].length; 直前がシート = false; continue;
        }
        if (m) {
          var c1 = 列を動かす(止める || !!m[1], m[2]), r1 = 行を動かす(止める || !!m[3], m[4]);
          if (c1 !== undefined) {
            var 片 = (c1 === null || r1 === null);
            var 二 = '';
            if (m[6]) {
              var c2 = 列を動かす(止める || !!m[5], m[6]), r2 = 行を動かす(止める || !!m[7], m[8]);
              if (c2 === undefined) c2 = null;
              if (c2 === null || r2 === null) 片 = true;
              二 = ':' + m[5] + c2 + m[7] + r2;
            }
            出 += 片 ? '#REF!' : (m[1] + c1 + m[3] + r1 + 二);
            i += m[0].length; 直前がシート = false; continue;
          }
        }
        /* ⑤ 列全体（A:A）*/
        var cc = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![A-Za-z0-9_(\[.\u0080-\uFFFF])/.exec(残り);
        if (cc && 挿 && 列番号(cc[2]) <= 最後の列 && 列番号(cc[4]) <= 最後の列) {
          var 名ci = 直前がシート ? 直前のシート : null;
          if (挿.縦 || (直前がシート && 直前は3D) || !挿に当たる(名ci)) { 出 += cc[0]; i += cc[0].length; 直前がシート = false; continue; }
          var 新c = 挿入の範囲(挿, 列番号(cc[2]), 列番号(cc[4]));
          if (新c === null) { 挿.できない = '端'; return null; }
          出 += 新c === '#REF!' ? '#REF!' : (cc[1] + 列文字(新c[0]) + ':' + cc[3] + 列文字(新c[1]));
          i += cc[0].length; 直前がシート = false; continue;
        }
        if (cc && 動 && 列番号(cc[2]) <= 最後の列 && 列番号(cc[4]) <= 最後の列) {
          var 名c = 直前がシート ? 直前のシート : null;
          var Rc = { r1: 1, r2: 最後の行, c1: Math.min(列番号(cc[2]), 列番号(cc[4])), c2: Math.max(列番号(cc[2]), 列番号(cc[4])) };
          if (((直前がシート && 直前は3D) || 当てる(名c)) && 動かす番地(動, Rc) !== null) できない('列全体');
          出 += cc[0]; i += cc[0].length; 直前がシート = false; continue;
        }
        if (cc) {
          var a1 = 列を動かす(止める || !!cc[1], cc[2]), a2 = 列を動かす(止める || !!cc[3], cc[4]);
          if (a1 !== undefined && a2 !== undefined) {
            出 += (a1 === null || a2 === null) ? '#REF!' : (cc[1] + a1 + ':' + cc[3] + a2);
            i += cc[0].length; 直前がシート = false; continue;
          }
        }
        /* ⑥ 行全体（1:1）*/
        var rr = /^(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![0-9.A-Za-z])/.exec(残り);
        if (rr && 挿) {
          var 名ri = 直前がシート ? 直前のシート : null;
          if (!挿.縦 || (直前がシート && 直前は3D) || !挿に当たる(名ri)) { 出 += rr[0]; i += rr[0].length; 直前がシート = false; continue; }
          var 新r = 挿入の範囲(挿, +rr[2], +rr[4]);
          if (新r === null) { 挿.できない = '端'; return null; }
          出 += 新r === '#REF!' ? '#REF!' : (rr[1] + 新r[0] + ':' + rr[3] + 新r[1]);
          i += rr[0].length; 直前がシート = false; continue;
        }
        if (rr && 動) {
          var 名r = 直前がシート ? 直前のシート : null;
          var Rr = { r1: Math.min(+rr[2], +rr[4]), r2: Math.max(+rr[2], +rr[4]), c1: 0, c2: 最後の列 };
          if (((直前がシート && 直前は3D) || 当てる(名r)) && 動かす番地(動, Rr) !== null) できない('行全体');
          出 += rr[0]; i += rr[0].length; 直前がシート = false; continue;
        }
        if (rr) {
          var b1 = 行を動かす(止める || !!rr[1], rr[2]), b2 = 行を動かす(止める || !!rr[3], rr[4]);
          出 += (b1 === null || b2 === null) ? '#REF!' : (rr[1] + b1 + ':' + rr[3] + b2);
          i += rr[0].length; 直前がシート = false; continue;
        }
        /* ⑦ 名前・関数名は 丸ごと 写す（途中の 字から 番地を 拾わない） */
        var nm = /^[A-Za-z_\u0080-\uFFFF][A-Za-z0-9_.\u0080-\uFFFF]*/.exec(残り);
        if (nm) { 出 += nm[0]; i += nm[0].length; 直前がシート = false; continue; }
        /* 数（1.5・1E5）も 丸ごと */
        var num = /^\d+(?:\.\d*)?(?:[Ee][+-]?\d+)?/.exec(残り);
        if (num) { 出 += num[0]; i += num[0].length; 直前がシート = false; continue; }
      }
      出 += ch; i++; 直前がシート = false;
    }
    return 出;
  }

  function 列番号(s) {
    var n = 0;
    var t = String(s).toUpperCase();
    for (var i = 0; i < t.length; i++) n = n * 26 + (t.charCodeAt(i) - 64);
    return n - 1;                                    /* A=0 */
  }
  function 列文字(n) {
    if (n < 0) return null;
    var s = '';
    n = n + 1;
    while (n > 0) { var r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  /** Excelの既定の見た目（実測値・「濃い赤の文字、明るい赤の背景」） */
  var 既定の書式 = { 塗り: '#FFC7CE', 文字色: '#9C0006', 太字: false };

  var api = {
    読む: 読む, 比べる: 比べる, 当たるか: 当たるか, 効く書式: 効く書式, 式をずらす: 式をずらす,
    当たる数: 当たる数, 既定の書式: 既定の書式,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.CondFormat = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
