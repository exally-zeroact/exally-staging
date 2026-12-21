/* grid-xlsx.js — グリッド(book.html)の持ち方 → xlsx-io.js が食う形 への変換と、書き出し前の警告。
 *
 *  なぜ分けてあるか:
 *    ・変換と警告は【純関数】にしておけば、ブラウザを立ち上げずにテストできる。
 *    ・HyperFormula には触らない。配列を返す式かどうかは呼び出し側(book.html)が
 *      isArrayFormula コールバックで教える＝このファイルはエンジンに依存しない。
 *
 *  ★書き出しで「落ちる物」は黙って落とさず、何が起きるかを具体的に伝える(セル番地つき)。
 *    実測(2026-08-01)で分かっている落ちる物は2つ:
 *      ① 太字・文字色・背景色・罫線 … 同梱SheetJS CE 0.20.3 が書けない(往復させると消える)
 *         ※表示形式・セルの結合・列幅は【書ける】ので、そこは落とさない。
 *      ② 配列を返す式のスピル      … Excelで開くと1セル分の値になる
 *         (metadata.xml は正しく書けているが、セルの cm 属性を注入してもスピルしなかった＝原因は別。
 *          台帳 file_roundtrip_known)
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./typed-value.js'), require('./ayamari-teisuu.js'));
  else root.GridXlsx = factory(root.TypedValue, root.AyamariTeisuu);
}(typeof self !== 'undefined' ? self : this, function (TypedValue, AyamariTeisuu) {
  'use strict';

  function colLetter(c) { var s = ''; c += 1; while (c > 0) { s = String.fromCharCode(64 + ((c - 1) % 26 + 1)) + s; c = Math.floor((c - 1) / 26); } return s; }
  function addr(r, c) { return colLetter(c) + (r + 1); }
  /* ★溢れで 出来た マスの 印★＝book.html の `溢れの印` と ★同じ字★。
       （借り物の 溢れ・台の 溢れ の どちらでも この印が 付きます） */
  var SPILL_KEY = '_溢れ元';

  /* ★数値かどうかの判定は book.html の toHFVal と【同じ規則】にする。ここがズレると、
   *  落としたファイルの =SUM(...) がグリッドの画面と違う数字を出す＝一番やってはいけない壊れ方になる。
   *    toHFVal: 文字列で trim()!=='' かつ !isNaN(v) なら parseFloat(v)
   *  この規則の帰結（どちらもグリッドと同じになるので正しい）:
   *    ・'0007' → 7。グリッドの画面は「0007」と出るが、エンジンは既に 7 として計算している。
   *      ここで文字列のまま書くと Excel の合計だけがグリッドと食い違う。実Excelも打ち込んだ 0007 は 7 にする。
   *    ・'1,234' → isNaN なので文字列のまま。グリッドのエンジンも文字列として扱う（台帳 R11）。
   * ★2026-08-05 変更: '2026-07-31' のような【日付】だけは、Excel と同じ「数（シリアル値）」にする。
   *   理由: グリッド側で日付が日付として扱われず、+30 が 2056 になる等の不具合があったため
   *   グリッドを Excel と同じ扱いに直した。この規則の目的は「画面と書き出しを一致させる」ことなので、
   *   書き出しも同じ数にするのが正しい。日付でない物（007-1234 等）は今までどおり文字のまま。
   */
  /* ★日付は Excel と同じ「1899-12-30 から数えて何日目か」の数にする。
     book.html の dateSerial / toHFVal と ★同じ規則★でないと、
     画面は日付なのに落としたファイルはただの文字、という食い違いが出る。
     守り: tests/grid-date.test.mjs（両方を実際に動かして突き合わせる）。 */
  function dateSerial(y, mo, d) {
    return Math.round((Date.UTC(y, mo - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
  }
  function parseDateStr(s) {
    if (typeof s !== 'string') return null;
    var m = s.match(/^(\d{4})([/-])(\d{1,2})\2(\d{1,2})$/);
    if (!m) return null;
    var y = parseInt(m[1], 10), mo = parseInt(m[3], 10), d = parseInt(m[4], 10);
    if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
    var dt = new Date(y, mo - 1, d);
    if (dt.getFullYear() !== y || dt.getMonth() !== mo - 1 || dt.getDate() !== d) return null;
    return { y: y, m: mo, d: d };
  }
  /* 打った形（/ か -）に合わせた日付の表示形式。日付でなければ null。 */
  function dateFmtFor(raw) {
    if (typeof raw !== 'string') return null;
    var pd = parseDateStr(raw);
    if (!pd) return null;
    return raw.indexOf('-') >= 0 ? 'yyyy-mm-dd' : 'yyyy/m/d';
  }
  function asValue(raw) {
    if (raw === null || raw === undefined) return '';
    var s = String(raw);
    if (s === '') return '';
    if (s === 'TRUE') return true;
    if (s === 'FALSE') return false;
    var pd = parseDateStr(s);
    if (pd) return dateSerial(pd.y, pd.m, pd.d);
    /* ★桁区切り（1,234）と全角（１，２３４）は数にする（E3）★
       ここを book.html の toHFVal とズラすと、★画面の合計と 落としたファイルの合計が食い違う★。
       規則は lib/typed-value.js の1本だけ＝両方がそこを呼ぶ。 */
    var tv = TypedValue.parseTyped(s);
    if (tv) return tv.num;
    if (s.trim() !== '' && !isNaN(s)) return parseFloat(s);
    return s;
  }
  /* 桁区切りで打った物に、Excelが当てるのと同じ表示形式を返す（そうでなければ null） */
  function typedNumFmt(raw) {
    if (typeof raw !== 'string') return null;
    var tv = TypedValue.parseTyped(raw);
    return (tv && tv.numFmt) ? tv.numFmt : null;
  }
  /* ★頭印の マスか（KIERU-2b-2x-c2）★＝js/book-open.js の 頭印のマスか と 同じ 式（変える 時は 両方） */
  function 頭印のマスか(cell) {
    return !!cell && cell.頭印 === true && !cell.d字 &&
      !(typeof cell.f === 'string' && cell.f.charAt(0) === '=') &&
      typeof cell.v === 'string' && cell.v.charAt(0) === "'";
  }
  function typeOf(v) { return typeof v === 'number' ? 'n' : (typeof v === 'boolean' ? 'b' : 's'); }

  /* ★渡した相手の画面で ######## にしないための幅。
     Excelは日付を打つと自分で列を広げるが、こちらが幅を書かないと相手は
     ★既定の狭い幅(約8.4文字ぶん)★ で開く。「2026/8/31」は9文字なので必ず溢れる。
     2026-08-06 に司さんが実際に踏んだ（締め日・支払期限が ######## になった）。
     ・日付の列 … 日付が収まる幅を必ず付ける
     ・長い文字 … 切れて読めないので読める幅にする
     ・それ以外 … ★何もしない★（余計な幅を付けない）
     ・人が決めた幅は ★上書きしない★
     守り: tests/grid-colwidth.test.mjs */
  var CH_PX = 7, PAD_PX = 5;                 // 1文字ぶん ≒ 7px ＋ 余白5px（Excelの標準フォント）
  var LONG_TEXT_CH = 12;                     // これより長い文字は幅を付ける（短い見出しで列を伸ばさない）
  function widthPx(ch) { return Math.ceil(ch * CH_PX + PAD_PX); }
  /* 文字が食う「文字ぶん」。日本語は全角なので2倍数える。 */
  function textCh(s) {
    var n = 0, t = String(s == null ? '' : s);
    for (var i = 0; i < t.length; i++) n += (t.charCodeAt(i) > 0xFF) ? 2 : 1;
    return n;
  }
  var DATE_FMTS = ['m/d', 'mm/dd', 'yyyy/m/d', 'yyyy/mm/dd', 'yyyy-m-d', 'yyyy-mm-dd',
    'yyyy年m月d日', 'yyyy年mm月dd日', 'm月d日', 'm月d日(aaa)'];
  /* その1セルに必要な「文字ぶん」。要らなければ 0。 */
  function neededCh(cell) {
    if (!cell) return 0;
    var fmt = cell.numFmt || dateFmtFor(cell.v !== undefined && cell.v !== '' ? cell.v : cell.d);
    if (fmt && DATE_FMTS.indexOf(fmt) >= 0) return Math.max(textCh(fmt), 10);  // 「yyyy年m月d日」まで収まる
    var isF = typeof cell.f === 'string' && cell.f.charAt(0) === '=';
    if (isF) return 0;                        // 式の答えの長さは相手のExcelが決めるので触らない
    var raw = cell.v !== undefined && cell.v !== '' ? cell.v : cell.d;
    if (typeof raw !== 'string') return 0;
    var ch = textCh(raw);
    return ch > LONG_TEXT_CH ? ch : 0;
  }

  var STYLE_KEYS = ['bold', 'italic', 'underline', 'strike', 'color', 'bgColor', 'border'];
  function hasLostStyle(cell) {
    for (var i = 0; i < STYLE_KEYS.length; i++) {
      var v = cell[STYLE_KEYS[i]];
      if (v !== undefined && v !== null && v !== false && v !== '') return true;
    }
    return false;
  }

  /* グリッドの sheets[] → xlsx-io.writeBook が食う book
     グリッド: sheets[i] = { name, data: { 'r,c': {v,f,d,numFmt,merged,mergeEnd,…} }, colW: {ci:px} }
     ★セルの持ち方: f が '=' 始まりなら式。そうでなければ v が打ち込んだ生の値、d が表示。 */
  function gridToBook(sheets) {
    return {
      sheets: (sheets || []).map(function (sh) {
        var cells = {}, merges = [], cols = [];
        /* ★★溢れ(スピル)の 範囲を 先に 数える★★（2026-09-20）
             ★なぜ 要るか★
               溢れた 式は 頭の マスに だけ 式が 在り、先の マスは 値です。
               今までは 頭を ★普通の 1マスの 式★として 書いて いたので
               実Excel で 開くと 隣に 値が 在る ⇒★#SPILL!★ に なります（実測）。
             ★何を 足すか★（SheetJS に 口が 在る事を 実物で 数えた・2026-09-20）
               ・`F` ＝ `<f t="array" ref="A1:A3">` を 書かせる（頭の マスに だけ）
               ・`D` ＝ `<c cm="1">` を 書かせる＝★動く並び(dynamic array)の 印★
                 （`xl/metadata.xml` は SheetJS が いつも 書いて います＝904B・
                   `dynamicArrayProperties fDynamic="1"` 在り・Content_Types と rels にも 登録済み）
             ★範囲の 出し方★
               溢れの 先の マスだけが `_溢れ元` に 頭の 'r,c' を 持って います
               （頭には 付きません＝`_溢れを写す` が i===0&&j===0 を 飛ばす為）
               ⇒ 先を 集めて ★頭ごとの いちばん 右下★を 求めます。 */
        var 溢れ範囲 = {};
        Object.keys(sh.data || {}).forEach(function (key) {
          var c0 = sh.data[key] || {};
          var 元 = c0[SPILL_KEY];
          if (typeof 元 !== 'string' || !元) return;
          var q = key.split(','), qr = parseInt(q[0], 10), qc = parseInt(q[1], 10);
          if (isNaN(qr) || isNaN(qc)) return;
          var g = 元.split(','), hr = parseInt(g[0], 10), hc = parseInt(g[1], 10);
          if (isNaN(hr) || isNaN(hc)) return;
          var t = 溢れ範囲[元];
          if (!t) t = 溢れ範囲[元] = { r: hr, c: hc, maxR: hr, maxC: hc };
          if (qr > t.maxR) t.maxR = qr;
          if (qc > t.maxC) t.maxC = qc;
        });
        Object.keys(sh.data || {}).forEach(function (key) {
          var p = key.split(','), r = parseInt(p[0], 10), c = parseInt(p[1], 10);
          if (isNaN(r) || isNaN(c)) return;
          var cell = sh.data[key] || {};
          var isF = typeof cell.f === 'string' && cell.f.charAt(0) === '=';
          var out = {};
          if (isF) {
            out.f = cell.f;
            var cached = asValue(cell.d);                  // 計算済みの値(Excelは開いた瞬間これを見せ、再計算で上書きする)
            out.v = cached; out.t = typeOf(cached);
            /* ★溢れの 頭なら 範囲と 動く並びの 印を 付ける★
                 SheetJS は `e.F` が ★自分の 住所で 始まる時だけ★ `t="array" ref=` を
                 書きます ⇒ 頭に だけ 立てる（先の マスは 値の まま＝実Excel と 同じ形）。 */
            var 範 = 溢れ範囲[key];
            if (範) {
              out.F = addr(範.r, 範.c) + ':' + addr(範.maxR, 範.maxC);
              out.D = true;
            } else if (String(cell.d || '') === '#SPILL!') {
              /* ★★塞がれた 溢れ★★＝溢れ先が 1マスも 無い（印が 付いた マスが 0）
                   ★付けないと どう なるか★（2026-09-20 実Excel で 実測）
                     `cm` も `ref` も 無い ⇒ ★昔の 式★として 読まれ
                     ⇒★暗黙の 交差で 先頭だけ★ 返り ★D1 が 黙って 1★（ISNUMBER True）
                     ⇒★誤りを 出すべき 所で 数を 出す＝一番 悪い 形★
                     ⇒塞ぎを 消しても ★溢れ直しません★
                   ★自分 1マスの 動く並び★として 書けば
                     実Excel が 計算し直して ★自分で #SPILL! を 出します★
                   ★なぜ `ref` が 自分 1マス（D1:D1）か★
                     ㅁグリッドに ★本来の 広さが 残って いません★
                       （塞がれた 時は `_溢れ元` が 1つも 付かない）
                     ㅂ`ref="D1:D3"` は ★中身が 食い違います★
                       D2 は ★値を 持つ マス★なのに ★配列の 一部★にも なる */
              out.F = addr(r, c) + ':' + addr(r, c);
              out.D = true;
            }
          } else if (AyamariTeisuu && AyamariTeisuu.マスか(cell)) {
            /* ★誤りの 定数（#N/A を 値で 持つ）は Excel の 誤りで 書く★（2026-12-17 b1-hozon）
                 字（t:'s'）で 書くと 開き直した 時に 字＝合計に 入らない（画面は 誤り）。
                 ファイルの 字の マス（d字）は マスか が 外す＝字の まま。 */
            out.v = AyamariTeisuu.番号(cell.v); out.t = 'e'; out.w = AyamariTeisuu.字(cell.v);
          } else if (cell.d字 && typeof cell.v === 'string' && cell.v !== '' &&
                     cell.v.charAt(0) !== '=' && !Object.prototype.hasOwnProperty.call(cell, SPILL_KEY)) {
            /* ★写した 字の マス（d字）は 字で 書く★（2026-12-19 c0b-copy）＝asValue は '002' を 数 2 に 読む */
            out.v = cell.v; out.t = 's';
          } else if (頭印のマスか(cell)) {
            /* ★客が 打った 頭の ' は 字の 印（KIERU-2b-2x-c2）★＝Excel と 同じく ' を 外した 字で 書く・' だけは 空 */
            var 頭印の字 = cell.v.slice(1);
            if (頭印の字 === '') return;
            out.v = 頭印の字; out.t = 's';
          } else {
            var val = asValue(cell.v !== undefined && cell.v !== '' ? cell.v : cell.d);
            if (val === '' ) return;                        // 空セルは書かない
            out.v = val; out.t = typeOf(val);
          }
          if (cell.numFmt) out.z = cell.numFmt;             // ★表示形式は書ける(実測)
          /* ★日付は「数」で書くので、表示形式が無いと Excel で 46265 という裸の数字に見える。
             人が書式を決めていない時だけ、打った形（2026/8/31 か 2026-08-31）に合わせて付ける。
             ★人が選んだ書式は上書きしない。★ */
          else if (!isF && out.t !== 's' && dateFmtFor(cell.v !== undefined && cell.v !== '' ? cell.v : cell.d)) {
            out.z = dateFmtFor(cell.v !== undefined && cell.v !== '' ? cell.v : cell.d);
          }
          /* ★桁区切りで打った物も同じ（1,234 を数で書くので、書式が無いと相手の画面から桁区切りが消える）★ */
          else if (!isF && typedNumFmt(cell.v !== undefined && cell.v !== '' ? cell.v : cell.d)) {
            out.z = typedNumFmt(cell.v !== undefined && cell.v !== '' ? cell.v : cell.d);
          }
          cells[addr(r, c)] = out;
          if (cell.merged && cell.mergeEnd) {
            merges.push({ s: { r: cell.merged.r, c: cell.merged.c }, e: { r: cell.mergeEnd.r, c: cell.mergeEnd.c } });
          }
        });
        /* ★列ごとに「入りきらない物」があれば幅を付ける（######## を出さない）。
           人が決めた幅があれば、そちらが勝つ（下で上書きする）。 */
        var need = {};
        Object.keys(sh.data || {}).forEach(function (key) {
          var p = key.split(','), r2 = parseInt(p[0], 10), c2 = parseInt(p[1], 10);
          if (isNaN(r2) || isNaN(c2)) return;
          var ch = neededCh(sh.data[key]);
          if (ch > (need[c2] || 0)) need[c2] = ch;
        });
        Object.keys(need).forEach(function (ci) {
          var i = parseInt(ci, 10);
          if (!isNaN(i)) cols[i] = { wpx: widthPx(need[ci]) };
        });
        Object.keys(sh.colW || {}).forEach(function (ci) {
          var i = parseInt(ci, 10);
          if (!isNaN(i)) cols[i] = { wpx: sh.colW[ci] };    // ★人が決めた幅が最優先(実測で書ける)
        });
        for (var i = 0; i < cols.length; i++) if (!cols[i]) cols[i] = {};
        return { name: sh.name || 'Sheet1', cells: cells, merges: merges, cols: cols };
      })
    };
  }

  /* 書き出す前に「何が落ちるか」を集める。opts.isArrayFormula(sheetIdx, r, c) -> bool */
  function exportWarnings(sheets, opts) {
    opts = opts || {};
    var isArr = opts.isArrayFormula || function () { return false; };
    var styleCells = [], arrayCells = [];
    (sheets || []).forEach(function (sh, si) {
      Object.keys(sh.data || {}).forEach(function (key) {
        var p = key.split(','), r = parseInt(p[0], 10), c = parseInt(p[1], 10);
        if (isNaN(r) || isNaN(c)) return;
        var cell = sh.data[key] || {};
        var where = (sh.name || 'Sheet1') + '!' + addr(r, c);
        if (hasLostStyle(cell)) styleCells.push(where);
        if (typeof cell.f === 'string' && cell.f.charAt(0) === '=' && isArr(si, r, c)) arrayCells.push(where);
      });
    });
    var out = [];
    if (styleCells.length) {
      out.push({
        kind: 'style-lost', cells: styleCells,
        msg: '太字・文字色・背景色・罫線はExcelファイルに入りません'
          + '（表示形式・セルの結合・列幅は入ります）: ' + listCells(styleCells)
      });
    }
    if (arrayCells.length) {
      out.push({
        kind: 'array-spill', cells: arrayCells,
        /* ★★2026-09-10 に 字を 直しました（★半分だけ 本当に なって いた★）★★
           ★溢れ（1つの 式が 何マスにも 広がる）を 画面に 出すように した★ので
           書き出す 中身が 変わりました。★実Excel で 開いて 確かめて います★:
             前 … C1 に 式だけ ／ ★C2〜C5 は 空★
             後 … C1 に 式 ／ ★C2〜C5 に 2,3,4,5 が 入る★（ただの 数として）
           ⇒★値は 渡ります★（前は 消えて いました）＝★前より 良く なって います★
           ⇒ ただし ★Excel の 側で 溢れ直しは しません★（ただの 数なので）
           ⇒ 前の 字「1セル分の値になります」は ★式の 事だけ★で
             ★残りの 値も 渡る★事を 言って いませんでした＝★半分だけ 本当★ */
        msg: '配列を返す式が' + arrayCells.length + '件あります。'
          + 'Excelでは【式は1セル分】になり、【広がった先の値は ただの数として入ります】'
          + '（Excel側で widening し直しはしません）: ' + listCells(arrayCells)
      });
    }
    return out;
  }

  // 番地は最大8件まで出し、それ以上は「ほか◯件」にする(客が自分で直せる形にしつつ、長すぎない)
  function listCells(list) {
    var head = list.slice(0, 8).join(', ');
    return list.length > 8 ? head + ' ほか' + (list.length - 8) + '件' : head;
  }

  return { gridToBook: gridToBook, exportWarnings: exportWarnings, addr: addr, asValue: asValue, listCells: listCells, dateFmtFor: dateFmtFor, dateSerial: dateSerial };
}));
