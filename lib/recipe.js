/* recipe.js — ★6 レシピ＝手順を覚えて、2回目からは AIを呼ばない★（純関数・0円）
 *
 *  ★決まり（司さん／指示役 2026-08-25〜26）★
 *    ・★AIに送るのは 列名＋見本3行＋機械が作った構造の要約★（客の全データは送らない）
 *    ・★返ってくるのは「手順」★（答えではない）
 *    ・★実行は Exally の中で 全行に 決定論で★／★実行に上限を置かない★
 *    ・★2回目からは AIを呼ばない★＝同じ形の表なら 覚えた手順を そのまま当てる
 *    ・★「前と同じ事」は AIを呼ぶ前に 機械が当てる★
 *      当てられなければ ★普通にAIを呼ぶ★（★黙って外さない★＝当てられなかった事を出す）
 *
 *  ★手順は 決められた形だけ★（AIが何を返しても、この一覧に無い物は 断る）
 *    式の列を足す ／ 列の名前を変える ／ 列を消す ／ 並べ替え
 *  ★断るのは 安全のため★＝AIの返事を そのまま実行しない。
 */
(function (root) {
  'use strict';

  var 列の字 = function (c) {
    var s = '';
    c = Number(c);
    while (c >= 0) { s = String.fromCharCode(65 + (c % 26)) + s; c = Math.floor(c / 26) - 1; }
    return s;
  };

  /* ══ ①機械が 0円で作る「要約」══════════════════════════════
     ★これが AIへ渡す物の全部★（客の中身は 見本3行だけ） */
  /* ★見出しの見つけ方は 借りる（自分で書かない）★
     ＝2つ在ると、片方だけ直った時に ★覚えた物が 当たらなくなる★。 */
  var CH = (typeof require === 'function' && typeof module === 'object')
    ? require('./chizu.js')
    : root.Chizu;
  /* ★並べ替えの順は lib/grid-sort.js が正本★（実Excelを動かして測った真値）＝ここで書かない。
     ★期間の決め方は lib/kikan.js が正本★（Timeally の締め期間を 借りた物）＝ここで書かない。 */
  var GS = (typeof require === 'function' && typeof module === 'object')
    ? require('./grid-sort.js')
    : root.GridSort;
  var KI = (typeof require === 'function' && typeof module === 'object')
    ? require('./kikan.js')
    : root.Kikan;
  /* ★誤りの 定数の 一覧は lib/ayamari-teisuu.js の 1か所★（2026-12-18 b1-keisan・値だけ写す で 使う） */
  var AT = (typeof require === 'function' && typeof module === 'object')
    ? require('./ayamari-teisuu.js')
    : root.AyamariTeisuu;
  /* ★式を 動かした先で 参照を ずらすのは lib/cond-format.js の 式をずらす が正本★（2026-11-03）
     ＝book.html の shiftFormula も これを呼ぶだけ（KIERU-2b-1・2026-12-21 で 1本に）。★2本目を 書かない★。
     ★実Excel 16.0 に 押させて 測った（2026-11-03・COM）★
       並べ替え ... 4行目の =B4*2 と =B3 が 2行目へ 動くと ★=B2*2 と =B1★（相対は 動いた行数だけ ずれる）
                  =$B$2 は そのまま
       .Copy    ... C2:C3（=B2*2）を F5 へ ⇒ ★F5 =E5*2・F6 =E6*2★／=$B$2 は そのまま
     ★ずらさずに 運ぶと 別の行の 数を 指す★＝並べ替えた 給料表で 隣の人の 額で 計算する（黙って 違う数）。 */
  var CF = (typeof require === 'function' && typeof module === 'object')
    ? require('./cond-format.js')
    : root.CondFormat;
  /* ★並べ替えでは シート名つきの参照（=Kintai!C4・='R7'!A4・自分のシート名つき =Main!B4）は 動かさない★
     （実Excel 16.0 の Range.Sort・2026-11-03 対立役が COM で 測った）。★写す（.Copy）では 動く★＝決まりが 2つ */
  var 並べ替えの決まり = { シート名つきは動かさない: true };
  /* ★12-17 RECIPE-NAMAE★ 倉庫に 名前を置かない（給料表の見出し＝人の名前・客の頼みの字）。
     鍵（指紋・頼み）は SHA-256 にしてから 置く＝「前と同じか」は 鍵どうしで 当てる（同期）。 */
  var SH = (typeof require === 'function' && typeof module === 'object')
    ? require('./sha256.js')
    : root.Sha256;
  var 鍵の頭 = 'h1:';
  /* ★sha256 が 読めない時は 鍵を作らない（''）★＝当てない・覚えない だけで 落とさない（AIの道は 止めない） */
  function 鍵にする(s) { return (SH && SH.sha256hex) ? 鍵の頭 + SH.sha256hex(String(s == null ? '' : s)) : ''; }
  /* ★鍵の形は 見出しを 区切り字（\u0001）で つなぐ★（「ab」「c」と「a」「bc」を 同じ形に しない＝別の人の列を 切り出さない） */
  function 形の鍵(要約) {
    if (!指紋(要約)) return '';
    return 鍵にする('列' + 要約.列.length + '\u0001' + 要約.列.map(function (c) { return String(c.名); }).join('\u0001'));
  }
  function 頼みの鍵(s) { var t = 頼みの形(s); return t ? 鍵にする(t) : ''; }
  /* 覚えた物（鍵の形）が 今の表に 当たるか。★鍵の無い 古い形（画面の中だけの物）は 列の名前で くらべる★ */
  function 形が当たるか(要約, R) {
    if (!R) return false;
    if (typeof R.指紋 === 'string' && R.指紋.indexOf(鍵の頭) === 0) return 形の鍵(要約) !== '' && 形の鍵(要約) === R.指紋;
    return 同じ形か(要約, R.要約);
  }
  /* ★手順の中の 見出しの字を 印（\uE000列の字\uE001）に 置き換える★＝名前を 置かずに 覚える。
     同じ鍵＝見出しが 1字も 違わない ので、戻す時に 今の見出しの字へ そのまま 戻る。
     ★1回の 読み進みで 置き換える★（長い見出しから 試す・置いた印の中を もう一度 見ない） */
  var 印の始 = '\uE000', 印の終 = '\uE001';
  function 見出したち(要約) {
    var 出 = [];
    var 列 = (要約 && 要約.列) || [];
    for (var i = 0; i < 列.length; i++) {
      var 名 = String(列[i].名 == null ? '' : 列[i].名);
      if (!名 || 名 === '（見出し無し）') continue;
      出.push({ 名: 名, 字: 列[i].字 || 列の字(i) });
    }
    出.sort(function (a, b) { return b.名.length - a.名.length; });
    return 出;
  }
  function 字を隠す(s, 見) {
    var 出 = '', i = 0;
    while (i < s.length) {
      var 当 = null;
      for (var k = 0; k < 見.length; k++) {
        if (s.substr(i, 見[k].名.length) === 見[k].名) { 当 = 見[k]; break; }
      }
      if (当) { 出 += 印の始 + 当.字 + 印の終; i += 当.名.length; } else { 出 += s.charAt(i); i++; }
    }
    return 出;
  }
  function 中を変える(x, f) {
    if (typeof x === 'string') return f(x);
    if (Array.isArray(x)) return x.map(function (y) { return 中を変える(y, f); });
    if (x && typeof x === 'object') {
      var o = {};
      for (var k in x) if (Object.prototype.hasOwnProperty.call(x, k)) o[k] = 中を変える(x[k], f);
      return o;
    }
    return x;
  }
  function 印が在るか(x) {
    var 在る = false;
    中を変える(x, function (s) { if (s.indexOf(印の始) >= 0 || s.indexOf(印の終) >= 0) 在る = true; return s; });
    return 在る;
  }
  /** ★覚えた手順を 今の表の見出しで 戻す★ @returns {{ok:boolean, 手順:Array, なぜ:string}} */
  function 手順を戻す(手順, 要約) {
    var 列 = (要約 && 要約.列) || [];
    var 駄目 = '';
    var 戻 = 中を変える(手順 || [], function (s) {
      return s.replace(/\uE000([A-Z]{1,3})\uE001/g, function (all, 字) {
        var c = 列の番号(字);
        var 名 = (c >= 0 && 列[c]) ? String(列[c].名 == null ? '' : 列[c].名) : '';
        if (!名 || 名 === '（見出し無し）') { 駄目 = 字; return all; }
        return 名;
      });
    });
    if (駄目 || 印が在るか(戻)) return { ok: false, 手順: [], なぜ: '覚えた手順の 列 ' + (駄目 || '?') + ' が 今の表に ありません' };
    return { ok: true, 手順: 戻, なぜ: '' };
  }

  function 要約を作る(sheet, opt) {
    opt = opt || {};
    var 見本の行数 = opt.見本の行数 || 3;
    var data = (sheet && sheet.data) || {};
    var 最大行 = -1, 最大列 = -1;
    for (var k in data) {
      if (!Object.prototype.hasOwnProperty.call(data, k)) continue;
      var p = k.split(',');
      var r = Number(p[0]), c = Number(p[1]);
      if (r > 最大行) 最大行 = r;
      if (c > 最大列) 最大列 = c;
    }
    /* ★見出しは 1行目とは限らない★（実物の給料表は 2行目・売上表は 4行目）。
       ★日付や数を 見出しにしない★＝来月には 変わる字を 覚えの鍵にすると 当たらなくなる。 */
    var み = (CH && CH.見出しの行を探す) ? CH.見出しの行を探す(data, 最大列, 5) : { 行: 0, 数: 0 };
    var 見出しの行 = (み.行 >= 0 && み.数 > 0) ? み.行 : 0;
    var 言葉か = (CH && CH.言葉らしいか) ? CH.言葉らしいか : function () { return true; };
    var 列 = [];
    for (var ci = 0; ci <= 最大列; ci++) {
      var セル = data[見出しの行 + ',' + ci];
      var 見出し = 言葉か(セル) ? 値(data, 見出しの行, ci) : '';
      列.push({
        字: 列の字(ci),
        名: (見出し === '' ? '（見出し無し）' : String(見出し)),
        型: 列の型(data, ci, 最大行),
      });
    }
    var 見本 = [];
    for (var ri = 見出しの行 + 1; ri <= Math.min(最大行, 見出しの行 + 見本の行数); ri++) {
      var 行 = [];
      for (var cj = 0; cj <= 最大列; cj++) 行.push(String(値(data, ri, cj)));
      見本.push(行);
    }
    return {
      シート: (sheet && sheet.name) || '',
      行数: 最大行 + 1,
      見出しの行: 見出しの行,
      列数: 最大列 + 1,
      列: 列,
      見本: 見本,
      式の数: 式の数(data),
    };
  }

  /* ★ずらすのは '=' で始まる 式だけ★（12-17 ONE LIST (a)）＝打った字 'B2'・'A9' は f にも 同じ字が入る（book.html の setCell）。
     f が 在るだけで ずらすと 並べ替え・丸ごと写すで 客の 番号が 別の番地や #REF! に 書き換わる。
     実Excel 16.0（COM 実測）＝字は そのまま・式だけ ずれる。画面の並べ替え（book.html）と 値だけ写す（下の 写す値を読む）と 同じ 見方。 */
  function 式の字か(f) { return typeof f === 'string' && f.charAt(0) === '='; }
  function 値(data, r, c) {
    var cell = data[r + ',' + c];
    if (!cell) return '';
    if (cell.v === undefined || cell.v === null) return '';
    return cell.v;
  }
  function 列の型(data, c, 最大行) {
    var 数 = 0, 字 = 0, 日 = 0;
    for (var r = 1; r <= 最大行 && r <= 200; r++) {
      var v = 値(data, r, c);
      if (v === '') continue;
      if (typeof v === 'number') 数++;
      else if (/^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(String(v))) 日++;
      else 字++;
    }
    if (数 > 字 && 数 > 日) return '数';
    if (日 > 字 && 日 > 数) return '日付';
    if (字) return '文字';
    return '空';
  }
  function 式の数(data) {
    var n = 0;
    for (var k in data) {
      if (!Object.prototype.hasOwnProperty.call(data, k)) continue;
      var f = data[k] && data[k].f;
      if (f && String(f).charAt(0) === '=') n++;
    }
    return n;
  }

  /* ══ ②「前と同じ事」を AIを呼ぶ前に 当てる ══════════════════
     ★形が同じ＝列の名前と並びが同じ★（行数や中身は 変わってよい＝毎月 中身は変わる） */
  function 指紋(要約) {
    if (!要約 || !要約.列) return '';
    var 名 = [];
    for (var i = 0; i < 要約.列.length; i++) 名.push(要約.列[i].名);
    return 名.join('');
  }
  function 同じ形か(A, B) {
    return !!A && !!B && 指紋(A) === 指紋(B) && 指紋(A) !== '';
  }
  /**
   * ★覚えた手順の中から 今の表に当たる物を探す★
   * @returns {{見つかった:boolean, レシピ:Object|null, なぜ:string}}
   *   ★見つからなかった理由を 必ず返す（黙って外さない）★
   */
  function 当ててみる(要約, 覚えた物) {
    var 一覧 = 覚えた物 || [];
    if (!一覧.length) return { 見つかった: false, レシピ: null, なぜ: 'まだ 覚えた手順が ありません' };
    for (var i = 一覧.length - 1; i >= 0; i--) {
      if (形が当たるか(要約, 一覧[i])) {
        return { 見つかった: true, レシピ: 一覧[i], なぜ: '前と 同じ形の表です（列の名前と並びが 同じ）' };
      }
    }
    return { 見つかった: false, レシピ: null, なぜ: '列の名前か 並びが 前と違います' };
  }

  /* ══ ③AIへ渡す物（★小さい★）══════════════════════════════ */
  function AIへ渡す物(要約, 頼み) {
    var 行 = [];
    行.push('次の表について、やる事の「手順」だけを JSON で返してください。答えの値は返さないでください。');
    行.push('');
    行.push('# 表');
    行.push('シート: ' + 要約.シート + '（' + 要約.行数 + '行 × ' + 要約.列数 + '列・式 ' + 要約.式の数 + '本）');
    行.push('列: ' + 要約.列.map(function (c) { return c.字 + '=' + c.名 + '(' + c.型 + ')'; }).join(' / '));
    行.push('見本(先頭' + 要約.見本.length + '行): ');
    for (var i = 0; i < 要約.見本.length; i++) 行.push('  ' + 要約.見本[i].join(' | '));
    行.push('');
    行.push('# やりたい事');
    行.push(String(頼み || ''));
    行.push('');
    行.push('# 返し方（この形以外は 使いません）');
    行.push('{"手順":[ {"種類":"式の列を足す","見出し":"…","式":"=A{行}*2"},');
    行.push('          {"種類":"列の名前を変える","元":"A","新":"…"},');
    行.push('          {"種類":"列を消す","列":"C"},');
    行.push('          {"種類":"並べ替え","列":"B","向き":"昇順"},');
    行.push('          {"種類":"写す","元":"A1:D9","先":"F1","値だけ":true},');
    行.push('          {"種類":"切り出す","人":"（見出しの名前）","月":"2026-01","始まりの日":1} ]}');
    行.push('写す … 同じシートの中だけ。値だけ が true なら 式は 値にして 写します。');
    行.push('切り出す … その人の列と 日付の行だけを 新しいシートに出します。');
    行.push('始まりの日 … 1なら その月まるごと。10なら 前の月の10日〜その月の9日。');
    行.push('式の {行} は その行の番号に置き換えます。');
    return 行.join('\n');
  }

  /* ══ ④AIの返事を「手順」として読む（★決めた形以外は 断る★）══ */
  var 使える種類 = ['式の列を足す', '列の名前を変える', '列を消す', '並べ替え', '切り出す', '写す'];
  function 手順を読む(text) {
    var s = String(text == null ? '' : text);
    var m = s.match(/\{[\s\S]*\}/);
    if (!m) return { ok: false, 手順: [], なぜ: '手順が 返ってきませんでした' };
    var o;
    try { o = JSON.parse(m[0]); } catch (e) { return { ok: false, 手順: [], なぜ: '手順の形が 読めませんでした' }; }
    var 生 = (o && o.手順) || [];
    if (!生.length) return { ok: false, 手順: [], なぜ: '手順が 1つも ありませんでした' };
    var 出 = [], 断った = [];
    for (var i = 0; i < 生.length; i++) {
      var t = 生[i] || {};
      if (使える種類.indexOf(t.種類) < 0) { 断った.push(String(t.種類)); continue; }
      if (t.種類 === '式の列を足す') {
        if (!t.見出し || !t.式 || String(t.式).charAt(0) !== '=') { 断った.push('式の列を足す（中身が足りない）'); continue; }
      }
      if (t.種類 === '列の名前を変える' && (!t.元 || !t.新)) { 断った.push('列の名前を変える（中身が足りない）'); continue; }
      if (t.種類 === '列を消す' && !t.列) { 断った.push('列を消す（中身が足りない）'); continue; }
      if (t.種類 === '並べ替え' && !t.列) { 断った.push('並べ替え（中身が足りない）'); continue; }
      if (t.種類 === '写す' && (!範囲を読む(t.元) || !範囲を読む(t.先))) {
        断った.push('写す（どこから どこへか が 読めない）'); continue;
      }
      出.push(t);
    }
    if (!出.length) return { ok: false, 手順: [], なぜ: '使える手順が ありませんでした（' + 断った.join('・') + '）', 断った: 断った };
    return { ok: true, 手順: 出, なぜ: '', 断った: 断った };
  }

  /* ══ ⑤手順を 全行に 決定論で 当てる ══════════════════════
     ★変える所を返すだけ★＝実際に書き換えるのは 画面（差分プレビューを通す） */
  function 手順を当てる(sheet, 手順, opt) {
    opt = opt || {};
    var data = (sheet && sheet.data) || {};
    /* ★見出しの行は 1行目とは限らない★（実物の給料表は 2行目）。
       ★実際に押して 見つけた（2026-08-27）★＝見出しを 1行目（表の題）に書き、
         本当の見出しの行に 式を書いていた。⇒ 見出しの行を 探してから 当てる。 */
    var 見出しの行 = opt.見出しの行;
    if (見出しの行 === undefined || 見出しの行 === null) {
      var 端 = -1;
      for (var k0 in data) {
        if (!Object.prototype.hasOwnProperty.call(data, k0)) continue;
        var c0 = Number(k0.split(',')[1]);
        if (c0 > 端) 端 = c0;
      }
      var み = (CH && CH.見出しの行を探す) ? CH.見出しの行を探す(data, 端, 5) : { 行: 0, 数: 0 };
      見出しの行 = (み.行 >= 0 && み.数 > 0) ? み.行 : 0;
    }
    var 最大行 = -1, 最大列 = -1;
    for (var k in data) {
      if (!Object.prototype.hasOwnProperty.call(data, k)) continue;
      var p = k.split(',');
      if (Number(p[0]) > 最大行) 最大行 = Number(p[0]);
      if (Number(p[1]) > 最大列) 最大列 = Number(p[1]);
    }
    var 変える = {};
    /* ★12-17 ATAI 本番前の止め1★ 並べ替えが 溢れ先から 運んだ 物（番地→運んだ その物）。
       運ぶ先は {v:''} で 溢れの印も 答えも 落ちる＝値だけ写すが 黙って 空を 写していた。
       読む時に ★変える の 物と 同じ時だけ★ 分からない と 見る（後の手順が 上書きしたら 外れる）。 */
    var 溢れを運んだ = {};
    var なに = [];
    var 出すシート = [];
    var 次の列 = 最大列 + 1;
    /* ★12-17 MULTISORT v5★ 前の手順が 書き換えた後の 並べ替えは まだ 当てない（レシピ全部を 止める）。
       並べ替えは ★元の表★を 読むので、列を消す／写す／並べ替え の後に 来ると 消した列が 生き返る・
       写した値が 消える・人の行が 重なる（本番の lib で 引き直した）。
       ★並べ替えの前に 置いてよい物だけを 書く★（種類が 増えた日に 黙って 通さない）＝
         式の列を足す（右の 新しい列だけ・並べ替えで 一緒に 動かす）／列の名前を変える（見出しの行だけ）／
         切り出す（表に 何も 書かない）。 */
    var 並べ替えの前に置ける = ['式の列を足す', '列の名前を変える', '切り出す'];
    var 前の種類 = [];
    var 足した列 = {};
    function 止める(t, 訳) {
      return { 変える: {}, なに: [], 何行: 最大行 - 見出しの行, 見出しの行: 見出しの行,
        出すシート: [], 止めた: { 手順: 手順の名前(t), 訳: 訳 } };
    }
    for (var i = 0; i < 手順.length; i++) {
      var t = 手順[i];
      if (t.種類 === '並べ替え') {
        for (var pi = 0; pi < 前の種類.length; pi++) {
          if (並べ替えの前に置ける.indexOf(前の種類[pi]) < 0) {
            return 止める(t, '前の手順で 書き換えた後の 並べ替えは まだ できません');
          }
        }
        /* ★このレシピの 前の手順で 足した列★を 鍵にすると 値が まだ 分からない（式だけ）＝止める */
        if (Object.prototype.hasOwnProperty.call(足した列, 列の番号(t.列))) {
          return 止める(t, '前の手順で 足した列では まだ 並べ替えられません');
        }
      }
      前の種類.push(t.種類);
      if (t.種類 === '式の列を足す') {
        var c = 次の列++;
        足した列[c] = true;
        変える[見出しの行 + ',' + c] = { v: String(t.見出し) };
        for (var r = 見出しの行 + 1; r <= 最大行; r++) {
          変える[r + ',' + c] = { f: String(t.式).replace(/\{行\}/g, String(r + 1)) };
        }
        なに.push('列 ' + 列の字(c) + ' に「' + t.見出し + '」を足す（' + (最大行 - 見出しの行) + '行）');
      } else if (t.種類 === '列の名前を変える') {
        var ci = 列の番号(t.元);
        if (ci < 0) continue;
        変える[見出しの行 + ',' + ci] = { v: String(t.新) };
        なに.push('列 ' + t.元 + ' の名前を「' + t.新 + '」にする');
      } else if (t.種類 === '列を消す') {
        var cj = 列の番号(t.列);
        if (cj < 0) continue;
        for (var r2 = 0; r2 <= 最大行; r2++) 変える[r2 + ',' + cj] = { v: '' };
        なに.push('列 ' + t.列 + ' を空にする（' + (最大行 + 1) + '行）');
      } else if (t.種類 === '並べ替え') {
        /* ★2026-08-27 指示役の指摘★＝ここは 名前を出すだけで ★1セルも 動かしていなかった★
           （「何も見ていないのに緑」に近い形）。⇒ ★実際に 並べ替える★。
           ★順は lib/grid-sort.js が正本★（実Excelを動かして測った真値）＝ここで くらべ方を書かない。 */
        var ck = 列の番号(t.列);
        if (ck < 0 || !GS || !GS.order) continue;
        /* ★式を ずらす 道具が 無い時は 並べ替えない★（ずらさずに 運ぶと 黙って 違う数になる） */
        if (!CF || !CF.式をずらす) { なに.push('列 ' + t.列 + ' の並べ替えは やめました（式を ずらす 道具が 読めません）'); continue; }
        var 頭 = 見出しの行 + 1;
        if (最大行 < 頭) continue;
        var 元の行 = [];
        for (var r3 = 頭; r3 <= 最大行; r3++) 元の行.push(r3);
        var 鍵 = 元の行.map(function (rr) { return data[rr + ',' + ck] || { v: '' }; });
        var 順 = GS.order(鍵, (t.向き === '降順') ? 'desc' : 'asc');
        var 動いた = 0;
        /* ★v5★ 前の手順で 足した 式の列（最大列より右）も 一緒に 動かす＝実Excel と同じ。
           動かさないと 別の行を指す参照（=B{行}-B2）が Excel と違う数になる（実Excel 16.0 で 測った）。
           ★先に 全部 写し取ってから 書く★（読みながら 書くと 動いた先を また 読む）。 */
        var 右端 = 次の列 - 1;
        var 写し = {};
        for (var sr = 0; sr < 元の行.length; sr++) {
          for (var sc = 0; sc <= 右端; sc++) {
            var 番 = 元の行[sr] + ',' + sc;
            写し[番] = Object.prototype.hasOwnProperty.call(変える, 番) ? 変える[番] : data[番];
          }
        }
        for (var q = 0; q < 順.length; q++) {
          var 元 = 元の行[順[q]], 先 = 頭 + q;
          if (元 === 先) continue;
          動いた++;
          for (var cc = 0; cc <= 右端; cc++) {
            var もと = 写し[元 + ',' + cc];
            /* ★式は 値に潰さずに運ぶ★＝運んだ先で 計算し直す。
               ★相対の参照は 動いた行数だけ ずらす★（実Excel の並べ替えと同じ・上の CF の注記） */
            変える[先 + ',' + cc] = もと
              ? (式の字か(もと.f) ? { f: CF.式をずらす(もと.f, 先 - 元, 0, 並べ替えの決まり) } : もと.f ? { f: もと.f } : { v: (もと.v === undefined ? '' : もと.v) })
              : { v: '' };
            if (もと && Object.prototype.hasOwnProperty.call(もと, '_溢れ元')) 溢れを運んだ[先 + ',' + cc] = 変える[先 + ',' + cc];
          }
        }
        なに.push('列 ' + t.列 + ' で ' + (t.向き || '昇順') + 'に並べ替える（'
          + 元の行.length + '行のうち ' + 動いた + '行が 動く）');
      } else if (t.種類 === '写す') {
        /* ★同じシートの中で 写す★（マクロで よく出る書き方）
             例）Range("A1:D9").Copy Destination:=Range("F1")
                 Range("F1:I9").Value = Range("A1:D9").Value
           ★別のシートへ 写すのは ここでは しない★＝取り出す側で 断る
             （勝手に 同じシートへ 当てると ★別の所を 書き換える★事になる）。
           ★値だけ★の時は 式を 値に する（.Value = .Value と 同じ）。
           ★丸ごと★の時は 式を そのまま 運ぶ（.Copy と 同じ）。 */
        var 元範 = 範囲を読む(t.元), 先範 = 範囲を読む(t.先);
        if (!元範 || !先範) continue;
        /* ★式ごと 写す時は 参照を ずらす★（.Copy と 同じ）。道具が 無ければ 写さない（黙って 違う所を 指さない） */
        if (!t.値だけ && (!CF || !CF.式をずらす)) { なに.push(t.元 + ' を ' + t.先 + ' へ 写すのは やめました（式を ずらす 道具が 読めません）'); continue; }
        var 行ずれ = 先範.始行 - 元範.始行, 列ずれ = 先範.始列 - 元範.始列;
        /* ★12-17 ATAI★ 前の手順が 書いたか は ★この手順の 頭で 1回だけ★ 見る
           （セルごとに 見ると 自分が 写した 1つ目で 2つ目が 止まる）。 */
        var 前に書いた = Object.keys(変える).length > 0;
        /* ★12-17 ATAI★ 元は ★書く前に 全部 写し取る★＝元と先が 重なっても 元を 写す（実Excel と同じ）。
           前は 1セル 書くたびに 読んでいたので A2:A3(1,2)→A3 が 1,1 に なった。 */
        var 元の写し = [];
        for (var wr = 0; wr <= 元範.終行 - 元範.始行; wr++) {
          for (var wc = 0; wc <= 元範.終列 - 元範.始列; wc++) {
            /* ★1つ前の手順の 結果を 写す★＝手順は 上から 順に 起きる。
               ★実機で 押して 見つけた（2026-08-28）★＝元の表だけを 見ていたので、
                 並べ替えの ★後★に 写しても ★並べ替える前の 並び★を 写していた。
                 （Excelの マクロは 並べ替えた後の 物を 写す） */
            var 元番地 = (元範.始行 + wr) + ',' + (元範.始列 + wc);
            元の写し.push({ wr: wr, wc: wc, 番地: 元番地,
              から: Object.prototype.hasOwnProperty.call(変える, 元番地) ? 変える[元番地] : data[元番地] });
          }
        }
        var 写した = 0;
        var 値たち = [];
        if (t.値だけ) {
          for (var vi = 0; vi < 元の写し.length; vi++) {
            var 読 = 溢れを運んだ[元の写し[vi].番地] && 溢れを運んだ[元の写し[vi].番地] === 元の写し[vi].から
              ? { 止める: '前の手順の 後の 式の 値は まだ 分からないので 写せません' }
              : 写す値を読む(元の写し[vi].から, 前に書いた, sheet);
            if (読.止める) return 止める(t, 読.止める);
            値たち.push(読.値);
          }
        }
        for (var wi = 0; wi < 元の写し.length; wi++) {
          var から = 元の写し[wi].から;
          var さき = (先範.始行 + 元の写し[wi].wr) + ',' + (先範.始列 + 元の写し[wi].wc);
          if (t.値だけ) 変える[さき] = { v: 値たち[wi] };
          else {
            変える[さき] = から
              ? (式の字か(から.f) ? { f: CF.式をずらす(から.f, 行ずれ, 列ずれ) } : から.f ? { f: から.f } : { v: (から.v === undefined ? '' : から.v) })
              : { v: '' };
          }
          写した++;
        }
        なに.push(t.元 + ' を ' + t.先 + ' へ 写す（' + 写した + 'か所'
          + (t.値だけ ? '・値だけ' : '') + '）');
      } else if (t.種類 === '切り出す') {
        /* ★切り出しは 別のシートに出す★＝元の表は 1セルも 触らない（原本を触らない）。
           ここでは 何を出すかを 決めるだけ。作るのは 画面（見せてから）。 */
        /* ★12-17 ATAI★ 切り出しは ★元の表★を 読む＝前の手順で 書いた後だと 書く前の 値・並びを 出す＝止める */
        if (Object.keys(変える).length > 0) return 止める(t, '前の手順で 書き換えた後の 切り出しは まだ できません');
        var 出 = 切り出す(sheet, t, { 見出しの行: 見出しの行 });
        if (!出) continue;
        出すシート.push(出);
        なに.push(出.なに);
      }
    }
    return { 変える: 変える, なに: なに, 何行: 最大行 - 見出しの行, 見出しの行: 見出しの行,
      出すシート: 出すシート };
  }
  /* ══ ★切り出す（1人分 × 何月分）★ ══════════════════════════
     ★司さんの言葉（2026-08-27）★
       「今 同じシートに複数人 あるやろ？ ワンクリックで 1人分と 何月分って 分けて表示もさせれるん？」
     ★実物の形（読んで 数えた）★
       給料表 … 1行目=表の題／2行目=見出し（日付・見本一四・架空二…）／3行目〜=日付と金額
       ⇒ ★1人分＝列を1本 抜く★（行を絞るのではない）
       ⇒ ★何月分＝日付の行を 期間で絞る★
     ★期間の決め方は lib/kikan.js（Timeally が正本）★／★見出しは lib/chizu.js の道具★
     ★元の表は 1セルも 触らない★＝新しいシートの中身を 返すだけ。 */
  /** ★セルの本当の値★（★実際に押して 見つけた 2026-08-27★）
   *  画面では ★式のセルは v が空★で、計算した値は d に入る（例 {v:'', f:'=D1', d:'46023'}）。
   *  v だけを見ていたので ★実物の給料表で「日付の列が 見つかりません」と言って 外れた★。
   *  ⇒ ★v が空なら d を見る★（部品の試験だけでは 出なかった＝画面で押して 出た穴）。 */
  function セルの値(cell) {
    if (!cell) return '';
    if (cell.v !== undefined && cell.v !== null && cell.v !== '') return cell.v;
    if (cell.d !== undefined && cell.d !== null && cell.d !== '') return cell.d;
    return '';
  }

  /** ★日付らしい値か★（★小さい数を 日付にしない★）
   *  ＝Excelの通し番号は 1 でも「1900-01-01」になる。1・2・3 が並ぶ ★点数や 個数の列★を
   *    日付の列と 間違えた（実測 2026-08-28）。
   *  ⇒ ★20000（1954年）より 前の通し番号は 日付として 数えない★。
   *    字で書かれた日付（'2026-01-05'）は そのまま 日付として 数える。 */
  function 日付らしいか(v) {
    if (!KI) return false;
    var ymd = KI.日付に直す(v);
    if (!ymd) return false;
    if (typeof v === 'number' || /^\d+(\.\d+)?$/.test(String(v).trim())) {
      return Number(v) >= 20000;
    }
    return true;
  }

  /** ★日付の列は「近い日が 並んでいる」★（★金額の列を 日付にしない★）
   *  ★実測 2026-08-28★＝給料明細のシートで 56,647円 や 7,475円 が
   *    「2055年」「1920年」の日付として 読まれ、★別のシートに 切り替えの帯が 出た★。
   *  ⇒ ★一番古い日と 一番新しい日の 差が 3年より広い列は 日付の列にしない★
   *     （台帳・勤怠・売上は どれも 数年の中に 収まる）。 */
  var 日付の列の決まり = { 何個以上: 3, 何日まで: 1100 };

  function 日付の列を探す(data, 見出しの行, 最大行, 最大列) {
    var 一番 = -1, 一番の数 = 0;
    var 見る = Math.min(最大行, 見出しの行 + 30);
    for (var c = 0; c <= 最大列; c++) {
      var 数 = 0, 小 = null, 大 = null;
      for (var r = 見出しの行 + 1; r <= 見る; r++) {
        var cell = data[r + ',' + c];
        if (!cell) continue;
        var v = セルの値(cell);
        if (!日付らしいか(v)) continue;
        数++;
        var n = Number(v);
        if (!isFinite(n)) {
          var ymd = KI && KI.日付に直す(v);
          n = ymd ? Math.round(Date.parse(ymd + 'T00:00:00Z') / 86400000) + 25569 : null;
        }
        if (n === null || !isFinite(n)) continue;
        if (小 === null || n < 小) 小 = n;
        if (大 === null || n > 大) 大 = n;
      }
      /* ★散らばりが 広い列は 日付ではない（金額が 並んでいる）★ */
      if (小 !== null && (大 - 小) > 日付の列の決まり.何日まで) continue;
      if (数 > 一番の数) { 一番の数 = 数; 一番 = c; }
    }
    /* ★1つ2つ 当たっただけの列を 日付の列にしない★（3つ以上 並んでいる事） */
    if (一番の数 < 日付の列の決まり.何個以上) return { 列: -1, 数: 0 };
    return { 列: 一番, 数: 一番の数 };
  }

  /**
   * @param {Object} sheet   元のシート（★触らない★）
   * @param {Object} t       {種類:'切り出す', 人:'見本一四', 月:'2026-01', 始まりの日:1, 出す先:'…'}
   * @returns {{name,data,何行,何列,なに,元の行数,出した行数,期間,人の列,なぜ}|null}
   */
  function 切り出す(sheet, t, opt) {
    opt = opt || {};
    var data = (sheet && sheet.data) || {};
    var 最大行 = -1, 最大列 = -1;
    for (var k in data) {
      if (!Object.prototype.hasOwnProperty.call(data, k)) continue;
      var p = k.split(',');
      if (Number(p[0]) > 最大行) 最大行 = Number(p[0]);
      if (Number(p[1]) > 最大列) 最大列 = Number(p[1]);
    }
    var 見出しの行 = opt.見出しの行;
    if (見出しの行 === undefined || 見出しの行 === null) {
      var み = (CH && CH.見出しの行を探す) ? CH.見出しの行を探す(data, 最大列, 5) : { 行: 0, 数: 0 };
      見出しの行 = (み.行 >= 0 && み.数 > 0) ? み.行 : 0;
    }
    /* ★人の列は 見出しの字で 探す★（★同じ名前が2人 居たら 断る＝どちらか 分からない） */
    var 当たり = [];
    var 名 = String(t.人 == null ? '' : t.人).trim();
    for (var c2 = 0; c2 <= 最大列; c2++) {
      var h = data[見出しの行 + ',' + c2];
      var hv = h ? String(h.v === undefined ? '' : h.v).trim() : '';
      if (名 && hv === 名) 当たり.push(c2);
    }
    if (!名) return { なぜ: '誰の分かが 決まっていません' };
    if (!当たり.length) return { なぜ: '「' + 名 + '」という見出しの列が 見つかりません' };
    if (当たり.length > 1) {
      return { なぜ: '「' + 名 + '」が ' + 当たり.length + '列 あります（どちらの分か 決められません）' };
    }
    var 人の列 = 当たり[0];

    /* ★日付の列★（頼まれた列が在れば それ・無ければ 探す） */
    var 日付の列 = (t.日付の列 !== undefined && t.日付の列 !== null)
      ? 列の番号(String(t.日付の列)) : -1;
    if (日付の列 < 0) {
      var ひ = 日付の列を探す(data, 見出しの行, 最大行, 最大列);
      日付の列 = ひ.列;
      if (日付の列 < 0 || ひ.数 === 0) return { なぜ: '日付の列が 見つかりません' };
    }

    var 期間 = (t.月 && KI) ? KI.期間を決める(t.月, t.始まりの日 === undefined ? 1 : t.始まりの日) : null;
    if (t.月 && !期間) return { なぜ: 'いつの分かが 読めません' };

    /* ★行を 期間で絞る（上限を置かない＝何行でも 全部 見る）★ */
    var 出す行 = [], 元の行数 = 0;
    for (var r2 = 見出しの行 + 1; r2 <= 最大行; r2++) {
      var dc = data[r2 + ',' + 日付の列];
      var ymd = dc ? KI.日付に直す(セルの値(dc)) : null;
      if (!ymd) continue;                       /* 日付でない行（合計の行など）は 出さない */
      元の行数++;
      if (期間 && !KI.期間の中か(ymd, 期間)) continue;
      出す行.push({ 行: r2, 日付: ymd });
    }
    if (!出す行.length) {
      return { なぜ: (期間 ? 期間.言い方 + 'に 当たる日が 1日も ありません' : '出せる行が ありません') };
    }

    /* ★新しいシートの中身★（日付の列 と その人の列 だけ） */
    var 出 = {};
    var 元の見出し = data[見出しの行 + ',' + 日付の列];
    出['0,0'] = { v: 元の見出し ? セルの値(元の見出し) : '日付' };
    出['0,1'] = { v: 名 };
    for (var i2 = 0; i2 < 出す行.length; i2++) {
      var src = 出す行[i2];
      var a = data[src.行 + ',' + 日付の列];
      var b = data[src.行 + ',' + 人の列];
      /* ★式は 運ばない（切り出した先で 指す所が 変わる）★＝計算した値を そのまま置く。
         ★金額は うちが計算した値★（d が在れば d・無ければ v）。 */
      出[(i2 + 1) + ',0'] = { v: 数なら数に(セルの値(a)), numFmt: a && a.numFmt };
      出[(i2 + 1) + ',1'] = { v: 数なら数に(セルの値(b)), numFmt: b && b.numFmt };
    }
    /* ★シートの名前は 客が読む字★（01月分 ではなく 1月分）。Excelの上限は31文字。
       ★「1日から」と「10日から」で 同じ名前にしない★＝実物で 2つとも「見本一四 1月分」に
       なっていた（2026-08-27 実測）。まるごと1か月でない時は 始まりの日を 付ける。
       ★シート名に使えない字（/ \ ? * [ ] :）は 入れない★ */
    var 期間の字 = '';
    if (期間) {
      期間の字 = ' ' + (+期間.ym.slice(5, 7)) + '月分'
        + (期間.締め日 >= 31 ? '' : '（' + ((期間.締め日 % 31) + 1) + '日から）');
    }
    /* ★名を Excel に 合わせるのは lib/sheet-mei.js の 1か所★（NAME-LEGAL A・2026-12-22）
       ＝前は ここで 半角だけ 落として 31字で 切っていた（全角 ／：［］ が 残り Excel が 開けない 本・絵文字の 対を 割る） */
    var 名前 = String(t.出す先 || (名 + 期間の字));
    return {
      name: 名前,
      data: 出,
      何行: 出す行.length,
      何列: 2,
      期間: 期間,
      人の列: 列の字(人の列),
      元の行数: 元の行数,
      出した行数: 出す行.length,
      なに: '「' + 名 + '」の ' + (期間 ? 期間.言い方 : 'ぜんぶ') + ' を 新しいシートに出す（'
        + 出す行.length + '行／元は ' + 元の行数 + '行）',
    };
  }

  /** ★数の字は 数に戻す★＝画面の d は 字（'46023'）。字のまま置くと 合計できない。 */
  function 数なら数に(v) {
    if (typeof v === 'number') return v;
    var s = String(v == null ? '' : v).trim();
    if (s === '') return '';
    if (/^-?\d+(\.\d+)?$/.test(s)) return Number(s);
    return v;
  }

  /** ★止めた時に 言う 手順の名前★（画面の「「手順」の所で」に 出す） */
  function 手順の名前(t) {
    if (!t) return '';
    if (t.種類 === '並べ替え') return '列 ' + t.列 + ' で ' + (t.向き || '昇順') + 'に並べ替える';
    if (t.種類 === '写す') return String(t.元 || '') + ' を ' + String(t.先 || '') + ' へ 写す';
    return String(t.種類 || '');
  }
  /* ══ ★12-17 ATAI★ 値だけ写す時の 元の値（分からない値は 写さずに 止める）══
     セルの形（実物）：打った字 {v:'a',f:'a',d:'a'}／開いた字 {v,f:'',d}／打った式 {v:'=B2*2',f,d}／
       開いた式 {v:'',f:'=..',d}／溢れ先 {v:'',f:'',d,_溢れ元}／並べ替えで 動いた字 {f:'a'}。
     ★式か は f が '=' で始まるか 溢れ先か で決める★（v で見ると 打った式の 字 '=B2*2' を 写して 別の行を 指す）。 */
  var 誤りの字 = ['#ERROR!', '#NAME?', '#N/A', '#DIV/0!', '#REF!', '#VALUE!', '#NUM!', '#NULL!', '#SPILL!', '#CALC!'];
  function 写す値を読む(cell, 前に書いた, sheet) {
    if (!cell) return { 値: '' };
    var 式か = (typeof cell.f === 'string' && cell.f.charAt(0) === '=')
      || Object.prototype.hasOwnProperty.call(cell, '_溢れ元');
    var 値;
    if (式か) {
      if (前に書いた) return { 止める: '前の手順の 後の 式の 値は まだ 分からないので 写せません' };
      if (cell.d === undefined || cell.d === null) return { 止める: '式の 値が まだ 計算されていないので 写せません' };
      /* d '' は IFERROR(式,"") の 本当の 答え。ただし 答えが 保存されていない 式が 在る 板では 見分けが 付かない＝止める */
      if (cell.d === '' && sheet && Number(sheet.答えが無い数) > 0) return { 止める: '式の 値が まだ 計算されていないので 写せません' };
      値 = cell.d;
    } else {
      値 = (cell.v !== undefined && cell.v !== null) ? cell.v : (typeof cell.f === 'string' ? cell.f : '');
    }
    /* ★値で 持つ 誤り（開いた #N/A・打った #n/a）は 写す★（2026-12-18 b1-keisan）＝Excel の 値貼りも 誤りを 写す（大文字の 字で）
       ★字の マス（d字）の '#N/A' は 止める★（写した 先で setCell が 誤りに 変える＝字が 誤りに 化ける） */
    if (!式か && !cell.d字 && AT && AT.誤りの定数か(値)) return { 値: AT.字(値) };
    /* ★下の 一覧で 止めるのは 式の 答えと 字の マス だけ★（打った 字 '#SPILL!' '#CALC!' は 客の 字＝字として 写す） */
    if ((式か || cell.d字) && 誤りの字.indexOf(String(値)) >= 0) return { 止める: '誤りの 値は 写せません' };
    /* ★12-17 ATAI 本番前の止め2★ 式と 溢れ先の 答えは ★形で★ 誤りかを 決める（一覧は 取りこぼす）。
       自前の 計算は #CYCLE! や '#'+種類 を、開いた板は #GETTING_DATA や w の字（#FIELD! 等）を 入れる。
       打った字（#1 等）は 客の 字なので 一覧だけで 見る。 */
    if (式か && typeof 値 === 'string' && /^#[A-Z][A-Z0-9_\/]*[!?]?$/.test(値)) return { 止める: '誤りの 値は 写せません' };
    return { 値: 値 };
  }
  function 列の番号(字) {
    var s = String(字 || '').toUpperCase();
    if (!/^[A-Z]{1,3}$/.test(s)) return -1;
    var c = 0;
    for (var i = 0; i < s.length; i++) c = c * 26 + (s.charCodeAt(i) - 64);
    return c - 1;
  }

  /** ★A1 / A1:D9 を 行と列の番号にする★（0起点。読めなければ null）
   *  ★1つのセルだけの時は そこ1つ★（A1 → 1×1）。★行や列 まるごと（A:A・1:1）は 断る★
   *  ＝どこまで写すかが 決まらないまま 何万行も 書き換える事に なるため。 */
  function 範囲を読む(字) {
    var s = String(字 == null ? '' : 字).toUpperCase().replace(/\$/g, '').trim();
    var m = /^([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?$/.exec(s);
    if (!m) return null;
    var c1 = 列の番号(m[1]), r1 = Number(m[2]) - 1;
    var c2 = m[3] ? 列の番号(m[3]) : c1, r2 = m[4] ? Number(m[4]) - 1 : r1;
    if (c1 < 0 || c2 < 0 || !(r1 >= 0) || !(r2 >= 0)) return null;
    return {
      始行: Math.min(r1, r2), 終行: Math.max(r1, r2),
      始列: Math.min(c1, c2), 終列: Math.max(c1, c2),
    };
  }

  /* ══ ⑥覚える形（倉庫にも 画面にも 同じ形で置く）══ */
  /* ══ ★前と同じ事か（AIを呼ぶ前に 機械が当てる）★ ══════════
     ★形が同じ だけでは 足りない★＝同じ表に 別の事を頼まれる方が 多い。
     ★頼みの字も 同じ時だけ★「前と同じ事」と言う。違えば ★黙って外さず 理由を言って★ 普通に呼ぶ。 */
  function 頼みの形(s) {
    return String(s == null ? '' : s)
      .replace(/[\s　]/g, '')
      .replace(/[。．、，!！?？]/g, '')
      .toLowerCase();
  }
  /**
   * @returns {{やる:boolean, レシピ:Object|null, なぜ:string}}
   *   ★なぜ は いつも 返す（当てられなかった事を 客に言うため）★
   */
  function 前と同じか(頼み, 要約, 覚えた物) {
    var 一覧 = 覚えた物 || [];
    if (!一覧.length) return { やる: false, レシピ: null, なぜ: 'まだ 覚えた手順が ありません' };
    var t = 頼みの形(頼み);
    if (!t) return { やる: false, レシピ: null, なぜ: '頼みが 空です' };
    var 形は同じ = false;
    var 鍵 = 頼みの鍵(頼み);
    for (var i = 一覧.length - 1; i >= 0; i--) {
      var R = 一覧[i];
      var 同形 = 形が当たるか(要約, R);
      if (同形) 形は同じ = true;
      /* ★12-17★ 覚えた頼みは 鍵（h1:）で 置いてある。鍵の無い 古い形は 字で くらべる */
      var 同頼 = (typeof R.頼み === 'string' && R.頼み.indexOf(鍵の頭) === 0) ? (R.頼み === 鍵) : (頼みの形(R.頼み) === t);
      if (同形 && 同頼) {
        /* ★手順は 今の見出しの字に 戻してから 渡す★（覚えた物には 名前が 入っていない） */
        var 戻 = 手順を戻す(R.手順, 要約);
        if (!戻.ok) return { やる: false, レシピ: null, なぜ: 戻.なぜ };
        return { やる: true, レシピ: R, 手順: 戻.手順, なぜ: '前と 同じ頼み・同じ形の表です' };
      }
    }
    return {
      やる: false, レシピ: null,
      なぜ: 形は同じ ? '同じ形の表ですが、前と違う頼みです' : '列の名前か 並びが 覚えた表と違います',
    };
  }

  /* ★12-17 RECIPE-NAMAE★ 覚える形に ★名前を 1つも 入れない★（supabase/2026-08-27_recipe.sql「金額・氏名は入れない」）
       名＝決まった字／頼み・指紋＝SHA-256 の鍵／要約＝列の字と型だけ（見出しの字・シート名を 落とす）／
       手順＝見出しの字を 印に 置き換える（戻すのは 手順を戻す）。見本(客の中身)は 前から 覚えない。
     ★覚えられない時は {覚えられない: なぜ} を返す★（黙って 名前を 置かない） */
  function レシピを作る(名, 頼み, 要約, 手順) {
    要約 = 要約 || {};
    if (印が在るか(手順 || [])) return { 覚えられない: '手順に 使えない字が 入っています' };
    var 形 = 形の鍵(要約);
    var 頼 = 頼みの鍵(頼み || 名);
    if (!形) return { 覚えられない: '表の 列の名前が 読めません' };
    if (!頼) return { 覚えられない: '頼みが 空です' };
    var 列 = (要約.列 || []).map(function (c, i) { return { 字: c.字 || 列の字(i), 型: c.型 }; });
    return {
      名: '覚えた手順',
      頼み: 頼,
      要約: { 列: 列, 列数: 要約.列数 },
      手順: 中を変える(手順 || [], function (s) { return 字を隠す(s, 見出したち(要約)); }),
      指紋: 形,
    };
  }

  var api = {
    要約を作る: 要約を作る,
    指紋: 指紋,
    同じ形か: 同じ形か,
    当ててみる: 当ててみる,
    前と同じか: 前と同じか,
    頼みの形: 頼みの形,
    AIへ渡す物: AIへ渡す物,
    手順を読む: 手順を読む,
    手順を当てる: 手順を当てる,
    切り出す: 切り出す,
    /* ★切り替え（lib/kirikae.js）にも 同じ物を使わせる★＝2つ作らない */
    セルの値: セルの値,
    日付の列を探す: 日付の列を探す,
    日付らしいか: 日付らしいか,
    日付の列の決まり: 日付の列の決まり,
    範囲を読む: 範囲を読む,
    レシピを作る: レシピを作る,
    手順を戻す: 手順を戻す,
    形が当たるか: 形が当たるか,
    列の字: 列の字,
    列の番号: 列の番号,
    使える種類: 使える種類,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.Recipe = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
