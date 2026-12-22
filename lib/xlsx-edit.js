/* xlsx-edit.js — ★受け取ったブックを「触った所だけ」直す★（.xlsx / .xlsm）
 *
 * ★なぜ作り直さないか（2026-08-08 実測）★
 *   SheetJS で読んで書き直すと 罫線84・判子1・結合7・列幅が★全部消える★。
 *   だから ★元のzipを持ったまま、セルの値だけ書き換えて閉じ直す★。
 *
 * ★守っている決まり（全部 実測で決めた）★
 *   ・シートは ★名前 → r:id → rels の Target★ で引く（`sheet1.xml` は先頭シートではない）
 *   ・文字列は sharedStrings に ★末尾へ足して番号だけ差し替える★
 *     （既にある <si> を書き換えると、同じ言葉のセルが全部変わる。実測で3セル巻き込んだ）
 *   ・★数式セルは <f> を残し、<v>(答えのキャッシュ)を自分の計算結果で埋める★
 *     Excelは開いても再計算しない。fullCalcOnLoad は Excel でしか効かないので、
 *     ★Google/Numbers/PDF変換/メールのプレビューのためには「自分で埋める」しかない★
 *   ・その上で ★fullCalcOnLoad="1" も立てる（保険）★
 *   ・書式(s属性)は 原則 触らない。★例外 c0h v2★＝書いた マスの ファイルの 書式が 標準(0)の 時だけ 画面の 表示形式の xf を 足して s を 替える
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./zip-surgeon.js'));
  else root.XlsxEdit = factory(root.ZipSurgeon);
})(typeof self !== 'undefined' ? self : this, function (ZipSurgeon) {
  'use strict';

  function esc(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }
  /* ★c0i D escF★ <f> の 字と 式の マスの t="str" の <v> だけに 使う（esc は 触らない＝c0i で ない バイトは 今日の まま・t7-4）
       XML の & < > " ／ U+0000-001F（09 0A 0D 以外）は _xHHHH_ ／ 字の _xHHHH_ は 頭に _x005F_ */
  function escF(s) {
    return String(s)
      .replace(/_x([0-9A-Fa-f]{4})_/g, '_x005F_x$1_')
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, function (ch) { var h = ch.charCodeAt(0).toString(16).toUpperCase(); return '_x' + ('0000' + h).slice(-4) + '_'; })
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  /* 属性の中に出てくる特殊文字を正規表現用に逃がす */
  function rx(s) { return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }

  /* ══ ★★書いた マスの 表示形式★★（2026-12-20 c0h v2・紙 sadame_exally_c0h_kaita_masu_no_shoshiki_v2）══
       前は 表示形式を 1つも 書かず、打った 2026/8/1・10%・1,234 が Excel で 46235・0.1・1234 に 戻った（黙って）。
       ★書くのは ファイルの 書式が 標準（numFmtId 0）の マスだけ★＝ファイルに 書式が 在る マスは s を 触らない（Excel で 打った 時と 同じ）。
       書けない（styles が 無い・読めない・上限）は book.書式を書けなかった に 積んで 帯で 言う（値は 書く・投げない） */
  var 組み込みの字 = { 'General': 0, '0': 1, '0.00': 2, '#,##0': 3, '#,##0.00': 4, '0%': 9, '0.00%': 10, '0.00E+00': 11,
    '# ?/?': 12, '# ??/??': 13, 'm/d/yy': 14, 'd-mmm-yy': 15, 'd-mmm': 16, 'mmm-yy': 17, 'h:mm AM/PM': 18,
    'h:mm:ss AM/PM': 19, 'h:mm': 20, 'h:mm:ss': 21, 'm/d/yy h:mm': 22, '#,##0 ;(#,##0)': 37, '#,##0 ;[Red](#,##0)': 38,
    '#,##0.00;(#,##0.00)': 39, '#,##0.00;[Red](#,##0.00)': 40, 'mm:ss': 45, '[h]:mm:ss': 46, 'mmss.0': 47, '##0.0E+0': 48, '@': 49,
    '#,##0;[Red]-#,##0': 38 };   /* ★最後の 行＝開く 時に 38番を 日本の Excel の 字に 直した 物（book-open.js 書式を実Excelに合わせる）★ */
  /* ★アプリの 字で Excel に 無い 物は Excel の 字に 直して 書く★（c0h §5・2026-12-20 実Excel COM で 測った）
     'a h:mm'（画面＝午前 8:30）は Excel では a を 字と 読み「a 8:30」になる。'[$-411]AM/PM h:mm' は 午前 8:30／午後 2:24 と 出る。 */
  var Excelの字 = { 'a h:mm': '[$-411]AM/PM h:mm' };
  function 組み込みの番号(fmt) {
    /* ★SheetJS が 読んだ 時の 表を 先に★（読んだ 字と 同じ 表で 引き戻す＝14番の 'm/d/yy' を 14 に） */
    var X = (typeof self !== 'undefined' ? self : (typeof globalThis !== 'undefined' ? globalThis : {})).XLSX;
    try {
      var tb = X && X.SSF && typeof X.SSF.get_table === 'function' ? X.SSF.get_table() : null;
      if (tb) for (var k in tb) if (Object.prototype.hasOwnProperty.call(tb, k) && +k < 164 && tb[k] === fmt) return +k;
    } catch (e) { /* 表が 無くても 下で 引く */ }
    return Object.prototype.hasOwnProperty.call(組み込みの字, fmt) ? 組み込みの字[fmt] : null;
  }
  function 戻す字(s) { return String(s).replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&'); }
  function 属の字(s) { return esc(s).replace(/"/g, '&quot;'); }
  var 書式の上限 = { xf: 64000, 自前: 250 };

  /** ★styles.xml を 読む★（rels の Type で 探す＝名前で 探さない）。板を足す・setValues の 前に 待つ */
  function 書式を読む(book) {
    if (book.書式) return Promise.resolve(book.書式);
    var 書 = { 無い: false, 読めない: false, 変えた: false, xfs: [], 足したxf: [], 自前: {}, 足した自前: [], 最大: 163, 控え: {} };
    book.書式 = 書;
    var rel = ((book.relsXml || '').match(/<Relationship\b[^>]*\/>/g) || []).filter(function (x) { return /\bType="[^"]*\/styles"/.test(x); })[0];
    var tg = rel ? (rel.match(/\bTarget="([^"]*)"/) || [])[1] : null;
    if (!tg) { 書.無い = true; return Promise.resolve(書); }
    書.部品 = 'xl/' + tg.replace(/^\//, '').replace(/^xl\//, '');
    if (!book.zip.has(書.部品)) { 書.無い = true; return Promise.resolve(書); }
    return book.zip.text(書.部品).then(function (xml) {
      書.xml = xml;
      var cx = xml.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/);
      if (!cx) { 書.読めない = true; return 書; }
      書.xfs = cx[1].match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g) || [];
      if (!書.xfs.length) { 書.読めない = true; return 書; }
      /* ★使い回す 表は <numFmts> の 中だけ から 引く★（本番前 taiketsu 2026-12-20 止め）
         条件付き書式の <dxf><numFmt numFmtId="19" formatCode="yyyy/m/d"/> は 実Excel が 組み込みの 番号を 付ける＝
         引くと マスに 19（h:mm:ss AM/PM）を 当て、打った 日付が 時刻で 出た。番号の 最大は 全体から 取る（衝突させない）。 */
      var 中 = (xml.match(/<numFmts\b[^>]*>([\s\S]*?)<\/numFmts>/) || ['', ''])[1];
      var re = /<numFmt\b[^>]*\/>/g, m;
      while ((m = re.exec(xml))) {
        var id = (m[0].match(/\bnumFmtId="(\d+)"/) || [])[1];
        if (id !== undefined && +id > 書.最大) 書.最大 = +id;
      }
      re = /<numFmt\b[^>]*\/>/g;
      while ((m = re.exec(中))) {
        var id2 = (m[0].match(/\bnumFmtId="(\d+)"/) || [])[1], code = (m[0].match(/\bformatCode="([^"]*)"/) || [])[1];
        if (id2 === undefined || code === undefined) continue;
        書.自前[戻す字(code)] = +id2;
      }
      return 書;
    });
  }
  function 書式の数え(book, addr, sheet, 訳) {
    (book.書式を書けなかった = book.書式を書けなかった || []).push({ sheet: sheet, addr: addr, 訳: 訳 });
  }
  /** ★s の 番号を 返す★＝null は「触らない」。ファイルの 書式が 標準で ない マス・画面が 標準 の 時も null */
  function 書式のs(book, baseS, fmt, addr, sheet) {
    if (fmt == null || fmt === '' || String(fmt).toLowerCase() === 'general') return null;
    fmt = String(fmt);
    if (Object.prototype.hasOwnProperty.call(Excelの字, fmt)) fmt = Excelの字[fmt];
    var 書 = book.書式;
    if (!書 || 書.無い || 書.読めない) { 書式の数え(book, addr, sheet, '書式の 部品が 読めない'); return null; }
    var 全 = 書.xfs.concat(書.足したxf);
    var base = 全[baseS];
    if (base === undefined) { 書式の数え(book, addr, sheet, '書式の 番号が 範囲の 外'); return null; }
    var bid = +((base.match(/\bnumFmtId="(\d+)"/) || [])[1] || 0);
    if (bid !== 0) return null;   /* ★ファイルの 書式が 在る＝触らない（数えるのは c0h-L）★ */
    var id = 組み込みの番号(fmt);
    if (id === null) {
      if (Object.prototype.hasOwnProperty.call(書.自前, fmt)) id = 書.自前[fmt];
      else {
        if (Object.keys(書.自前).length + 1 > 書式の上限.自前) { 書式の数え(book, addr, sheet, '表示形式の 数が 上限'); return null; }
        id = ++書.最大; 書.自前[fmt] = id; 書.足した自前.push({ id: id, code: fmt });
      }
    }
    if (id === 0) return null;
    var 鍵 = baseS + '|' + id;
    if (Object.prototype.hasOwnProperty.call(書.控え, 鍵)) return 書.控え[鍵];
    if (全.length + 1 > 書式の上限.xf) { 書式の数え(book, addr, sheet, '書式の 数が 上限'); return null; }
    var 頭 = base.match(/^<xf\b[^>]*?(?=\/?>)/)[0];
    var 新頭 = 頭.replace(/\s+numFmtId="[^"]*"/, '').replace(/\s+applyNumberFormat="[^"]*"/, '') + ' numFmtId="' + id + '" applyNumberFormat="1"';
    var 新 = 新頭 + base.slice(頭.length);
    書.足したxf.push(新);
    書.変えた = true;
    書.控え[鍵] = 全.length;
    return 全.length;
  }
  /** ★save() で 1回だけ 書く★ */
  function 書式を書き戻す(book) {
    var 書 = book.書式;
    if (!書 || !書.変えた) return;
    var xml = 書.xml;
    if (書.足した自前.length) {
      var add = 書.足した自前.map(function (n) { return '<numFmt numFmtId="' + n.id + '" formatCode="' + 属の字(n.code) + '"/>'; }).join('');
      if (/<numFmts\b[^>]*\/>/.test(xml)) xml = xml.replace(/<numFmts\b[^>]*\/>/, '<numFmts count="0"></numFmts>');
      if (/<numFmts\b/.test(xml)) {
        xml = xml.replace(/(<numFmts\b[^>]*>)([\s\S]*?)<\/numFmts>/, function (_, h, b) { return h + b + add + '</numFmts>'; });
      } else {
        xml = xml.replace(/(<styleSheet\b[^>]*>)/, '$1<numFmts count="0">' + add + '</numFmts>');
      }
      var n = (xml.match(/<numFmts\b[^>]*>([\s\S]*?)<\/numFmts>/)[1].match(/<numFmt\b/g) || []).length;
      xml = xml.replace(/<numFmts\b[^>]*>/, function (h) { return /\scount="/.test(h) ? h.replace(/\scount="\d*"/, ' count="' + n + '"') : h.replace('>', ' count="' + n + '">'); });
    }
    var 全 = 書.xfs.length + 書.足したxf.length;
    xml = xml.replace(/(<cellXfs\b[^>]*>)([\s\S]*?)<\/cellXfs>/, function (_, h, b) {
      h = /\scount="/.test(h) ? h.replace(/\scount="\d*"/, ' count="' + 全 + '"') : h.replace('>', ' count="' + 全 + '">');
      return h + b + 書.足したxf.join('') + '</cellXfs>';
    });
    book.zip.replaceText(書.部品, xml);
  }
  /* ══ ★★c0h-D W3/W4★★（2026-12-20・紙 sadame_exally_c0h_D_v7）══
       打った 日付・1,234（spec.数なら＝book-open.js 数ならの値）を 数で 書くのは ★ファイルの 書式が 標準の マス★ で
       ★その 表示形式を 本当に 書けた 時だけ★。それ以外は 今日の 字で 書き、book.型を直せなかった に 数える（帯で 言う）。
       数えないのは 最初の 区分に @ が 在る 書式だけ（Excel も 字＝COM m6/m9/m10）。1904 の 本の 日付も 字＋数える。 */
  function 字の書式か(code) {
    var first = String(code).split(';')[0].replace(/"[^"]*"/g, '');
    return first.indexOf('@') >= 0;
  }
  function 数ならを当てる(attrs, spec, book, addr, sheet) {
    var 数 = spec.数なら, 書 = book.書式;
    var 直せず数える = function (訳) { (book.型を直せなかった = book.型を直せなかった || []).push({ sheet: sheet, addr: addr, 訳: 訳 }); return null; };
    if (!数 || 数.失敗 || typeof 数.n !== 'number' || !isFinite(数.n)) return 直せず数える('道具が 無い');
    if (!書 || 書.無い || 書.読めない) return 直せず数える('書式の 部品が 読めない');
    var sm = attrs.match(/\ss="(\d+)"/), baseS = sm ? +sm[1] : 0;
    var base = 書.xfs.concat(書.足したxf)[baseS];
    if (base === undefined) return 直せず数える('書式の 番号が 範囲の 外');
    var bid = +((base.match(/\bnumFmtId="(\d+)"/) || [])[1] || 0);
    if (bid !== 0) {
      var code = bid === 49 ? '@' : null;
      for (var c in 書.自前) if (Object.prototype.hasOwnProperty.call(書.自前, c) && 書.自前[c] === bid) code = c;
      if (code !== null && 字の書式か(code)) return null;   /* ★字の 書式＝Excel も 字・数えない★ */
      return 直せず数える('書式が 標準で ない');
    }
    /* ★v7.1★ 画面で 人が 別の 表示形式を 選んで いる（自動で 付いた 形と 違う）＝数で 書くと その 形を 失う＝字＋数える（D2） */
    if (spec.書式 != null && String(spec.書式).toLowerCase() !== 'general' && spec.書式 !== 数.書式) return 直せず数える('画面の 表示形式が 違う');
    if (数.形 === 'date' && /<workbookPr\b[^>]*\bdate1904="(?:1|true)"/.test(book.workbookXml || '')) return 直せず数える('1904 の 本の 日付');
    var ns = 書式のs(book, baseS, 数.書式, addr, sheet);
    if (ns === null || ns === baseS) return 直せず数える('表示形式を 書けない');
    book.書式を書いた数 = (book.書式を書いた数 || 0) + 1;
    book.書式を書いた所 = (book.書式を書いた所 || []).concat([sheet + '|' + addr]);   /* ★c0h-L §5 と 同じ 控え（書き方を 変えて あるのは kaku-shirase の 壊し試しが 1か所に 当たる ため）★ */
    return sm ? attrs.replace(/\ss="\d+"/, ' s="' + ns + '"') : attrs + ' s="' + ns + '"';
  }
  /** ★setCell の 属性に 書式を 当てる★ */
  function 書式を当てる(attrs, spec, book, addr, sheet) {
    if (!spec || spec.書式 == null || !book.書式) return attrs;
    var sm = attrs.match(/\ss="(\d+)"/), baseS = sm ? +sm[1] : 0;
    var ns = 書式のs(book, baseS, spec.書式, addr, sheet);
    if (ns === null) return attrs;
    book.書式を書いた数 = (book.書式を書いた数 || 0) + 1;
    (book.書式を書いた所 = book.書式を書いた所 || []).push(sheet + '|' + addr);   /* ★c0h-L §5★ どの マスに 書いたか */
    return sm ? attrs.replace(/\ss="\d+"/, ' s="' + ns + '"') : attrs + ' s="' + ns + '"';
  }

  /* ★RELS-ORDER★ rels の 1つの 札から Id と Target を 属の 名で 引く（並びを 信じない）。
       openpyxl の 本は Type・Target・Id の 順＝前の 形（Id が 先）では 板が 0枚＝直しても 書き出せなかった。
       同じ Id が 2つ なら 両方 在る 最初の 札。無ければ null */
  function 関係の先(relsXml, id) {
    var 札 = String(relsXml || '').match(/<Relationship\b[^>]*>/g) || [];
    for (var i = 0; i < 札.length; i++) {
      var a = 札[i].match(/\sId="([^"]*)"/), b = 札[i].match(/\sTarget="([^"]+)"/);
      if (a && b && a[1] === id) return b[1];
    }
    return null;
  }

  /** ブックを開く。★元のバイト列は zip.raw に残る（作業用コピーはこれを保存する）★ */
  function open(bytes) {
    var zip = ZipSurgeon.read(bytes);
    var book = { zip: zip, sheets: [], sst: null, dirty: {} };
    return zip.text('xl/workbook.xml').then(function (wbx) {
      book.workbookXml = wbx;
      return zip.text('xl/_rels/workbook.xml.rels');
    }).then(function (rels) {
      book.relsXml = rels;
      var re = /<sheet\b[^>]*\/>/g, m;
      while ((m = re.exec(book.workbookXml))) {
        var tag = m[0];
        var name = (tag.match(/\bname="([^"]*)"/) || [])[1];
        var rid = (tag.match(/r:id="([^"]*)"/) || [])[1];
        if (!name || !rid) continue;
        var t = 関係の先(book.relsXml, rid);
        if (!t) continue;
        var target = t.replace(/^\//, '').replace(/^xl\//, '');
        book.sheets.push({ name: name, rid: rid, part: 'xl/' + target });
      }
      if (!book.sheets.length) throw new Error('シートが1枚も読み取れません（この形は まだ直せません）');
      return book;
    });
  }

  /* ★★SHEETNAME R1★★ 板の 名を SheetJS の 名に 合わせる（r:id で 結ぶ＝字の 戻し方も 並びも 信じない）
       names・ids は SheetJS の wb.SheetNames と wb.Workbook.Sheets[i].id。
       数が 同じ・id が 全部 在って 重ならない・どの id も book.sheets の rid に ちょうど 1つ 当たる 時だけ 名を 替える。
       1つでも 合わなければ 何も 替えず false＝今日の 動き（生の 属の 字の まま） */
  function 名を合わせる(book, names, ids) {
    if (!book || !book.sheets || !names || !ids) return false;
    var n = book.sheets.length;
    if (names.length !== n || ids.length !== n) return false;
    var 先 = {}, 名の先 = {}, i, j;
    for (i = 0; i < n; i++) {
      var 小 = typeof names[i] === 'string' ? names[i].toLowerCase() : '';
      if (Object.prototype.hasOwnProperty.call(名の先, 小)) return false;   /* 同じ 名が 2枚（SheetJS の 戻しで 重なる）＝結ばない */
      名の先[小] = true;
      if (typeof ids[i] !== 'string' || !ids[i] || Object.prototype.hasOwnProperty.call(先, ids[i])) return false;
      if (typeof names[i] !== 'string' || !names[i]) return false;
      var 当たり = -1;
      for (j = 0; j < n; j++) if (book.sheets[j].rid === ids[i]) { if (当たり >= 0) return false; 当たり = j; }
      if (当たり < 0) return false;
      先[ids[i]] = 当たり;
    }
    for (i = 0; i < n; i++) book.sheets[先[ids[i]]].name = names[i];
    book.名を合わせた = true;
    return true;
  }

  function sheetOf(book, name) {
    for (var i = 0; i < book.sheets.length; i++) if (book.sheets[i].name === name) return book.sheets[i];
    throw new Error('そのシートがありません: ' + name);
  }

  /* ── 共有文字列：★末尾に足して番号を返す★（既にある物は書き換えない） ── */
  function ensureSst(book) {
    if (book.sst) return Promise.resolve(book.sst);
    var name = 'xl/sharedStrings.xml';
    if (!book.zip.has(name)) {
      book.sst = { xml: null, count: 0, added: [] };   // 共有文字列が無いブックもある
      return Promise.resolve(book.sst);
    }
    return book.zip.text(name).then(function (xml) {
      var n = (xml.match(/<si[\s>]/g) || []).length;
      book.sst = { xml: xml, count: n, added: [] };
      return book.sst;
    });
  }
  function addString(book, s) {
    var sst = book.sst;
    var idx = sst.count + sst.added.length;
    sst.added.push(s);
    return idx;
  }

  /** セル1つを書き換える予約。
   *  spec: { v: 値, t: 'n'|'s'|'b', f: 式が有る場合は触らない }
   *  ★数式セルは <f> を残して <v> だけ入れ替える★ */
  function setCell(sheetXml, addr, spec, book) {
    /* ★属性は [^>]*?（短く）★（2026-12-19 c0k）＝前は [^>]* が 自己閉じ `<c r="A2" s="0"/>` の '/' まで 食い、
       `>...</c>` が ★次の マスの </c> まで★ 取って 壊れた ファイルを 書いた（本番 9061a64b）。守り tests/jitoji-masu-hozon.test.mjs */
    var re = new RegExp('<c\\b([^>]*?\\br="' + rx(addr) + '"[^>]*?)(/>|>([\\s\\S]*?)</c>)');
    var m = sheetXml.match(re);
    if (!m) {
      if (spec && spec.消す) return sheetXml;   /* ★無い マスを 消す＝何も しない（数えない）c0j-a3★ */
      throw new Error('セル ' + addr + ' が元のファイルにありません（新しいセルは まだ作れません）');
    }
    var attrs = m[1].replace(/\s+$/, '');
    var inner = m[3] || '';
    /* ★最後の 守り（R3）★＝取った 範囲に 別の マスが 入る 形は 書くと 壊れた ファイル＝止める。
       <color>・<charset>（色付きの 字）では 当たらない 形に する */
    /*R3*/if (/<c[\s\/>]/.test(inner)) {
      var 読めない = new Error(addr + ' のマスの形が読めず、書き出すと壊れたファイルになるので止めました。Excel で一度開いて保存し直してから開いて下さい');
      読めない.読めない形 = true;   // シート名は setValues が 頭に 足す
      throw 読めない;
    }
    var hasF = /<f[\s>]/.test(inner);
    var fPart = hasF ? (inner.match(/<f[\s\S]*?<\/f>|<f\b[^>]*\/>/) || [''])[0] : '';
    /* ★★消す★★（2026-12-19 c0j-a3・紙 sadame_exally_c0j_a3_keshita_kaku）
         Excel の ClearContents と 同じ＝中身を 捨て 書式 s= は 残す（<c r s/>・実Excel k5 で 開く）。t・cm・vm は 外す。
         式を 消したら calcChain を save() で 外す（項目が 残ると Excel が 開けない・k1） */
    if (spec.消す) {
      if (hasF) book.式を消した = true;
      var 残す = attrs.replace(/\s+(?:t|cm|vm)="[^"]*"/g, '');
      book.書いた数 = (book.書いた数 || 0) + 1;
      return sheetXml.slice(0, m.index) + '<c' + 残す + '/>' + sheetXml.slice(m.index + m[0].length);
    }

    // 型を表す t 属性を作り直す（書式 s= は そのまま残す）
    var keep = attrs.replace(/\s+t="[^"]*"/g, '');
    if (spec.数なら && spec.t === 's') {
      var 数の属 = 数ならを当てる(keep, spec, book, addr, book._今の板);
      if (数の属 !== null) { keep = 数の属; spec = Object.assign({}, spec, { v: spec.数なら.n, t: 'n' }); }
    }
    keep = 書式を当てる(keep, spec, book, addr, book._今の板);   /* ★c0h v2★ ファイルの 書式が 標準の マスだけ s を 替える */
    /* ★★式を 外す★★（2026-12-19 c0j-b §4）＝式の 上に 打った 値。<f> と cm・vm を 捨て 値だけ 書く。calcChain は save() で 外す */
    if (spec.式を外す) {
      if (hasF) book.式を消した = true;
      fPart = '';
      keep = keep.replace(/\s+(?:cm|vm)="[^"]*"/g, '');
    }
    /* ★★c0i D §2★★ ファイルに 式の 無い マスに <f> を 足す。<f>・cm・vm が 在れば 足さず 今日 通り（守り・0 の はず＝知らせで 言う） */
    if (spec.式 && !spec.式を外す) {
      if (hasF || /\s(?:cm|vm)="/.test(attrs) || !(spec.t === 'n' || spec.t === 's' || spec.t === 'b' || spec.t === 'e') || (spec.t === 'n' && !isFinite(Number(spec.v)))) {
        (book.c0i守り = book.c0i守り || []).push({ sheet: book._今の板, addr: addr });
      } else {
        var fx = '<f>' + escF(spec.式) + '</f>', tf = '', bf = '';
        if (spec.t === 's') { tf = ' t="str"'; bf = '<v>' + escF(spec.v == null ? '' : String(spec.v)) + '</v>'; }
        else if (spec.t === 'b') { tf = ' t="b"'; bf = '<v>' + (spec.v ? 1 : 0) + '</v>'; }
        else if (spec.t === 'e') { tf = ' t="e"'; bf = '<v>' + esc(String(spec.v)) + '</v>'; }   /* ★c0i-2★ 答えが Excel の 誤りの 式（=1/0 等） */
        else bf = '<v>' + Number(spec.v) + '</v>';
        book.式を書いた数 = (book.式を書いた数 || 0) + 1;
        book.書いた数 = (book.書いた数 || 0) + 1;
        return sheetXml.slice(0, m.index) + '<c' + keep + tf + '>' + fx + bf + '</c>' + sheetXml.slice(m.index + m[0].length);
      }
    }
    var t = '', body = '';
    if (spec.t === 's' && !(book.sst && book.sst.xml)) {
      /* ★sharedStrings.xml の 無い 本は inlineStr で 書く★（2026-12-18 c2）
         前は t="s" で 無い 部品の 番号を 指し ★壊れた ファイル★ を 作った。守り tests/ji-no-masu-hozon.test.mjs T8 */
      t = ' t="inlineStr"'; body = '<is><t xml:space="preserve">' + esc(spec.v == null ? '' : String(spec.v)) + '</t></is>';
    } else if (spec.t === 's') {
      var idx = addString(book, spec.v == null ? '' : String(spec.v));
      t = ' t="s"'; body = '<v>' + idx + '</v>';
    } else if (spec.t === 'b') {
      t = ' t="b"'; body = '<v>' + (spec.v ? 1 : 0) + '</v>';
    } else if (spec.t === 'e') {
      /* ★誤りの 定数（#N/A 等）★＝t="e" の <v> は ★誤りの 字★（番号では ない＝番号は 壊れた ファイル）
         2026-12-17 b1-hozon・守り tests/ayamari-teisuu-hozon.test.mjs */
      t = ' t="e"'; body = '<v>' + esc(String(spec.v)) + '</v>';
    } else if (!isFinite(Number(spec.v))) {
      /* ★最後の 守り★（2026-12-18 c0a-xlsx）＝<v>Infinity</v> <v>NaN</v> は Excel が 開けない ファイル。普通の 道は collectValues で 止まる */
      t = ' t="e"'; body = '<v>#NUM!</v>';
    } else {
      t = ''; body = '<v>' + Number(spec.v) + '</v>';   // 数値は t を付けないのが既定
    }
    var out = '<c' + keep + t + '>' + fPart + body + '</c>';
    book.書いた数 = (book.書いた数 || 0) + 1;
    return sheetXml.slice(0, m.index) + out + sheetXml.slice(m.index + m[0].length);
  }

  /* ★★守りの 範囲★★（2026-12-19 c0j-a3 §2）＝共有の 式の 元（<f t="shared" ref>）と 配列・データテーブルの 範囲（<f t="array"|"dataTable" ref>）
       ここへは 何も 書かない＝元を 消すと Excel が 開けない（k6）・配列の 一部は Excel 自身も 変えさせない。属性の 順は 問わない */
  function 番地(a) {
    var m = /^\$?([A-Z]+)\$?(\d+)$/.exec(String(a || '').toUpperCase());
    if (!m) return null;
    var c = 0;
    for (var i = 0; i < m[1].length; i++) c = c * 26 + (m[1].charCodeAt(i) - 64);
    return { r: parseInt(m[2], 10), c: c };
  }
  function 守りの範囲(xml) {
    var 元 = {}, 範 = [], re = /<c\b([^>]*?)(\/>|>([\s\S]*?)<\/c>)/g, m;
    while ((m = re.exec(xml))) {
      var inner = m[3];
      if (!inner) continue;
      var fm = inner.match(/<f\b([^>]*?)\/?>/);
      if (!fm) continue;
      var t = (fm[1].match(/\bt="([^"]*)"/) || [])[1], ref = (fm[1].match(/\bref="([^"]*)"/) || [])[1];
      var r = (m[1].match(/\br="([^"]*)"/) || [])[1];
      if (t === 'shared' && ref && r) 元[r.toUpperCase()] = true;
      else if (t === 'array' || t === 'dataTable') {
        var ab = String(ref || r || '').split(':'), s0 = 番地(ab[0]), e0 = 番地(ab[1] || ab[0]);
        if (s0 && e0) 範.push({ r1: Math.min(s0.r, e0.r), r2: Math.max(s0.r, e0.r), c1: Math.min(s0.c, e0.c), c2: Math.max(s0.c, e0.c) });
      }
    }
    return function (addr) {
      if (元[String(addr).toUpperCase()]) return true;
      var p = 番地(addr);
      if (!p) return false;
      for (var i = 0; i < 範.length; i++) if (p.r >= 範[i].r1 && p.r <= 範[i].r2 && p.c >= 範[i].c1 && p.c <= 範[i].c2) return true;
      return false;
    };
  }

  /* ══ ★★マスを 足す★★（2026-12-19 c0g・紙 sadame_exally_c0g_v2_2026-12-19.md）══
       開いた .xlsx で ファイルに <c> の 無い マスへ 打つと、前は setCell が 投げて ★本 全部が 保存されなかった★（本番も）。
       Excel と 同じ 形で <c>（と 要れば <row>）を 足してから setCell で 値を 書く（Excel の 正＝truth_g / g3.xlsx）：
         書式＝行に customFormat="1" と s が 在れば 行の s ＞ その 列を 覆う <col style> ＞ 無し
         行は r の 順・マスは 列の 順・<dimension ref> を 広げる。在る 行の 属性（ht・hidden）は 触らない。
       §4 番地（r=）の 無い 行・マス／接頭辞付きの <x:sheetData> は 置く 所が 決まらない＝★投げる★（黙って ずれた 所に 書かない） */
  function 列番号(addr) { var p = 番地(addr); return p ? p.c : 0; }
  /* ★在る マスの 番地を 1回で 集める★（c0g v4 §9・前は マス1つごとに 板 全部を 探し 1MB で 3秒を 越えた） */
  function 在る番地(xml) {
    var set = {}, re = /<c\b[^>]*?\br="([A-Za-z]+\d+)"/g, m;
    while ((m = re.exec(xml))) set[m[1].toUpperCase()] = true;
    return set;
  }
  /* ★番地の 無い 行・マスが 在る 板には 足せない★（マスを足す と 守り表の 置けるか が 同じ 物を 見る） */
  function 足せる形か(xml) {
    var sd = /<sheetData\s*\/>|<sheetData\b[^>]*>([\s\S]*?)<\/sheetData>/.exec(xml);
    if (!sd) return false;
    var 中 = sd[1] || '';
    return !(/<row\b(?![^>]*?\br=")[^>]*>/.test(中) || /<c\b(?![^>]*?\br=")[^>]*>/.test(中));
  }
  function マスを足す(xml, addrs) {
    if (!addrs.length) return xml;
    var 形が無い = function () {
      var e = new Error('この シートの 形（番地の 無い 行 等）では 新しい マスを 足せません。Excel で一度開いて保存し直してから開いて下さい');
      e.読めない形 = true;
      return e;
    };
    if (!足せる形か(xml)) throw 形が無い();
    var sd = /<sheetData\s*\/>|<sheetData\b[^>]*>([\s\S]*?)<\/sheetData>/.exec(xml);
    var 中 = sd[1] || '';
    /* 行に 分ける（自己閉じの 行も） */
    var 行たち = [], re = /<row\b([^>]*?)(\/>|>([\s\S]*?)<\/row>)/g, m;
    while ((m = re.exec(中))) {
      行たち.push({ r: parseInt((m[1].match(/\br="(\d+)"/) || [])[1], 10), 属: m[1].replace(/\s+$/, ''), 中: m[3] || '', 元: m[0] });
    }
    var cols = [];
    var colsM = /<cols>([\s\S]*?)<\/cols>/.exec(xml);
    if (colsM) (colsM[1].match(/<col\b[^>]*\/?>/g) || []).forEach(function (c) {
      var mn = (c.match(/\bmin="(\d+)"/) || [])[1], mx = (c.match(/\bmax="(\d+)"/) || [])[1], st = (c.match(/\bstyle="(\d+)"/) || [])[1];
      if (mn && mx && st !== undefined) cols.push({ mn: +mn, mx: +mx, s: st });
    });
    var 最小 = null, 最大 = null, 行の表 = {};
    var 大行 = 0;
    行たち.forEach(function (x) { if (!行の表[x.r]) 行の表[x.r] = x; if (x.r > 大行) 大行 = x.r; });   /* ★速さ★ 行を 毎回 頭から 探さない */
    addrs.forEach(function (a) {
      var p = 番地(a);
      if (!p) return;
      if (p.r < 1 || p.r > 1048576 || p.c < 1 || p.c > 16384) throw new Error('シートの 端を こえる マス（' + a + '）は 書けません');   /* ★c0g-2 止め1★ */
      var 行 = 行の表[p.r] || null;
      if (!行) {
        行 = { r: p.r, 属: ' r="' + p.r + '"', 中: '' };
        行の表[p.r] = 行;
        var at = 行たち.length;
        if (p.r > 大行) 大行 = p.r; else for (var j = 0; j < 行たち.length; j++) if (行たち[j].r > p.r) { at = j; break; }
        行たち.splice(at, 0, 行);
      }
      var s = null;
      if (/\bcustomFormat="(?:1|true)"/.test(行.属)) s = (行.属.match(/\ss="(\d+)"/) || [])[1] || null;
      if (s === null) for (var k = 0; k < cols.length; k++) if (p.c >= cols[k].mn && p.c <= cols[k].mx) { s = cols[k].s; break; }
      var 新 = '<c r="' + a + '"' + (s !== null ? ' s="' + s + '"' : '') + '/>';
      /* 列の 順に 差し込む */
      var cre = /<c\b([^>]*?)(\/>|>[\s\S]*?<\/c>)/g, cm, 入れ所 = 行.中.length;
      while ((cm = cre.exec(行.中))) {
        var ra = (cm[1].match(/\br="([^"]*)"/) || [])[1];
        if (ra && 列番号(ra) > p.c) { 入れ所 = cm.index; break; }
      }
      行.中 = 行.中.slice(0, 入れ所) + 新 + 行.中.slice(入れ所);
      行.変 = true;
      /* ★在る 行の spans が 足した 列を 覆わなければ 広げる★（c0g v5.1 §2・左も 右も）＝spans="a:b" の 形だけ。それ以外の 形は 外す（spans は 任意の 目安・Excel は 無くても 開く） */
      行.属 = 行.属.replace(/\sspans="([^"]*)"/, function (all, v) {
        var mm = /^(\d+):(\d+)$/.exec(v);
        if (!mm) return '';
        var a0 = Math.min(+mm[1], p.c), b0 = Math.max(+mm[2], p.c);
        return ' spans="' + a0 + ':' + b0 + '"';
      });
      if (!最小) { 最小 = { r: p.r, c: p.c }; 最大 = { r: p.r, c: p.c }; }
      最小 = { r: Math.min(最小.r, p.r), c: Math.min(最小.c, p.c) };
      最大 = { r: Math.max(最大.r, p.r), c: Math.max(最大.c, p.c) };
    });
    /* 変えた 行だけ 書き直す＝変えて いない 行は 元の 字の まま */
    var 新中 = 行たち.map(function (行) {
      return 行.変 || 行.元 === undefined ? '<row' + 行.属 + '>' + 行.中 + '</row>' : 行.元;
    }).join('');
    /* <sheetData> の 開きの 字（属性）は 元の まま */
    var 開き = sd[0].charAt(sd[0].length - 2) === '/' ? '<sheetData>' : sd[0].slice(0, sd[0].indexOf('>') + 1);
    xml = xml.slice(0, sd.index) + 開き + 新中 + '</sheetData>' + xml.slice(sd.index + sd[0].length);
    /* <dimension ref> を 広げる（無ければ 触らない） */
    xml = xml.replace(/<dimension\b([^>]*?)\bref="([^"]*)"/, function (all, pre, ref) {
      var ab = ref.split(':'), s0 = 番地(ab[0]), e0 = 番地(ab[1] || ab[0]);
      if (!s0 || !e0 || !最小) return all;
      var r1 = Math.min(s0.r, e0.r, 最小.r), r2 = Math.max(s0.r, e0.r, 最大.r);
      var c1 = Math.min(s0.c, e0.c, 最小.c), c2 = Math.max(s0.c, e0.c, 最大.c);
      return '<dimension' + pre + 'ref="' + 列の名(c1) + r1 + ':' + 列の名(c2) + r2 + '"';
    });
    return xml;
  }
  function 列の名(c) {
    var s = '';
    while (c > 0) { var d = (c - 1) % 26; s = String.fromCharCode(65 + d) + s; c = Math.floor((c - 1) / 26); }
    return s;
  }

  /* ★★書く マスを 1回で 切り出す★★（c0g-2 速さ・紙 sadame_exally_c0g2_hayasa_v1）
       前は マス1つ 書く度に 板 全部を 探して 作り直した（3万マスで 25秒）。<c> から </c> までの 1片ずつに 分け、片だけを setCell に 渡して 最後に 繋ぐ。
       書き方は setCell の まま＝出る 字は 同じ。★1つでも 片に 見つからない・同じ 番地が 2つ・片の 中に 別の マス ⇒ null（前の 道）★ */
  function 片に分ける(xml, addrs) {
    var 要る = {}, 片 = {}, 並び = [], 前 = 0, 数 = 0, re = /<c\b([^>]*?\br="([^"]*)"[^>]*?)(\/>|>([\s\S]*?)<\/c>)/g, m;
    addrs.forEach(function (a) { 要る[a] = true; });
    while ((m = re.exec(xml))) {
      if (/<c[\s\/>]/.test(m[4] || '')) return null;
      if (要る[m[2]] !== true) continue;
      if (片[m[2]]) return null;
      並び.push(xml.slice(前, m.index));
      片[m[2]] = { 所: 並び.length };
      並び.push(m[0]);
      前 = m.index + m[0].length;
      数++;
    }
    if (数 !== Object.keys(要る).length) return null;
    並び.push(xml.slice(前));
    return {
      書く: function (a, spec, book) { var i = 片[a].所; 並び[i] = setCell(並び[i], a, spec, book); },
      片を全部つなぐ: function () { return 並び.join(''); }
    };
  }

  /** シート1枚ぶんの書き換えを予約する。cells = { 'A1': {v,t}, ... } */
  /* opts.足してよい(addr)（c0g v5.1 §1）＝ファイルに 無い マスを 足して よいか。客が 打った 箱が その まま 在る マスだけ true。
       無い・false ⇒ 足さず 声を 出して 止める（貼る・並べ替え・挿入 等で 入った 物は 書式・式が ずれる＝c0g-2）。順は 溢れ→消す→足してよい（§2） */
  function setValues(book, sheetName, cells, opts) {
    var sh = sheetOf(book, sheetName);
    return ensureSst(book).then(function () {
      return book.dirty[sh.part] ? Promise.resolve(book.dirty[sh.part]) : book.zip.text(sh.part);
    }).then(function (xml) {
      var 守る = 守りの範囲(xml), 札たち = [], 字たち = [];
      book._今の板 = sheetName;
      if (!book.書けなかった) book.書けなかった = [];
      if (typeof book.書いた数 !== 'number') book.書いた数 = 0;
      /* ★c0g★ 無い マスを 先に 足す（守りの 中・消す・溢れ先 は 足さない＝溢れ先に 定数を 置くと Excel で #SPILL!） */
      var 足す = [], 足せない = [], 飛ばす = {}, 在る = 在る番地(xml);
      var 足してよい = opts && typeof opts.足してよい === 'function' ? opts.足してよい : function () { return false; };
      Object.keys(cells).forEach(function (addr) {
        var sp = cells[addr];
        if (!sp || sp.消す || 在る[String(addr).toUpperCase()]) return;
        if (sp.溢れ) { 飛ばす[addr] = true; return; }
        if (!(sp.答え && !sp.消す) && 守る(addr)) return;   /* 下で 数える */
        if (足してよい(addr)) 足す.push(addr); else 足せない.push(addr);
      });
      if (足せない.length) {
        throw new Error('シート「' + sheetName + '」の ファイルに 無い マス（' + 足せない.slice(0, 3).join('・') + (足せない.length > 3 ? ' ほか' + (足せない.length - 3) + '個' : '') + '）へ 入った 物の 中に、まだ 書き出せない 物（貼る・並べ替え・挿入・元に戻す・やり直し 等）が あります。Excel で 同じ 操作を して下さい');
      }
      try { xml = マスを足す(xml, 足す); }
      catch (e) { if (e && e.読めない形) throw new Error('シート「' + sheetName + '」の ' + e.message); throw e; }
      var 片たち = 片に分ける(xml, Object.keys(cells).filter(function (a) { return !飛ばす[a] && !(cells[a] && cells[a].消す && !在る[a.toUpperCase()]) && !(守る(a) && !(cells[a] && cells[a].答え)); }));
      Object.keys(cells).forEach(function (addr) {
        if (飛ばす[addr]) return;
        /* ★式の 答え（.答え）は 守りの 中でも 書く★（2026-12-19 c0j-a 本番前 止め1）
             setCell は <f>（共有・配列の 印）を 残して <v> だけ 替える＝式は 壊れない。
             前は 守りで 飛ばし、計算し直さない 読み手（プレビュー 等）で 共有の 元・配列・溢れ先 の 答えが 古い まま 出た */
        var 答えだけ = !!(cells[addr] && cells[addr].答え && !cells[addr].消す);
        /* ★c0i D §2★ 守りの 中（共有の 元・配列・データテーブル）は 式を 足さない＝答えだけ 今日 通り・数える */
        if (cells[addr] && cells[addr].式 && 守る(addr)) {
          (book.c0i守り = book.c0i守り || []).push({ sheet: sheetName, addr: addr });
          cells[addr] = Object.assign({}, cells[addr]); delete cells[addr].式;
        }
        if (!答えだけ && 守る(addr)) {
          /* ★客が 打った・消した 物だけ 数えて 帯で 言う★ */
          book.書けなかった.push({ sheet: sheetName, addr: addr, 何: cells[addr] && cells[addr].消す ? '消す' : '値' });
          return;
        }
        if (片たち && !在る[addr.toUpperCase()] && cells[addr] && cells[addr].消す) { /* 無い マスを 消す＝何も しない（前と 同じ） */ }
        else try { if (片たち) 片たち.書く(addr, cells[addr], book); else xml = setCell(xml, addr, cells[addr], book); }
        catch (e) { if (e && e.読めない形) throw new Error('シート「' + sheetName + '」の ' + e.message); throw e; }
        /* ★TABLE-HEAD-B1 R2★ 打った 字・消した マスだけ（数に なる 物・式・式の 答え・溢れ・札に できない 字は 表を 触らない） */
        var q = cells[addr];
        if (q.消す) 札たち.push({ addr: addr, 札: null });
        else if (q.t === 's' && !q.数なら && !q.式 && !q.答え && !q.溢れ && 札にできるか(q.v)) 札たち.push({ addr: addr, 札: String(q.v) });
        /* ★TABLE-HEAD-B2-2 R3★ 見出しに なり得る 字（表の 見出しの 行かは 札を直す が 見る） */
        if (!q.消す && q.t === 's' && !q.数なら && !q.式 && !q.答え && !q.溢れ) 字たち.push({ addr: addr, 字: String(q.v) });
      });
      if (片たち) xml = 片たち.片を全部つなぐ();
      book.dirty[sh.part] = xml;
      return 札を直す(book, sh, xml, 札たち, 字たち);
    });
  }

  /* ══ ★★板を 足す★★ ══（2026-09-21）
       ★★なぜ 要るか★★
         司さん「★全部 保存しろや、断る 理由が なんか あるんか★」（ア）
         `js/book-open.js` の `saveXlsxLike()` は こう 書いて ありました
           `if (opened.sheetNames.indexOf(sh.name) < 0) return;`
         ⇒★うちで 足した 板は 書き出す 先に 入りません★
           （`lib/hairanai.js` が 数えて 言う 物）
         ⇒★「出来ない から」では ありません★＝足りないのは 口 だけ でした。
       ★★直す 部品は 4つ★★（★1つでも 抜けると 実Excel が 修復を 言います★）
         ①`xl/worksheets/sheetN.xml` ... 板の 中身（★足す★）
         ②`xl/workbook.xml` の `<sheets>` ... 1行 足す（名前・`sheetId`・`r:id`）
         ③`xl/_rels/workbook.xml.rels` ... 1行 足す（`rId` ⇒ 部品名）
         ④`[Content_Types].xml` ... 1行 足す（板の 型）
       ★★番号は 空いて いる 物を 使います★★
         `sheetN.xml` の N ／ `rIdN` の N ／ `sheetId`
         ＝どれも ★今 在る 一番 大きい 数 ＋ 1★
         ＝★数え直さずに 決めると ぶつかります★
       ★★`xl/calcChain.xml` は 触りません★★
         ＝★消して 良いかを 測って いません★（★見立てで 消さない★）
         ＝`save()` が `fullCalcOnLoad` を 立てるので ★開いた 時に 計算し直します★
         ⇒★これで 足りるかは 経営者1 が 実Excel で 数えます★
       ★★測って いない 事★★
         ・★実Excel が この 包みを どう 開くかは ここでは 測れません★
         ・★板の 中の 飾り（罫線・塗り）は 書きません★＝値と 式だけ
         ・★`.xlsb` は 別物★（`workbook.bin` が 2進） */
  function 空き番号(zip, 頭, 尾) {
    var 大 = 0;
    zip.names().forEach(function (n) {
      if (n.indexOf(頭) !== 0) return;
      var 尻 = n.slice(頭.length);
      if (尻.slice(-尾.length) !== 尾) return;
      var v = parseInt(尻.slice(0, 尻.length - 尾.length), 10);
      if (isFinite(v) && v > 大) 大 = v;
    });
    return 大 + 1;
  }
  /** ★`Id="rIdN"` の 一番 大きい N ＋ 1★ */
  function 空きrId(relsXml) {
    var 大 = 0, i = 0, s = String(relsXml || ''), 鍵 = ' Id="rId';
    while (true) {
      var a = s.indexOf(鍵, i);
      if (a < 0) break;
      var b = s.indexOf('"', a + 鍵.length);
      if (b < 0) break;
      var v = parseInt(s.slice(a + 鍵.length, b), 10);
      if (isFinite(v) && v > 大) 大 = v;
      i = b + 1;
    }
    return 'rId' + (大 + 1);
  }
  /** ★`sheetId="N"` の 一番 大きい N ＋ 1★ */
  function 空きsheetId(wbXml) {
    var 大 = 0, i = 0, s = String(wbXml || ''), 鍵 = ' sheetId="';
    while (true) {
      var a = s.indexOf(鍵, i);
      if (a < 0) break;
      var b = s.indexOf('"', a + 鍵.length);
      if (b < 0) break;
      var v = parseInt(s.slice(a + 鍵.length, b), 10);
      if (isFinite(v) && v > 大) 大 = v;
      i = b + 1;
    }
    return 大 + 1;
  }

  /** ★板の xml を 作る★（★値と 式だけ★＝飾りは 書きません）
   *  ★字は `inlineStr` で 書きます★＝★共有文字列を 触らない★
   *    （触ると 元の 板が 指して いる 番号が ずれる 恐れが 在ります） */
  var 板の式数 = 0;   /* ★c0i★ 板のxml が 書いた 式の 数（板を足す が 本へ 移す） */
  function 板のxml(cells, 書式s) {
    書式s = 書式s || {};
    var 行 = {};
    Object.keys(cells || {}).forEach(function (a) {
      var m = /^([A-Z]+)(\d+)$/.exec(a);
      if (!m) return;
      var r = parseInt(m[2], 10);
      (行[r] = 行[r] || []).push({ 番地: a, 中: cells[a] });
    });
    var 番号 = Object.keys(行).map(Number).sort(function (a, b) { return a - b; });
    var 出 = '';
    番号.forEach(function (r) {
      出 += '<row r="' + r + '">';
      行[r].forEach(function (c) {
        var v = (c.中 && c.中.v !== undefined) ? c.中.v : null;
        var t = c.中 && c.中.t;
        /* ★c0i D★ 式（spec.式）は 空の 枝より 先に 見る（答えが '' の 式も ここ）。有限で ない 数は 今日 通り */
        if (c.中 && c.中.式 && v !== null && (t === 'b' || t === 's' || t === 'e' || typeof v === 'string' || isFinite(Number(v)))) {
          var 頭f = '<c r="' + c.番地 + '"' + (書式s[c.番地] != null ? ' s="' + 書式s[c.番地] + '"' : '');
          if (t === 'b') 出 += 頭f + ' t="b"><f>' + escF(c.中.式) + '</f><v>' + (v ? 1 : 0) + '</v></c>';
          else if (t === 'e') 出 += 頭f + ' t="e"><f>' + escF(c.中.式) + '</f><v>' + esc(String(v)) + '</v></c>';   /* ★c0i-2★ */
          else if (t === 's' || typeof v === 'string') 出 += 頭f + ' t="str"><f>' + escF(c.中.式) + '</f><v>' + escF(String(v)) + '</v></c>';
          else 出 += 頭f + '><f>' + escF(c.中.式) + '</f><v>' + Number(v) + '</v></c>';
          板の式数 = (板の式数 || 0) + 1;
          return;
        }
        if (v === null || v === '') { 出 += '<c r="' + c.番地 + '"' + (書式s[c.番地] != null ? ' s="' + 書式s[c.番地] + '"' : '') + '/>'; return; }
        if (t === 'e') {
          出 += '<c r="' + c.番地 + '"' + (書式s[c.番地] != null ? ' s="' + 書式s[c.番地] + '"' : '') + ' t="e"><v>' + esc(String(v)) + '</v></c>';   /* ★誤りの 定数★（b1-hozon） */
        } else if (t === 's' || typeof v === 'string') {
          出 += '<c r="' + c.番地 + '"' + (書式s[c.番地] != null ? ' s="' + 書式s[c.番地] + '"' : '') + ' t="inlineStr"><is><t xml:space="preserve">'
            + esc(String(v)) + '</t></is></c>';
        } else if (!isFinite(Number(v))) {
          出 += '<c r="' + c.番地 + '"' + (書式s[c.番地] != null ? ' s="' + 書式s[c.番地] + '"' : '') + ' t="e"><v>#NUM!</v></c>';   /* ★最後の 守り（c0a-xlsx）＝<v>Infinity</v> は 開けない★ */
        } else {
          出 += '<c r="' + c.番地 + '"' + (書式s[c.番地] != null ? ' s="' + 書式s[c.番地] + '"' : '') + '><v>' + v + '</v></c>';
        }
      });
      出 += '</row>';
    });
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
      + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
      + '<sheetData>' + 出 + '</sheetData></worksheet>';
  }

  /* ★★名前を `addSheet` に しない★★（2026-09-21）
       `tests/unused-param.test.mjs` は ★関数の 名前で 呼び出しを 数えます★。
       `addSheet` は もう ★2個 在りました★
         `book.html:17339 addSheet()`（画面の ボタン・引数 0）
         `exally-formula.js:34 addSheetToEngine(name)`
       ⇒私の `addSheet(book, name, cells)` を 足したら
         ★「3つ 受けるのに 誰も 1つしか 渡して いない」と 誤報★されました。
       ⇒`板を足す` に しました（★repo に 0個★ と 数えて から 付けました）。
       ★★今日 3回目です★★（`数える` / `読む` / `addSheet`）
       ⇒★名前を 付ける 前に repo に 何個 在るか 数える★ */
  /** ★★板を 1枚 足す★★
   *  @param book  `open()` が 返した 物
   *  @param name  板の 名前
   *  @param cells `{ 'A1': { v, t } }`（`setValues` と 同じ 形・★省いても よい★）
   *  戻り ... `{ 部品, rId, sheetId }`（★足した 物を 名指しで 返します★）
   *  ★もう 在る 名前なら 投げます★（★黙って 2枚に しない★） */
  function 板を足す(book, name, cells) {
    if (!name) throw new Error('板の名前がありません');
    /* ★SHEETNAME W1★ 今日も XML として 壊れる 字だけ 断る（タブ・改行・CR は 今日の まま＝NAME-LEGAL）。何も 変える 前に 見る */
    if (/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(^|[^\uD800-\uDBFF])[\uDC00-\uDFFF]/.test(String(name))) {
      throw new Error('このシート名は Excel に書けません: ' + String(name).replace(/[\u0000-\u001F\uFFFE\uFFFF\uD800-\uDFFF]/g, '?'));
    }
    /* ★SHEETNAME W3★ 大文字 小文字を 区別しない（Excel・画面 book.html シート名が在る と 同じ） */
    for (var i = 0; i < book.sheets.length; i++) {
      if (String(book.sheets[i].name).toLowerCase() === String(name).toLowerCase()) throw new Error('もう在る板です: ' + name);
    }
    var zip = book.zip;
    var 番 = 空き番号(zip, 'xl/worksheets/sheet', '.xml');
    var 部品 = 'xl/worksheets/sheet' + 番 + '.xml';
    var rId = 空きrId(book.relsXml);
    var sheetId = 空きsheetId(book.workbookXml);

    /* ①板の 中身 */
    /* ★c0h v2★ 足した 板は s が 無い＝標準（0）の 上に 書式を 当てる */
    var 書式s = {};
    Object.keys(cells || {}).forEach(function (a) {
      var sp = cells[a];
      if (!sp || sp.消す || sp.書式 == null || sp.v === null || sp.v === undefined || sp.v === '') return;
      if (!book.書式) return;
      var ns = 書式のs(book, 0, sp.書式, a, name);
      if (ns !== null) { 書式s[a] = ns; book.書式を書いた数 = (book.書式を書いた数 || 0) + 1; (book.書式を書いた所 = book.書式を書いた所 || []).push(name + '|' + a); }
    });
    var 式前 = 板の式数;
    zip.addText(部品, 板のxml(cells, 書式s));
    book.式を書いた数 = (book.式を書いた数 || 0) + (板の式数 - 式前);   /* ★c0i★ 足した 板に 書いた 式 */

    /* ②`<sheets>` に 1行 */
    if (book.workbookXml.indexOf('</sheets>') < 0) {
      throw new Error('workbook.xml に <sheets> がありません');
    }
    /* ★SHEETNAME W1・W2★ 名は 属の字（" も 戻す）・置き換えは 関数で 渡す（名の $& $' 等を 型に しない） */
    var 足す行 = '<sheet name="' + 属の字(name) + '" sheetId="' + sheetId + '" r:id="' + rId + '"/></sheets>';
    book.workbookXml = book.workbookXml.replace('</sheets>', function () { return 足す行; });

    /* ③rels に 1行 */
    var 足すrel = '<Relationship Id="' + rId + '"'
      + ' Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"'
      + ' Target="worksheets/sheet' + 番 + '.xml"/></Relationships>';
    book.relsXml = book.relsXml.replace('</Relationships>', function () { return 足すrel; });
    zip.replaceText('xl/_rels/workbook.xml.rels', book.relsXml);

    /* ④`[Content_Types].xml` は `save()` で まとめて 直します */
    book.addedTypes = book.addedTypes || [];
    book.addedTypes.push('<Override PartName="/' + 部品 + '"'
      + ' ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');

    book.sheets.push({ name: name, rid: rId, part: 部品 });
    return { 部品: 部品, rId: rId, sheetId: sheetId };
  }

  /** 保存する。★触っていない部品は1バイトも変えずに写る★
   *  戻り: Promise<{ bytes, log }>（log = 書き換えた部品を圧縮できたか） */
  /* ★TABLE-HEAD-B2-2 R3★ 見出しを 替えた 本だけ 先に 列の 名と 式を 直す。直せなければ 投げる＝ファイルを 出さない */
  function save(book) {
    if (!book.改名 || !Object.keys(book.改名).length) return 書き出す(book);
    return 見出しを替える(book).then(function () { return 書き出す(book); });
  }
  function 書き出す(book) {
    var zip = book.zip;
    Object.keys(book.dirty).forEach(function (part) { zip.replaceText(part, book.dirty[part]); });
    書式を書き戻す(book);   /* ★c0h v2★ styles.xml は 1回だけ */

    // 共有文字列に足した物を書き戻す（件数も増やす）
    if (book.sst && book.sst.xml && book.sst.added.length) {
      var add = book.sst.added.map(function (s) { return '<si><t xml:space="preserve">' + esc(s) + '</t></si>'; }).join('');
      var xml = book.sst.xml.replace(/<\/sst>\s*$/, add + '</sst>');
      var total = book.sst.count + book.sst.added.length;
      xml = xml.replace(/(<sst\b[^>]*?)\scount="\d+"/, '$1 count="' + total + '"')
        .replace(/(<sst\b[^>]*?)\suniqueCount="\d+"/, '$1 uniqueCount="' + total + '"');
      zip.replaceText('xl/sharedStrings.xml', xml);
    }

    // ★開いた時に必ず計算し直させる（保険。本命は <v> を自分で埋めること）★
    var wbx = book.workbookXml;
    if (/<calcPr\b[^>]*\/>/.test(wbx)) {
      wbx = wbx.replace(/<calcPr\b([^>]*?)\s*\/>/, function (_, a) {
        return '<calcPr' + a.replace(/\s+fullCalcOnLoad="[^"]*"/g, '') + ' fullCalcOnLoad="1"/>';
      });
    } else if (/<calcPr\b/.test(wbx)) {
      wbx = wbx.replace(/<calcPr\b([^>]*?)>/, '<calcPr$1 fullCalcOnLoad="1">');
    } else {
      wbx = wbx.replace(/<\/workbook>/, '<calcPr calcId="0" fullCalcOnLoad="1"/></workbook>');
    }
    zip.replaceText('xl/workbook.xml', wbx);

    /* ★★式を 消したら calcChain を 外す★★（2026-12-19 c0j-a3 §3）＝消した 式の 項目が 残ると Excel が 開けない（k1）・部品ごと 外せば 開く（k8）
         rels の Type で 探す（名前で 探さない）・Target は 板と 同じ 直し方（先頭の '/' と 'xl/' を 外す） */
    var 外す型 = null;
    if (book.式を消した && book.relsXml) {
      var rel = (book.relsXml.match(/<Relationship\b[^>]*\/>/g) || []).filter(function (x) { return /\bType="[^"]*\/calcChain"/.test(x); })[0];
      var tg = rel ? (rel.match(/\bTarget="([^"]*)"/) || [])[1] : null;
      if (rel && tg) {
        var 部品 = 'xl/' + tg.replace(/^\//, '').replace(/^xl\//, '');
        zip.remove(部品);
        book.relsXml = book.relsXml.replace(rel, '');
        zip.replaceText('xl/_rels/workbook.xml.rels', book.relsXml);
        外す型 = '/' + 部品;
      }
    }

    /* ★★足した 板の 型を [Content_Types].xml に 入れます★★（2026-09-21）
         ★ここが 抜けると 実Excel は 修復を 言います★（板は 在るのに 型が 無い） */
    /* ★足した 型と 外した calcChain の 型は 1回で 読んで 1回で 書く★（c0j-a3） */
    if ((book.addedTypes && book.addedTypes.length) || 外す型) {
      return zip.text('[Content_Types].xml').then(function (ct) {
        if (ct.indexOf('</Types>') < 0) throw new Error('[Content_Types].xml が読めません');
        if (外す型) ct = ct.replace(/<Override\b[^>]*\/>/g, function (o) {
          var pn = (o.match(/\bPartName="([^"]*)"/) || [])[1];
          return pn && pn.toLowerCase() === 外す型.toLowerCase() ? '' : o;
        });
        if (book.addedTypes && book.addedTypes.length) { var 足す型 = book.addedTypes.join('') + '</Types>'; ct = ct.replace('</Types>', function () { return 足す型; }); }   /* ★SHEETNAME W2★ */
        zip.replaceText('[Content_Types].xml', ct);
        return zip.build();
      });
    }
    return zip.build();
  }

  /** 中身から見て、どの形式か（拡張子を信じない） */
  function kindOf(zip) {
    if (zip.has('xl/workbook.bin')) return 'xlsb';
    if (zip.has('xl/vbaProject.bin')) return 'xlsm';
    if (zip.has('xl/workbook.xml')) return 'xlsx';
    return 'unknown';
  }

  /* ★★c0i A§1 守り表★★ 開いた 時の バイトから 1回 作る＝板名 → function(addr) 真なら 式を 足さない。
       共有の 元・配列・データテーブルの 範囲（守りの範囲）＋ cm・vm の マス ＋ XML に <f> が 在る マス */
  /* ★TABLE-HEAD-A R1★ 表の 部品の 属性の 字を 戻す＝XML（&amp; &#10; 等）→ _xHHHH_（1回で 読む＝_x005F_x000a_ は 字の _x000a_） */
  function 属性を戻す(s) {
    return String(s).replace(/&(?:#x([0-9A-Fa-f]+)|#(\d+)|(amp|lt|gt|quot|apos));/g, function (a, h, d, n) {
      return n ? { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[n] : String.fromCodePoint(h ? parseInt(h, 16) : +d);
    }).replace(/_x([0-9A-Fa-f]{4})_/g, function (a, h) { return String.fromCharCode(parseInt(h, 16)); });
  }
  /* 表の 部品 1つ → {r1,r2,c1,c2（0 始まり）, h, t, 列}。範囲か 行の 数が 読めなければ null・列が 読めなければ 列:null */
  function 表を読む(xml) {
    var 頭 = (xml.match(/<(?:\w+:)?table\b(?:"[^"]*"|[^>"])*>/) || [])[0] || '';
    var ab = ((頭.match(/\bref="([^"]*)"/) || [])[1] || '').split(':'), s0 = 番地(ab[0]), e0 = 番地(ab[1] || ab[0]);
    if (!s0 || !e0) return null;
    var h = (頭.match(/\bheaderRowCount="([^"]*)"/) || [])[1], t = (頭.match(/\btotalsRowCount="([^"]*)"/) || [])[1];
    h = h === undefined ? 1 : /^\d+$/.test(h) ? +h : NaN; t = t === undefined ? 0 : /^\d+$/.test(t) ? +t : NaN;
    var 列 = (xml.match(/<(?:\w+:)?tableColumn\b(?:"[^"]*"|[^>"])*>/g) || []).map(function (g) {
      var 取る = function (n) { var m = g.match(new RegExp('\\s' + n + '="([^"]*)"')); return m ? 属性を戻す(m[1]) : null; };
      return { 名: 取る('name'), 関数: 取る('totalsRowFunction'), 札: 取る('totalsRowLabel') };
    });
    if (列.length !== e0.c - s0.c + 1 || 列.some(function (x) { return x.名 === null; })) 列 = null;
    return { r1: s0.r - 1, r2: e0.r - 1, c1: s0.c - 1, c2: e0.c - 1, h: h, t: t, 列: 列 };
  }
  /* ══ ★★TABLE-HEAD-B1：集計の 行に 打った 字・消した マスは 表の 部品の 札（totalsRowLabel）も 直す★★（2026-12-22・紙 sadame_exally_tablehead_b1_v2）══
       Excel は マスの 字と 札が 違う ファイルを 開けない。札の 字＝改行は LF に 畳み _x000a_ で 書く */
  function 改行を畳む(s) { return String(s).replace(/\r\n?/g, '\n'); }
  function 札の字(s) {
    return 改行を畳む(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
      .replace(/[\u0000-\u001f]/g, function (c) { return '_x' + ('000' + c.charCodeAt(0).toString(16)).slice(-4) + '_'; });
  }
  /* ★R1★ 判定と 書き手が 同じ 物を 見る。1000字＝実Excel で 測った 上限（32767字は 開けない） */
  function 札にできるか(s) {
    s = String(s);
    return s.length >= 1 && s.length <= 1000 && !/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/.test(s) && 属性を戻す(札の字(s)) === 改行を畳む(s);
  }
  /* 表の 部品の i 番目の 列に 札を 書く（札 null＝消す）。直す 所が 無ければ 同じ 字を 返す・列の 数が 合わなければ 投げる */
  function 札を書く(xml, i, 数, 札) {
    var n = -1;
    var 出 = xml.replace(/<((?:\w+:)?)tableColumn\b((?:"[^"]*"|[^>"])*?)(\/>|>([\s\S]*?)<\/\1tableColumn\s*>)/g, function (全, 頭, 属, 尾, 中) {
      n++;
      if (n !== i) return 全;
      var 式 = /<(?:\w+:)?totalsRowFormula\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:\w+:)?totalsRowFormula\s*>)/;
      var 今 = 属.match(/\stotalsRowLabel="([^"]*)"/), 関 = /\stotalsRowFunction="/.test(属), 式有 = !!中 && 式.test(中);
      if (!関 && !式有 && (札 === null ? !今 : !!今 && 属性を戻す(今[1]) === 改行を畳む(札))) return 全;
      属 = 属.replace(/\stotalsRowLabel="[^"]*"/, '').replace(/\stotalsRowFunction="[^"]*"/, '').replace(/\s+$/, '');
      if (札 !== null) 属 += ' totalsRowLabel="' + 札の字(札) + '"';
      return '<' + 頭 + 'tableColumn' + 属 + (中 === undefined ? '/>' : '>' + (式有 ? 中.replace(式, '') : 中) + 尾.slice(1 + 中.length));
    });
    if (n + 1 !== 数) throw new Error('表を 書けません');
    return 出;
  }
  function 式が残るか(xml, addr) {
    var m = xml.match(new RegExp('<c\\b[^>]*?\\br="' + rx(addr) + '"[^>]*?(?:/>|>([\\s\\S]*?)</c>)'));
    return !!m && /<f[\s>\/]/.test(m[1] || '');
  }
  /* ★R2★ 書いた マスの うち 表の 集計の 行に 在る 物だけ。無ければ 表の 部品は 1バイトも 触らない */
  function 札を直す(book, sh, xml, 札たち, 字たち) {
    if (!札たち.length && !字たち.length) return Promise.resolve(book);
    return 表の行の守り(book, sh, xml).then(function (守) {
      var 組 = {};
      札たち.forEach(function (w) {
        var p = 番地(w.addr);
        /* ★<f> が 残った マスは 触らない★＝保存の 後に 打ち直した 時は 式の 印が 無く <f> が 残る。札を 付けると Excel が 開けない */
        var 当たり = !p ? [] : 守.表たち.filter(function (b) { return b.列 && b.集計行 === p.r - 1 && p.c - 1 >= b.c1 && p.c - 1 <= b.c2; });
        /* ★速さ（c0g-2）★ 板を 探すのは 集計の 行の マスだけ（前は 字の マス 全部で 板を 端から 探した＝3万の 字で 19秒） */
        if (当たり.length && !式が残るか(xml, w.addr)) 当たり.forEach(function (b) {
          (組[b.部品] = 組[b.部品] || []).push({ i: p.c - 1 - b.c1, 数: b.列.length, 札: w.札 });
        });
      });
      /* ★TABLE-HEAD-B2-2 R3★ 見出しの 行の 字が 列の 名と 違う（大小は 見ない）＝save() の 頭で 名と 式を 替える */
      字たち.forEach(function (w) {
        var p = 番地(w.addr);
        if (p) 守.表たち.forEach(function (b) {
          var i = p.c - 1 - b.c1;
          if (!b.列 || b.見出し行 !== p.r - 1 || i < 0 || i >= b.列.length) return;
          if (守.不明 && w.字.toLowerCase() !== b.列[i].名.toLowerCase()) throw new Error('表を 書けません');   /* 判定が 先に 断る */
          book.改名 = book.改名 || {};
          if (w.字.toLowerCase() !== b.列[i].名.toLowerCase()) (book.改名[b.部品] = book.改名[b.部品] || {})[i] = { 字: w.字, 板: sh.part, addr: w.addr };
          else if (book.改名[b.部品]) { delete book.改名[b.部品][i]; if (!Object.keys(book.改名[b.部品]).length) delete book.改名[b.部品]; }
        });
      });
      return Promise.all(Object.keys(組).map(function (部) {
        return Promise.resolve(book.dirty[部] || book.zip.text(部)).then(function (元) {
          var 新 = 組[部].reduce(function (x, w) { return 札を書く(x, w.i, w.数, w.札); }, 元);
          if (新 !== 元) book.dirty[部] = 新;
        });
      }));
    }).then(function () { return book; });
  }
  /* ══ ★★TABLE-HEAD-B2-1：表の 見出しの 名前を 替える ための 関数（まだ 誰も 呼ばない）★★（2026-12-22・紙 sadame_exally_tablehead_b2_1_v3）══
       null＝「できない」。当て推量は しない。式は XML を 戻した 後の 字で 受ける */
  var 列名の字の控え;
  /* ★P1★ 使ってよい 字＝実Excel に 作らせて 測った 字だけ（shift_jis の 2バイトの 字・半角カナ・ASCII・LF・¥—−〜。濁点や 繰り返しの 記号だけの 字は 外す） */
  function 列名の字() {
    if (列名の字の控え !== undefined) return 列名の字の控え;
    var 組 = Object.create(null), 読, i, a, b, s;
    try { 読 = new TextDecoder('shift_jis'); } catch (e) { return (列名の字の控え = null); }
    for (i = 0x20; i < 0x7f; i++) 組[String.fromCharCode(i)] = 1;
    for (i = 0xa1; i < 0xe0; i++) 組[String.fromCharCode(0xfec0 + i)] = 1;
    for (a = 0x81; a <= 0xfc; a++) {
      for (b = 0x40; b <= 0xfc; b++) {
        s = 読.decode(new Uint8Array([a, b]));
        if (s.length === 1 && s !== '\ufffd' && !/[\ue000-\uf8ff]/.test(s)) 組[s] = 1;
      }
    }
    ['\n', '\u00a5', '\u2014', '\u2212', '\u301c'].forEach(function (c) { 組[c] = 1; });
    ['\u309b', '\u309c', '\u309d', '\u309e', '\u30fd', '\u30fe'].forEach(function (c) { delete 組[c]; });
    return (列名の字の控え = 組);
  }
  /* Excel が 同じ 名と 見る 2つは 必ず 同じ 鍵に なる（実Excel の 36703個で 穴 0）。逆（鍵が 同じでも Excel は 別）は 在り得る＝断る 側 */
  function 列名の鍵(s) {
    if (typeof s !== 'string') return null;
    s = s.replace(/\r\n/g, '\n');
    if (s.length < 1 || s.length > 255 || /_x[0-9a-f]{4}_/i.test(s)) return null;
    var 組 = 列名の字(), i;
    if (!組) return null;
    for (i = 0; i < s.length; i++) if (!組[s.charAt(i)]) return null;
    if (/(^|[^\u3041-\u3093\u30a1-\u30f6\uff66-\uff6f\uff71-\uff9f])[\u30fc\uff70\u2015]/.test(s)) return null;   /* ー ｰ ― は カナの 直後だけ */
    if (/(^|[^\uff66-\uff6f\uff71-\uff9d])[\uff9e\uff9f]/.test(s)) return null;   /* ﾞ ﾟ は 半角カナの 直後だけ */
    return s.normalize('NFKC').toLowerCase().toUpperCase().toLowerCase().normalize('NFKC')
      .replace(/\u00a5/g, '\\').replace(/\u2015/g, '\u30fc').replace(/[\u3099\u309a]/g, '');
  }
  /* ★P2★ 前後の 空きは 書かない */
  function 新しい列名にできるか(s) { return 列名の鍵(s) !== null && s.trim() === s; }

  var 式の印 = { '#all': 1, '#data': 1, '#headers': 1, '#totals': 1, '#this row': 1 };
  /* f[i]＝「[」の 中の 1つ。閉じる ] の 番地（' の 次の 字は 見ない・裸の [ が 在る／閉じない＝-1） */
  function 角を閉じる(f, i) {
    for (i++; i < f.length; i++) {
      var c = f.charAt(i);
      if (c === "'") i++;
      else if (c === '[') return -1;
      else if (c === ']') return i;
    }
    return -1;
  }
  /* 角の 中の 字 → 印なら -1・列なら 番号・分からなければ null */
  function 角の中の列(字, 列名たち) {
    if (字.charAt(0) === '#') return Object.prototype.hasOwnProperty.call(式の印, 字.toLowerCase()) ? -1 : null;
    var 名 = '', i;
    for (i = 0; i < 字.length; i++) {
      if (字.charAt(i) === "'" && ++i >= 字.length) return null;
      名 += 字.charAt(i);
    }
    名 = 名.toLowerCase();
    for (i = 0; i < 列名たち.length; i++) if (String(列名たち[i]).replace(/\r\n/g, '\n').toLowerCase() === 名) return i;
    return null;
  }
  /* ★P3★ 式の 中の「表[列]」を 全部 出す。★" " の 外の [ は 1つ 残らず 説明が 付く★＝付かない 物が 1つでも 在れば null（飛ばさない）。
       表たち＝本の 表 全部 [{名, 列名たち}]・中＝f が その 表の calculatedColumnFormula／totalsRowFormula なら 表の 番号・違えば -1
       始・終＝CRLF を LF に 畳んだ 式の 中の 番地（[ ] は 含まない・' の 付いた 生の 字） */
  function 式の表の列(f, 表たち, 中) {
    if (typeof f !== 'string' || !f || !表たち) return null;
    f = f.replace(/\r\n/g, '\n');
    var 出 = [], i = 0, 他 = false, 直前 = false, 語 = /[^ \n"'()+\-*\/^&=<>,;:!{}\[\]#%@$]+/g, 本 = /^\[(\d+)\](?:!|[^ \n"'()+\-*\/^&=<>,;:!{}\[\]#%@$][^ \n"'()+\-*\/^&=<>,;!{}\[\]#%@$]*!)/;
    /* i＝[ の 番地 → 閉じた 次の 番地か -1 */
    function 角(i, 表) {
      var b = 表たち[表], j, k, 列;
      if (!b || !b.列名たち) return -1;
      function 足す(s, e) {
        列 = 角の中の列(f.slice(s, e), b.列名たち);
        if (列 === null) return false;
        if (列 >= 0) 出.push({ 表: 表, 始: s, 終: e, 列: 列 });
        return true;
      }
      if (f.charAt(i + 1) === ']') return i + 2;
      for (j = i + 1; f.charAt(j) === ' ';) j++;
      if (f.charAt(j) !== '[') { k = 角を閉じる(f, i); return k >= 0 && 足す(i + 1, k) ? k + 1 : -1; }
      for (;;) {
        if (f.charAt(j) !== '[') return -1;
        k = 角を閉じる(f, j);
        if (k < 0 || !足す(j + 1, k)) return -1;
        for (j = k + 1; f.charAt(j) === ' ';) j++;
        if (f.charAt(j) === ']') return j + 1;
        if (f.charAt(j) !== ',' && f.charAt(j) !== ':') return -1;
        for (j++; f.charAt(j) === ' ';) j++;
      }
    }
    while (i < f.length) {
      var c = f.charAt(i), 前他 = 他, 前直前 = 直前, m, j, 深;
      他 = 直前 = false;
      if (c === '"' || c === "'") {
        for (j = i + 1; ; j += 2) { j = f.indexOf(c, j); if (j < 0) return null; if (f.charAt(j + 1) !== c) break; }
        if (c === "'") {
          if (f.charAt(j + 1) !== '!') return null;
          m = f.slice(i + 1, j); 他 = m.indexOf('[') >= 0 && m.slice(0, 3) !== '[0]'; 直前 = true; j++;
        }
        i = j + 1; continue;
      }
      if (c === ']') return null;
      if (c === '[') {
        if (前直前) return null;
        m = 本.exec(f.slice(i));
        if (m) { 他 = +m[1] !== 0; 直前 = true; i += m[0].length; continue; }
        if (!(中 >= 0)) return null;
        i = 角(i, 中); if (i < 0) return null;
        continue;
      }
      語.lastIndex = i; m = 語.exec(f);
      if (!m || m.index !== i) { i++; continue; }
      j = i + m[0].length;
      if (f.charAt(j) === '!') { 直前 = true; i = j + 1; continue; }
      if (f.charAt(j) !== '[') { i = j; continue; }
      if (前他) {   /* 他の 本の 表＝対の ] まで 通る */
        for (深 = 0; j < f.length; j++) {
          if (f.charAt(j) === "'") j++;
          else if (f.charAt(j) === '[') 深++;
          else if (f.charAt(j) === ']' && --深 === 0) break;
        }
        if (j >= f.length) return null;
        i = j + 1; continue;
      }
      var 表 = -1;
      for (深 = 0; 深 < 表たち.length; 深++) if (String(表たち[深].名).toLowerCase() === m[0].toLowerCase()) { 表 = 深; break; }
      if (表 < 0) return null;
      i = 角(j, 表); if (i < 0) return null;
    }
    return 出;
  }
  /* ★P4★ 替え＝{表の 番号: {列の 番号: 新しい 名}}。1回で 全部 替える（a→b と b→c が 混ざらない）。替える 所が 無ければ 同じ 字 */
  function 式を替える(f, 表たち, 中, 替え) {
    var 所 = 式の表の列(f, 表たち, 中), 有 = Object.prototype.hasOwnProperty;
    if (!所) return null;
    var 元 = f.replace(/\r\n/g, '\n'), 出 = '', 前 = 0, 数 = 0;
    所.forEach(function (x) {
      if (!替え || !有.call(替え, x.表) || !有.call(替え[x.表], x.列)) return;
      出 += 元.slice(前, x.始) + String(替え[x.表][x.列]).replace(/\r\n/g, '\n').replace(/['\[\]#]/g, "'$&");
      前 = x.終; 数++;
    });
    return 数 ? 出 + 元.slice(前) : f;
  }
  /* ══ ★★TABLE-HEAD-B2-2：打った 見出しを 書き、列の 名と 式の 中の 表[列] も 替える★★（2026-12-22・紙 sadame_exally_tablehead_b2_2_v3）══
       Excel が 替えるのは 板の <f>・表の 計算の列と 集計の 式・名前の 定義 だけ。他の 所（入力規則・条件付き書式・グラフ 等）が 表[列] を 名指す 本は 断る。
       ★R0★ 部品 1つの 式を 歩く。調べと 書き手が 同じ 物を 見る。種＝'板'|'表'|'本'|'他'。見る(字, 替える物か) → 字（同じ＝触らない）・null＝分からない。
       戻り＝新しい 部品の 字・1つでも 分からなければ null */
  function 式を歩く(xml, 種, 見る) {
    var re = /<((?:[^\s<>\/:]+:)?)(f|formula|formula1|formula2|calculatedColumnFormula|totalsRowFormula|definedName)((?:\s(?:"[^"]*"|'[^']*'|[^>"'])*)?)>/g, m, 出 = '', 前 = 0;
    while ((m = re.exec(xml))) {
      if (m[3].slice(-1) === '/') continue;
      var 始 = re.lastIndex, 尾 = '</' + m[1] + m[2], 終 = xml.indexOf(尾, 始);
      if (終 < 0) return null;
      re.lastIndex = 終;
      var 生 = xml.slice(始, 終);
      if (!/\[|&#|_x/.test(生)) continue;
      var 字 = 属性を戻す(生.replace(/\r\n?/g, '\n'));
      if (字.indexOf('[') < 0) continue;
      /* CDATA・注釈・CR・読んで 書くと 変わる 字（_x0041_x0042_ 等）＝書き戻せない */
      if (生.indexOf('<') >= 0 || 字.indexOf('\r') >= 0 || 属性を戻す(escF(字)) !== 字) return null;
      var 新 = 見る(字, 種 === '板' ? !m[1] && m[2] === 'f' && !/\sxmlns/.test(m[3]) : 種 === '表' ? /^(?:calc|totals)/.test(m[2]) : 種 === '本' && m[2] === 'definedName');
      if (新 === null) return null;
      if (新 !== 字) { 出 += xml.slice(前, 始) + escF(新); 前 = 終; }
    }
    return 前 ? 出 + xml.slice(前) : xml;
  }
  /* ★R1★ 本の 調べ（いつも 元の バイトから）→ {可, 表たち: [{部品, 名, 列名たち, 可, 長さ: {名指す 列の 数: 一番 長い 式の 字数}}], 部品たち: [{名, 種, 中}]} */
  function 改名の調べ(book) {
    var zip = book.zip, 表たち = [], 部品たち = [], 無 = { 可: false, 表たち: [], 部品たち: [] };
    function だめ() { throw new Error('見出しの 名を 替えられない 本'); }
    function 読(名) {
      return zip.text(名).then(function (x) {
        if (/[\u0000\ufffd]/.test(x) || /^\ufeff?<\?xml[^>]*\sencoding=["'](?!utf-8["'])/i.test(x)) だめ();
        return x;
      });
    }
    return zip.text('[Content_Types].xml').then(function (ct) {
      if (!/spreadsheetml\.table\+xml/i.test(ct)) return 無;
      if (/slicerCache|model\+data|queryTable|tableSingleCells/i.test(ct)) return 無;
      var 型 = {}, 既 = {}, 在 = {}, 名たち = zip.names();
      名たち.forEach(function (n) { 在[n.toLowerCase()] = true; });
      (ct.match(/<(?:\w+:)?(?:Override|Default)\b[^>]*>/g) || []).forEach(function (t) {
        var y = (t.match(/\sContentType="([^"]*)"/) || [])[1], p = (t.match(/\sPartName="\/([^"]*)"/) || [])[1], e = (t.match(/\sExtension="([^"]*)"/) || [])[1];
        var k = /spreadsheetml\.table\+xml$/i.test(y) ? '表' : /spreadsheetml\.worksheet\+xml$/i.test(y) ? '板' : '他';
        if (y === undefined || (p === undefined) === (e === undefined) || (k !== '他' && p !== undefined && !在[p.toLowerCase()])) だめ();
        if (p !== undefined) 型[p.toLowerCase()] = k; else 既[e.toLowerCase()] = k;
      });
      名たち.forEach(function (n) {
        var 小 = n.toLowerCase(), k = n === 'xl/workbook.xml' ? '本' : 型[小] || 既[小.slice(小.lastIndexOf('.') + 1)] || '他';
        if (k !== '他' || /^xl\/.*\.xml$/.test(小)) 部品たち.push({ 名: n, 種: k, 中: k === '表' ? 表たち.push({ 部品: n }) - 1 : -1 });
      });
      var 名簿 = {}, 順 = Promise.resolve();
      function 載せる(名) { 名 = 属性を戻す(名).toLowerCase(); if (名簿['=' + 名]) だめ(); 名簿['=' + 名] = true; }
      表たち.forEach(function (t) {
        順 = 順.then(function () { return 読(t.部品); }).then(function (x) {
          var b = 表を読む(x), 頭 = (x.match(/<(?:\w+:)?table\b(?:"[^"]*"|[^>"])*>/) || [])[0] || '', 名 = (頭.match(/\sdisplayName="([^"]+)"/) || [])[1], 見た = {};
          if (!b || !b.列 || !名) だめ();
          載せる(名);
          t.名 = 属性を戻す(名); t.長さ = {};
          t.列名たち = b.列.map(function (c) { return c.名; });
          t.可 = !/\stableType=/.test(頭) && !/\squeryTableFieldId=|<(?:\w+:)?xmlColumnPr\b/.test(x) && t.列名たち.every(function (c) {
            var g = 列名の鍵(c.trim());
            if (g === null || 見た['=' + g]) return false;
            return (見た['=' + g] = true);
          });
        });
      });
      部品たち.forEach(function (p) {
        順 = 順.then(function () { return 読(p.名); }).then(function (x) {
          var 定 = {};
          if (p.種 === '本') (x.match(/<(?:\w+:)?definedName\b(?:"[^"]*"|[^>"])*>/g) || []).forEach(function (g) {
            var n = (g.match(/\sname="([^"]+)"/) || [])[1];
            if (!n) だめ();
            if (!定['=' + n]) { 定['=' + n] = true; if (名簿['=' + 属性を戻す(n).toLowerCase()]) だめ(); }   /* 板ごとの 同じ 名は 在ってよい・表と 同じ 名は だめ */
          });
          var 出 = 式を歩く(x, p.種, function (字, 替える) {
            var 所 = 式の表の列(字, 表たち, 替える ? p.中 : -1), 済 = {};
            if (!所 || (!替える && 所.length)) return null;
            所.forEach(function (w) {
              if (済[w.表]) return;
              済[w.表] = true;
              var 長 = 表たち[w.表].長さ;
              長[所.length] = Math.max(長[所.length] || 0, 字.length);
            });
            return 字;
          });
          if (出 === null) だめ();
        });
      });
      return 順.then(function () { return { 可: true, 表たち: 表たち, 部品たち: 部品たち }; });
    }).catch(function () { return 無; });
  }
  /* ★R2★ この 見出しを この 字に してよいか。判定（見出したち＝画面の 今の 字）と 書き手（＝書いた 後の 名）が 同じ 物を 使う。
       510＝255字の 名を ' で 逃がした 長さ（1つの 式が 8192字を 超えない） */
  function 見出しを替えられるか(調, 部品, i, 字, 見出したち) {
    var t = 調 && 調.可 ? 調.表たち.filter(function (x) { return x.部品 === 部品; })[0] : null;
    if (!t || !t.可 || !見出したち || 見出したち.length !== t.列名たち.length || !新しい列名にできるか(字) || !札にできるか(字)) return false;
    var 鍵 = 列名の鍵(字), 小 = 字.toLowerCase();
    return t.列名たち.every(function (名, j) {
      if (j === i) return true;
      var 他 = String(見出したち[j]).trim(), 他鍵 = 列名の鍵(他);
      return 列名の鍵(名.trim()) !== 鍵 && (他鍵 === null ? 他.toLowerCase() !== 小 : 他鍵 !== 鍵);
    }) && Object.keys(t.長さ).every(function (n) { return t.長さ[n] + n * 510 <= 8192; });
  }
  /* ★R3★ 書き手＝もう一度 調べて から、全部の 表の 名と 式を 1回で 替える。1つでも だめなら 投げる */
  function 見出しを替える(book) {
    function だめ() { throw new Error('表を 書けません'); }
    return 改名の調べ(book).then(function (調) {
      var 替え = {}, 順 = Promise.resolve();
      Object.keys(book.改名).forEach(function (部) {
        var 組 = book.改名[部], n = 調.表たち.map(function (t) { return t.部品; }).indexOf(部);
        if (n < 0) だめ();
        var 後 = 調.表たち[n].列名たち.slice();
        替え[n] = {};
        Object.keys(組).forEach(function (i) { 後[i] = 替え[n][i] = 組[i].字; });
        Object.keys(組).forEach(function (i) {
          if (!見出しを替えられるか(調, 部, +i, 組[i].字, 後) || 式が残るか(book.dirty[組[i].板] || '', 組[i].addr)) だめ();
        });
      });
      調.部品たち.forEach(function (p) {
        if (p.種 === '他') return;
        順 = 順.then(function () { return p.種 === '本' ? book.workbookXml : book.dirty[p.名] || book.zip.text(p.名); }).then(function (元) {
          var 新 = 式を歩く(元, p.種, function (字, 替える) { return 替える ? 式を替える(字, 調.表たち, p.中, 替え) : 字; });
          if (新 === null) だめ();
          if (替え[p.中]) {
            var n = -1;
            新 = 新.replace(/<(?:\w+:)?tableColumn\b(?:"[^"]*"|[^>"])*>/g, function (g) {
              n++;
              return 替え[p.中][n] === undefined ? g : g.replace(/\sname="[^"]*"/, function () { return ' name="' + 札の字(替え[p.中][n]) + '"'; });
            });
          }
          if (新 === 元) return;
          if (p.種 === '本') book.workbookXml = 新; else book.dirty[p.名] = 新;
        });
      });
      return 順;
    }).then(function () { book.改名 = null; });
  }
  var 何でも開く集計 = { sum: 1, average: 1, count: 1, countNums: 1, max: 1, min: 1, stdDev: 1, 'var': 1 };
  /* ★TABLE-HEAD-A R1★ この マスに この 箱（{種:'消す'|'字'|'他', 字}）を 書くと Excel が 開けないか（COM 12-22 result1-4）。式のまま＝ファイルの 式が 今も 式 */
  function 表の箱で開けないか(表, r, c, 箱, 改名できる) {
    if (c < 表.c1 || c > 表.c2) return false;
    var 見出し = 表.見出し行 === r, 集計 = 表.集計行 === r;
    if (!見出し && !集計) return false;
    var 列 = 表.列 && 表.列[c - 表.c1];
    if (!列) return true;
    if (見出し) return !(箱.種 === '字' && 箱.字.toLowerCase() === 列.名.toLowerCase()) && !(箱.種 === '字' && !!改名できる && 改名できる(表));   /* ★TABLE-HEAD-B2-2★ */
    if (箱.式のまま) return false;
    /* ★TABLE-HEAD-B1 R0★ 打った 字・消す は 書き手が 札も 直す＝開ける（知らない 関数の 字は 今日の まま） */
    if (箱.定数 === true && (!列.関数 || 列.関数 === 'none' || 列.関数 === 'custom') && (箱.種 === '消す' || (箱.種 === '字' && 札にできるか(箱.字)))) return false;
    if (列.関数 && 列.関数 !== 'none') return !Object.prototype.hasOwnProperty.call(何でも開く集計, 列.関数);
    if (箱.種 === '消す') return false;
    return !(箱.種 === '字' && (列.札 === null || 箱.字 === 列.札));
  }
  /* ★c0i-2 R3★ 板の 表（ListObject）の 見出しと 集計の 行＝ここに 空や 誤りの 答えの 式を 置くと Excel が 開けない（COM 12-22）。
       戻り＝{ 帯: function(p{r,c})／読めない 時は null（呼ぶ 側が 板 全部を 守る）, 表たち: 読めた 表, 不明: 読めない 表が 在るか } */
  function 表の行の守り(book, sh, xml) {
    var 札 = xml.match(/<(?:\w+:)?tablePart\b[^>]*>/g) || [], 数 = 札.length;
    if (!数) return Promise.resolve({ 帯: function () { return false; }, 表たち: [], 不明: false });
    var 読めない = function () { return { 帯: null, 表たち: [], 不明: true }; };
    var 切 = sh.part.lastIndexOf('/'), 夾 = sh.part.slice(0, 切), rels = 夾 + '/_rels' + sh.part.slice(切) + '.rels';
    if (!book.zip.has(rels)) return Promise.resolve(読めない());
    return book.zip.text(rels).then(function (rx0) {
      var 道 = {};
      (rx0.match(/<(?:\w+:)?Relationship\b[^>]*>/g) || []).forEach(function (t) {
        if (!/\bType="[^"]*\/table"/.test(t)) return;
        var g = (t.match(/\bTarget="([^"]*)"/) || [])[1] || '', id = (t.match(/\bId="([^"]*)"/) || [])[1] || '';
        var 段 = g.charAt(0) === '/' ? [] : 夾.split('/');
        g.split('/').forEach(function (x) { if (x === '..') 段.pop(); else if (x && x !== '.') 段.push(x); });
        道[id] = 段.join('/');
      });
      /* ★1つずつ★＝読めない 表が 1つ 在っても 読めた 表は 見る */
      return Promise.all(札.map(function (t) {
        var p = 道[(t.match(/:id="([^"]*)"/) || [])[1] || ''];
        if (!p || !book.zip.has(p)) return null;
        return book.zip.text(p).then(表を読む).then(function (b) { if (b) b.部品 = p; return b; }).catch(function () { return null; });
      })).then(function (全) {
        var 帯 = [], 表たち = [], 不明 = false, 全部守る = Object.keys(道).length !== 数;
        全.forEach(function (b) {
          if (!b || isNaN(b.h) || isNaN(b.t)) { 不明 = true; 全部守る = true; return; }
          if (b.h) 帯.push({ r1: b.r1, r2: b.r1 + b.h - 1, c1: b.c1, c2: b.c2 });
          if (b.t) 帯.push({ r1: b.r2 - b.t + 1, r2: b.r2, c1: b.c1, c2: b.c2 });
          if (b.h > 1 || b.t > 1) { 不明 = true; return; }
          表たち.push({ 部品: b.部品, r1: b.r1, r2: b.r2, c1: b.c1, c2: b.c2, 列: b.列, 見出し行: b.h ? b.r1 : -1, 集計行: b.t ? b.r2 : -1 });
        });
        return { 表たち: 表たち, 不明: 不明,
          帯: 全部守る ? null : function (p) { return 帯.some(function (b) { return p.r - 1 >= b.r1 && p.r - 1 <= b.r2 && p.c - 1 >= b.c1 && p.c - 1 <= b.c2; }); } };
      });
    }).catch(読めない);
  }
  function c0iの守り(book) {
    var 表 = {}, chain = Promise.resolve();
    book.sheets.forEach(function (sh) {
      chain = chain.then(function () { return book.zip.text(sh.part); }).then(function (xml) {
        var 範 = 守りの範囲(xml), 個 = {}, re = /<c\b([^>]*?)(\/>|>([\s\S]*?)<\/c>)/g, m, 在 = [], 読めない = {};
        while ((m = re.exec(xml))) {
          /* ★c0i-2 R3★ 中に 別の マスが 入る 形＝外も 中も 置けない（setCell が 止める 形） */
          if (m[3] && /<c[\s\/>]/.test(m[3])) (m[0].match(/<c\b[^>]*?\br="[^"]*"/g) || []).forEach(function (x) { 読めない[x.slice(x.lastIndexOf('r="') + 3, -1).toUpperCase()] = true; });
          var r = (m[1].match(/\br="([^"]*)"/) || [])[1];
          if (!r) continue;
          在.push(r);
          if (/\s(?:cm|vm)="/.test(m[1]) || (m[3] && /<f[\s>\/]/.test(m[3]))) 個[r.toUpperCase()] = true;
        }
        /* 在る 番地は 1本の 字で 持つ（大きい 本で 物を 何十万も 作らない） */
        var 在字 = ',' + 在.join(',') + ',', 在大 = null, 足せる = 足せる形か(xml);
        return 表の行の守り(book, sh, xml).then(function (守) {
          var 帯 = 守.帯;
          var 見 = function (addr) {
            if (!帯) return true;
            var p = 番地(addr);
            return !!個[String(addr).toUpperCase()] || 範(addr) || !p || 帯(p);
          };
          /* ★c0i-2 R3★ この マスに 書いて 保存が 止まらないか（打った＝客が 打った 箱が そのまま 在る） */
          見.置けるか = function (addr, 打った) {
            var a = String(addr);
            if (読めない[a.toUpperCase()]) return false;
            if (在字.indexOf(',' + a + ',') >= 0) return true;
            if (在大 === null) 在大 = 在字.toUpperCase();
            return 在大.indexOf(',' + a.toUpperCase() + ',') < 0 && 足せる && !!打った;
          };
          /* ★TABLE-HEAD-A R1★ */
          見.表たち = 守.表たち;
          見.表不明 = 守.不明;
          見.表で書けないか = function (addr, 箱) {
            var p = 番地(addr);
            /* ★TABLE-HEAD-B2-2 R2★ 見.改名＝改名の調べ の 答え（book-open が 後から 付ける・無ければ 見出しは 今日の まま 断る）。式・cm・vm・配列の 中の マス、読めない 表が 同じ 板に 在る 時は だめ */
            var 改名できる = function (b) {
              return !守.不明 && 箱.定数 === true && !個[String(addr).toUpperCase()] && !範(addr) && 見出しを替えられるか(見.改名, b.部品, p.c - 1 - b.c1, 箱.字, 箱.見出したち);
            };
            return !!p && 守.表たち.some(function (b) { return 表の箱で開けないか(b, p.r - 1, p.c - 1, 箱, 改名できる); });
          };
          表[sh.name] = 見;
        });
      });
    });
    return chain.then(function () { return 表; });
  }

  return { open: open, setValues: setValues, save: save, sheetOf: sheetOf, kindOf: kindOf, 書式を読む: 書式を読む,
    板を足す: 板を足す, 板のxml: 板のxml, 札を書く: 札を書く,
    列名の鍵: 列名の鍵, 新しい列名にできるか: 新しい列名にできるか, 式の表の列: 式の表の列, 式を替える: 式を替える,   /* TABLE-HEAD-B2-1 */
    改名の調べ: 改名の調べ, 式を歩く: 式を歩く,   /* TABLE-HEAD-B2-2 */
    c0iの守り: c0iの守り, escF: escF, 名を合わせる: 名を合わせる,
    c0i: 2 };   /* ★c0i D・2＝誤りの 答えも 式で 書ける（c0i-2）★ 書き手の 能力の 旗（book-open の 印が 見る・無ければ 式を 送らない） */
});
