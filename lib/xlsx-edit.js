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
 *   ・書式(s属性)は触らない。無いセルは★作らずに断る★（壊すより断る）
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./zip-surgeon.js'));
  else root.XlsxEdit = factory(root.ZipSurgeon);
})(typeof self !== 'undefined' ? self : this, function (ZipSurgeon) {
  'use strict';

  function esc(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }
  /* 属性の中に出てくる特殊文字を正規表現用に逃がす */
  function rx(s) { return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }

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
        var t = book.relsXml.match(new RegExp('<Relationship[^>]*Id="' + rx(rid) + '"[^>]*Target="([^"]+)"'));
        if (!t) continue;
        var target = t[1].replace(/^\//, '').replace(/^xl\//, '');
        book.sheets.push({ name: name, rid: rid, part: 'xl/' + target });
      }
      if (!book.sheets.length) throw new Error('シートが1枚も読み取れません（この形は まだ直せません）');
      return book;
    });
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
    /* ★★式を 外す★★（2026-12-19 c0j-b §4）＝式の 上に 打った 値。<f> と cm・vm を 捨て 値だけ 書く。calcChain は save() で 外す */
    if (spec.式を外す) {
      if (hasF) book.式を消した = true;
      fPart = '';
      keep = keep.replace(/\s+(?:cm|vm)="[^"]*"/g, '');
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

  /** シート1枚ぶんの書き換えを予約する。cells = { 'A1': {v,t}, ... } */
  function setValues(book, sheetName, cells) {
    var sh = sheetOf(book, sheetName);
    return ensureSst(book).then(function () {
      return book.dirty[sh.part] ? Promise.resolve(book.dirty[sh.part]) : book.zip.text(sh.part);
    }).then(function (xml) {
      var 守る = 守りの範囲(xml);
      if (!book.書けなかった) book.書けなかった = [];
      if (typeof book.書いた数 !== 'number') book.書いた数 = 0;
      Object.keys(cells).forEach(function (addr) {
        /* ★式の 答え（.答え）は 守りの 中でも 書く★（2026-12-19 c0j-a 本番前 止め1）
             setCell は <f>（共有・配列の 印）を 残して <v> だけ 替える＝式は 壊れない。
             前は 守りで 飛ばし、計算し直さない 読み手（プレビュー 等）で 共有の 元・配列・溢れ先 の 答えが 古い まま 出た */
        var 答えだけ = !!(cells[addr] && cells[addr].答え && !cells[addr].消す);
        if (!答えだけ && 守る(addr)) {
          /* ★客が 打った・消した 物だけ 数えて 帯で 言う★ */
          book.書けなかった.push({ sheet: sheetName, addr: addr, 何: cells[addr] && cells[addr].消す ? '消す' : '値' });
          return;
        }
        try { xml = setCell(xml, addr, cells[addr], book); }
        catch (e) { if (e && e.読めない形) throw new Error('シート「' + sheetName + '」の ' + e.message); throw e; }
      });
      book.dirty[sh.part] = xml;
      return book;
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
  function 板のxml(cells) {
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
        if (v === null || v === '') { 出 += '<c r="' + c.番地 + '"/>'; return; }
        if (t === 'e') {
          出 += '<c r="' + c.番地 + '" t="e"><v>' + esc(String(v)) + '</v></c>';   /* ★誤りの 定数★（b1-hozon） */
        } else if (t === 's' || typeof v === 'string') {
          出 += '<c r="' + c.番地 + '" t="inlineStr"><is><t xml:space="preserve">'
            + esc(String(v)) + '</t></is></c>';
        } else if (!isFinite(Number(v))) {
          出 += '<c r="' + c.番地 + '" t="e"><v>#NUM!</v></c>';   /* ★最後の 守り（c0a-xlsx）＝<v>Infinity</v> は 開けない★ */
        } else {
          出 += '<c r="' + c.番地 + '"><v>' + v + '</v></c>';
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
    for (var i = 0; i < book.sheets.length; i++) {
      if (book.sheets[i].name === name) throw new Error('もう在る板です: ' + name);
    }
    var zip = book.zip;
    var 番 = 空き番号(zip, 'xl/worksheets/sheet', '.xml');
    var 部品 = 'xl/worksheets/sheet' + 番 + '.xml';
    var rId = 空きrId(book.relsXml);
    var sheetId = 空きsheetId(book.workbookXml);

    /* ①板の 中身 */
    zip.addText(部品, 板のxml(cells));

    /* ②`<sheets>` に 1行 */
    if (book.workbookXml.indexOf('</sheets>') < 0) {
      throw new Error('workbook.xml に <sheets> がありません');
    }
    book.workbookXml = book.workbookXml.replace('</sheets>',
      '<sheet name="' + esc(name) + '" sheetId="' + sheetId + '" r:id="' + rId + '"/></sheets>');

    /* ③rels に 1行 */
    book.relsXml = book.relsXml.replace('</Relationships>',
      '<Relationship Id="' + rId + '"'
      + ' Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"'
      + ' Target="worksheets/sheet' + 番 + '.xml"/></Relationships>');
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
  function save(book) {
    var zip = book.zip;
    Object.keys(book.dirty).forEach(function (part) { zip.replaceText(part, book.dirty[part]); });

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
        if (book.addedTypes && book.addedTypes.length) ct = ct.replace('</Types>', book.addedTypes.join('') + '</Types>');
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

  return { open: open, setValues: setValues, save: save, sheetOf: sheetOf, kindOf: kindOf,
    板を足す: 板を足す, 板のxml: 板のxml };
});
