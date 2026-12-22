/* book-open.js — ★受け取ったブックを開く／直して返す★（book.html から使う）
 *
 * ★設計の芯（2026-08-08〜09 の実測で決めた）★
 *   受け取ったファイルを直す → ★元のzipのバイト列を持ったまま、値だけ書き換えて閉じ直す★
 *   ゼロから表を作る        → 今までどおり gridToBook → writeBook（元々書式が無いので問題ない）
 *   ★どちらの道のファイルかを、ファイル単位で覚える★
 *   ★受け取ったファイルが writeBook に入ると判子が消える。分岐はここだけ。★
 *
 * ★読む＝見るだけ★
 *   画面に出すための読み取りは SheetJS で行う（.xlsx/.xlsm/.xlsb/.xls すべて読める）。
 *   ★保存はその結果を使わない★。保存は「元のバイト列」に対して行う。
 */
(function (root) {
  'use strict';

  /* 今 開いているファイル。null なら「ゼロから作った表」＝今までの保存の道 */
  var opened = null;

  function u8(ab) { return ab instanceof Uint8Array ? ab : new Uint8Array(ab); }

  /** ★拡張子を信じない。中身で見分ける★（客が拡張子を変えていても間違えない） */
  function detectKind(bytes, name) {
    var b = bytes;
    if (b.length > 8 && b[0] === 0xD0 && b[1] === 0xCF && b[2] === 0x11 && b[3] === 0xE0) return 'xls';
    if (!(b[0] === 0x50 && b[1] === 0x4B)) return 'unknown';    // zip(PK) でない
    // zip の中身は開いてから見る。ここでは名前で仮置きして、開いた後に上書きする
    return /\.xlsb$/i.test(name || '') ? 'xlsb' : (/\.xlsm$/i.test(name || '') ? 'xlsm' : 'xlsx');
  }

  var MSG_XLS = 'この形式（.xls）は まだ直せません。今は開いて見るだけです。';
  /* ★VBAが入っていた時に 客へ出す言葉（★どうなるかを 先に言う★）★ */
  var MSG_VBA = 'このファイルには マクロ（VBA）が入っています。'
    + 'マクロは そのまま残しますが、ここでは 動きません。'
    + '毎月の繰り返しは、このあと「手順を覚えさせる」で 代わりに出来ます。';

  /** ファイルを開く。★元のバイト列をそのまま持つ★ */
  function openFile(file) {
    return file.arrayBuffer().then(function (ab) {
      var bytes = u8(ab);
      var kind = detectKind(bytes, file.name);
      if (kind === 'unknown') throw new Error('Excelのファイルとして読めませんでした');

      // 中身で確定させる（zip の時だけ）
      /* ★VBA入り(.xlsm)の扱い＝決めた（2026-08-25 司さん方針・指示役の指示）★
         ①★開ける★（読むだけ ではない。直して書き出せる）
         ②★VBAには 触らない。そのまま残す★（実測：書き出しても xl/vbaProject.bin は1バイトも変わらない）
         ③★VBAは 動かさない★（うちはブラウザ。Windows＋マクロ有効化が要る物は 勧めない）
         ④★VBAが要る仕事は うちの側（レシピ）で済ませる★＝画面でも そう言う */
      var hasVba = false;
      var _zip = null;
      if (kind !== 'xls' && root.ZipSurgeon) {
        try {
          var z = root.ZipSurgeon.read(bytes);
          _zip = z;
          if (z.has('xl/workbook.bin')) kind = 'xlsb';
          else if (z.has('xl/vbaProject.bin')) { kind = 'xlsm'; hasVba = true; }
          else if (z.has('xl/workbook.xml')) kind = 'xlsx';
        } catch (e) { /* 読めなければ名前のままにする */ }
      }

      // ★表示用の読み取り（見るだけ）★
      /* ★★`cellStyles: true` が 無いと 列の 幅が 1つも 来ません★★（2026-09-11 実測）
           SheetJS は これが 無いと `ws['!cols']` を ★作りません★
           ⇒ 幅を 読む 所は 前から 書いて 在ったのに ★材料が ずっと 空★でした
           ⇒★実Excel より 列が 広く、`####` に ならず、桁が 多く 出て いた★
             （実測 … Excel「1.001193」／うち「1.001193321」）
         ★重く ならないか 先に 測りました★（司さんの 実物 代行計算表2026.xlsb・15枚）
           今のまま … 309ms / 236ms ／ 山 21MB ／★幅が 来た板 0/15★
           足した後 … 276ms / 263ms ／ 山 26MB ／★幅が 来た板 15/15★
           ⇒★遅く なりません★（山は +5MB） */
      /* ══ ★★字体は ★借り物より 先に★ 読みます★★（2026-09-11）══════════════
         ★後から 読もうとしたら ファイルが 開かなく なりました★（120秒 待っても 開かない）
         ⇒ 切り分けた … ★袋から 1本 取り出す 所★で 返って 来ない
         ⇒★画面の 中で 直に 試すと 速い★（袋 1ms／styles 1ms／字体 3ms・3,432マス）
         ⇒★違いは 順番★＝借り物の `XLSX.read` の 後だと 元の バイト列が 使えなく なる
         ⇒★だから 先に 読みます★（板の 名前も `workbook.bin` から 自分で 取るので
           借り物を 待つ 必要が 在りません）
         ★時間切れ 5秒★＝★ファイルが 開く 事の 方が ずっと 大事★ */
      var 字体待ち = Promise.resolve(null);
      if (kind === 'xlsb' && _zip && root.XlsbEdit && root.XlsbJitai) {
        try {
          var 遅い = new Promise(function (ok) { setTimeout(function () { ok(null); }, 5000); });
          字体待ち = Promise.race([字体を読む(_zip), 遅い]).catch(function () { return null; });
        } catch (e) { 字体待ち = Promise.resolve(null); }
      }
      return 字体待ち.then(function (読んだ物) {
      /* ★★2つ 受け取ります★★（2026-09-25 から 「ゼロを 隠すか」も 一緒に 来ます） */
      var 字体表 = (読んだ物 && 読んだ物.字体) ? 読んだ物.字体 : null;
      var ゼロ表 = (読んだ物 && 読んだ物.ゼロ) ? 読んだ物.ゼロ : null;
      /* ★板の 既定の 行の 高さ（pt・custom の 板だけ）★（2026-11-07）＝.xlsx は 下の 飾りの 前で 同じ 外の 変数へ */
      var 既定行高表 = (読んだ物 && 読んだ物.既定行高) ? 読んだ物.既定行高 : null;
      /* ★書いて いない 行を 隠す 板（zeroHeight）の 在る 行たち★（2026-11-08）＝{ 板の名: [行番号(0から)…] }
           .xlsx は 下の 飾りの 前で 同じ 外の 変数へ（既定行高表 と 同じ 罠＝var を 書かない） */
      var 書いていない表 = (読んだ物 && 読んだ物.書いていない) ? 読んだ物.書いていない : null;
      var 全部計算の印 = (読んだ物 && 読んだ物.全部計算 !== undefined) ? 読んだ物.全部計算 : null;
      var wb = root.XLSX.read(bytes, { type: 'array', cellFormula: true, cellNF: true, sheetStubs: false, cellStyles: true });
      /* ★★.xlsb の 行の 高さを 足す★★（2026-11-07）
           借り物は 手で 決めた 行しか 高さを くれない＝Excel が 字に 合わせて 決めた 高さを 落とす
           ⇒ 自分で 読んだ 高さ（字体を読む の 行高）を `!rows` に 入れる
           ★借り物が 数を くれた 行は そのまま★／★隠す 印は 触らない★／`!rows` を 読むのは sheetToGrid だけ */
      var 行高表 = (読んだ物 && 読んだ物.行高) ? 読んだ物.行高 : null;
      if (行高表) Object.keys(行高表).forEach(function (名) {
        var ws0 = wb.Sheets[名];
        if (!ws0) return;
        var rs = ws0['!rows'] || (ws0['!rows'] = []);
        Object.keys(行高表[名]).forEach(function (k) {
          var i = Number(k);
          if (!rs[i]) rs[i] = {};
          if (typeof rs[i].hpt !== 'number') rs[i].hpt = 行高表[名][k];
        });
      });

      /* ★表の名前での参照（Table[列名]）を、実際のA1範囲に直す★（2026-08-18）
         読み込みライブラリは .xlsb で ★表の名前も列名も捨てる★。
           実Excelの真値 =INDEX(R8.1[見本一四], MATCH(B4, R8.1[日付], 0))
           受け取る式     =INDEX(Table1[#Data],  MATCH(B4, Table1[#Data], 0))
         ＝INDEX と MATCH が同じ範囲を指す壊れた式になり、司さんの実物では
         ★式 15,126本のうち 11,669本が 1本残らず #ERROR★ になっていた。
         計算する側をいくら直しても、届く前に消えているので直らない。
         ★合わないセルは直さない（元のまま＝#ERROR のまま）★＝壊すより断る。 */
      var trFixes = {};
      var trStats = null;
      /* ★断った 式のうち 客に 説明できる 物★（2026-09-04）＝★直さない・言うだけ★ */
      var tr断り = [];
      var pre = Promise.resolve();
      if (kind !== 'xls' && root.TableRefs && root.ZipSurgeon) {
        pre = root.TableRefs.resolve(bytes, kind, wb, root.ZipSurgeon).then(function (r) {
          if (r && r.ok) { trFixes = r.fixes || {}; trStats = r.stats || null; tr断り = r.断り || []; }
          else if (r && root.console) root.console.warn('[Exally] 表の参照を直せませんでした: ' + r.why);
        }).catch(function (e) {
          if (root.console) root.console.warn('[Exally] 表の参照を直せませんでした', e);
        });
      }
      /* ★マクロ(VBA)は 開いた時に 読んでおく★（★読むだけ・動かさない★・AIは0回）
         ★読めなくても 画面は そのまま動く★＝読めない時は「未測定」と言う（0本と言わない） */
      /* ★★マスの 飾り（太字・字の色・塗り・罫線）を ★自前で★ 読む★★（2026-09-21）
           ★★なぜ 要るか★★
             実Excel が 作った 飾り付きの ファイルを お客さんの 道で 開いて 数えたら
             ★届いた 7 / 13★ でした（`golden-kazari-gamen-made-2026-09-21.tsv`）。
             ★太字・字の色・罫線2つ・塗り★ が 画面に 出て いませんでした。
           ★★なぜ 借り物では 駄目か★★（2026-09-21 実測）
             `cellStyles: true` を 付けても
               ・`c.s` は ★塗りだけ★
               ・`wb.Styles.Borders` は ★10個 とも `{}`★（★罫線が 空★）
               ・マスが どの `cellXf` を 指すかの ★番号を 捨てます★
           ★★板の 名前から 部品名を 出す 所は 在る 物を 使います★★
             `XlsxEdit.open()` が `xl/workbook.xml` と rels を 読んで
             `{ name, part }` を 作って います＝★新しく 書きません★
           ★★読めなくても 画面は そのまま 動きます★★
             ＝飾りが 付かないだけ（★前と 同じ★）。★開かなく なる 方が ずっと 悪い★
           ★★.xlsb は まだ です★★＝★包みの 中が 別物★（未対応と 書いて おきます） */
      var 飾り表 = null;
      var 図形表 = null;
      var 図形の並び = null;   /* ★名前で 引けなかった 時だけ 使います★ */
      var 図形の当て方 = '';    /* ★どちらで 読んだかを 残します★ */
      if ((kind === 'xlsx' || kind === 'xlsm') && root.XlsxKazari && root.XlsxEdit) {
        pre = pre.then(function () {
          return root.XlsxEdit.open(bytes).then(function (book) {
            名を合わせる(book, wb.SheetNames, 板のid(wb));   /* ★SHEETNAME R2★ 下の 表の 鍵を SheetJS の 名に（:501 が nm で 引く） */
            /* ★★テーマの 色は `xl/theme/theme1.xml` に 在ります★★（2026-09-21）
                 ＝`.xlsx` の `styles.xml` は ★番号しか 書いて いません★（`<color theme="4"/>`）
                 ＝`.xlsb` は 番号と 実際の 色の 両方を 持ちます（形が 違う）
               ★無くても 動きます★＝テーマの 色が 付かないだけ（前と 同じ） */
            var テーマの字 = '';
            /* ★★外の `ゼロ表` に 入れます★★（2026-09-25 ここで 1回 踏みました）
                 はじめ ここで `var ゼロ表 = {}` と 書いたら
                 ⇒★この 関数の 中だけの 別物★ に なり、
                   `finish(..., ゼロ表)` に 渡るのは ★`.xlsb` の 方の 変数★ でした。
                 ⇒★落ちません／印が いつも false に なるだけ★＝★一番 見つけにくい 形★。
                 ⇒★絵の 点で 数える 試験が 捕まえました★（板の 印 2枚とも false） */
            ゼロ表 = ゼロ表 || {};   /* ★板の 名前 → ゼロを 隠すか★ */
            既定行高表 = 既定行高表 || {};   /* ★同じ 罠＝外の 変数に 入れる（var を 書かない）★ */
            書いていない表 = 書いていない表 || {};   /* ★同じ 罠★ */
            /* ★★`.xlsx` の 「開いたら 全部 計算しろ」★★（2026-09-25）
                 `xl/workbook.xml` の `<calcPr `fullCalcOnLoad="1"` />`
                 ★札が 無い＝立って いない★（Excel は 立って いる 時だけ 書きます） */
            var 先0 = book.zip.has('xl/workbook.xml')
              ? book.zip.text('xl/workbook.xml').then(function (wx) {
                  var m0 = /<calcPr[\s/>][^>]*>/.exec(wx);
                  if (m0) 全部計算の印 = /fullCalcOnLoad\s*=\s*"(1|true)"/.test(m0[0]);
                  else 全部計算の印 = false;
                }).catch(function () { /* ★読めない 時は 触らない★ */ })
              : Promise.resolve();
            var 先 = 先0.then(function () { return book.zip.has('xl/theme/theme1.xml')
              ? book.zip.text('xl/theme/theme1.xml').then(function (x) { テーマの字 = x; })
                  .catch(function () { テーマの字 = ''; })
              : Promise.resolve(); });
            return 先.then(function () {
            return book.zip.text('xl/styles.xml').then(function (型の字) {
              var 表 = {}, 鎖 = Promise.resolve();   /* ゼロ表 は 上で 作って います */
              book.sheets.forEach(function (板) {
                鎖 = 鎖.then(function () {
                  return book.zip.text(板.part).then(function (xml) {
                    /* ★★ゼロの 印を 先に 読みます★★（2026-09-25 ここで 1回 踏みました）
                         はじめ 飾りの 後ろに 置いたら ★1度も 動きませんでした★。
                         ⇒`飾りを読む` が 断ると 下の `.catch` が 飲み込み、
                           ★その後ろの 行に 来ません★。
                         ⇒★落ちません／印が いつも false に なるだけ★＝★一番 見つけにくい 形★。
                         ⇒★軽くて 断らない 方を 先に 置きます★ */
                    /* ★★ゼロを 隠す 板か★★（2026-09-25）
                         `.xlsx` は 字で 書いて あります ... `<sheetView `showZeros="0"` ほか>`
                         ★Excel は 「出す」時は この 札を 書きません★
                         ⇒★札が 在って 0/false の 時だけ 隠す★
                         ⇒★札が 無い＝出す★（★分からない では ない★） */
                    /* ★★`<sheetViews>` と `<sheetView>` は 別物★★（2026-09-25 ここで 1回 踏みました）
                         はじめ `xml.indexOf('<sheetView')` で 探したら
                         ⇒★先に 在る `<sheetViews>`（複数形の 箱）に 当たりました★
                         ⇒札を 探す 所が ``<sheetViews>`` だけに なり ★いつも 「出す」★。
                         ⇒★落ちません／印が いつも false に なるだけ★＝★一番 見つけにくい 形★。
                       ⇒★名の 後ろが 空白か `/` か `>` の 物だけを 拾います★ */
                    var m0 = /<sheetView[\s/>][^>]*>/.exec(xml);
                    if (m0) {
                      var m = /showZeros\s*=\s*"([^"]*)"/.exec(m0[0]);
                      ゼロ表[板.name] = !!(m && (m[1] === '0' || m[1] === 'false'));
                    }
                    /* ★★板の 既定の 行の 高さ★★（2026-11-07）
                         Excel で 全部の 行の 高さを 変えると `<sheetFormatPr defaultRowHeight="30" customHeight="1">`
                         ＝書いて いない 行も その 高さ（借り物は この 札を 読まない）
                         ★custom が 立つ 時だけ★（無い 時の defaultRowHeight は 字から 出る 数・在る 行にしか 効かない＝別件）
                         ★札の 中だけで 探す★＝`<row>` にも customHeight が 在る */
                    var f0 = /<sheetFormatPr[\s/>][^>]*>/.exec(xml);
                    if (f0) {
                      var fc = /\scustomHeight\s*=\s*"([^"]*)"/.exec(f0[0]);
                      var fh = /\sdefaultRowHeight\s*=\s*"([^"]*)"/.exec(f0[0]);
                      var fpt = fh ? parseFloat(fh[1]) : NaN;
                      if (fc && (fc[1] === '1' || fc[1] === 'true') && fpt > 0) 既定行高表[板.name] = fpt;
                      /* ★★書いて いない 行を 隠す（zeroHeight）★★（2026-11-08）
                           実Excel 16.0 で 測った（c_zero・g_zero_gap）＝`zeroHeight="1"` の 板は
                           ★書いて いない 行が 間も 下も 高さ 0・隠れる★（借り物は この 札を 読まない＝全部 見えて いた）
                           ⇒在る 行＝`<row>` の 札（r が 無ければ 前の 行+1＝決まりの 通り・頭の 付いた 札も） */
                      var fz = /\szeroHeight\s*=\s*"([^"]*)"/.exec(f0[0]);
                      if (fz && (fz[1] === '1' || fz[1] === 'true')) {
                        var 在る = [], 前 = -1, rre = /<(?:\w+:)?row\b([^>]*)>/g, rm;
                        while ((rm = rre.exec(xml))) {
                          var rn = /\sr\s*=\s*"(\d+)"/.exec(rm[1]);
                          前 = rn ? parseInt(rn[1], 10) - 1 : 前 + 1;
                          在る.push(前);
                        }
                        書いていない表[板.name] = 在る;
                      }
                    }
                    表[板.name] = root.XlsxKazari.飾りを読む(xml, 型の字, テーマの字);
                  }).catch(function () { /* ★1枚 読めなくても 他は 出す★ */ });
                });
              });
              return 鎖.then(function () { 飾り表 = 表; });
            }).then(function () {
              /* ★★図形（判子）も 読みます★★（2026-09-21）
                   ★借り物は 図形を くれません★＝`xl/drawings/` を 読む 所が 1つも 無かった
                   ★板ごとの 図形は rels で 解きます★＝★並び順で 当てません★ */
              if (!root.XlsxZukei) return null;
              var 表2 = {}, 鎖2 = Promise.resolve();
              book.sheets.forEach(function (板) {
                鎖2 = 鎖2.then(function () {
                  var rels = 板.part.split('/');
                  var 名 = rels.pop();
                  var relsの道 = rels.join('/') + '/_rels/' + 名 + '.rels';
                  if (!book.zip.has(relsの道)) return null;
                  return book.zip.text(板.part).then(function (xml) {
                    return book.zip.text(relsの道).then(function (r) {
                      var 部 = root.XlsxZukei.図形の部品名(xml, r, 板.part);
                      if (!部 || !book.zip.has(部)) return null;
                      return book.zip.text(部).then(function (d) {
                        var 図 = root.XlsxZukei.図形を読む(d, root.XlsxKazari
                          ? root.XlsxKazari.テーマを読む(テーマの字) : null);
                        if (図.length) 表2[板.name] = 図;
                      });
                    });
                  }).catch(function () { /* ★1枚 読めなくても 他は 出す★ */ });
                });
              });
              return 鎖2.then(function () { 図形表 = 表2; });
            });
            });
          }).catch(function (e) {
            飾り表 = null;
            if (root.console) root.console.warn('[Exally] 飾りを 読めませんでした', e);
          });
        });
      }
      /* ══ ★★`.xlsb` の 図形★★ ══（2026-09-21）
           ★★なぜ 別の 道が 要るか★★
             `.xlsb` の 包みの 中は ほとんど `.bin` ですが、
             ★`xl/drawings/drawing1.xml` は XML の まま 残ります★（経営者1 の 実測・09-21）
             ⇒★図形は `.xlsb` でも 同じ 道具で 読めます★
           ★★但し 2つ 違います★★（2026-09-21 実測）
             ①板（`sheet1.bin`）が 2進＝`<drawing r:id=>` を ★字として 探せません★
               ⇒`lib/xlsx-zukei.js` が ★rels の `Type` で 解きます★
             ②`XlsxEdit.open()` は `xl/workbook.xml` を 読むので ★使えません★
               ⇒★包みを 直に 見ます★（`ZipSurgeon`）
           ★★板の 名前 → 部品名は 「並び」で 当てて います★★
             ＝★この repo が 前から そうして います★（`saveXlsb`・同じ ファイルの 下の 方）
               「workbook.bin を 読まずに、開いた時の 並びで 対応させる」
             ＝★★板が 2枚 以上 在る `.xlsb` で これが 合うかは 未測定★★
             ⇒★合わないと 判子が 別の 板に 出ます★（★消えるのでは なく ずれる★）
           ★★マスの 飾りは `.xlsb` では まだです★★＝`xl/styles.bin`（2進）
           ★読めなくても 画面は そのまま 動きます★ */
      if (kind === 'xlsb' && root.XlsxZukei && root.ZipSurgeon) {
        pre = pre.then(function () {
          var z2 = root.ZipSurgeon.read(bytes);
          /* ★★板の 名前 ⇒ 部品名は 「引いて」 出します★★（2026-09-21）
               `workbook.bin` の 並び ⇒ `rId` ⇒ `xl/_rels/workbook.bin.rels` ⇒ 部品名
               ＝`lib/xlsb-edit.js` の `板たち()`（★BIFF12 を 歩く 道具は 前から 在りました★）
             ★★なぜ 並びで 当てないか★★
               経営者1 が 板 2枚の `.xlsb` を 2本 作りました（並びを 入れ替えた 物も）。
               ⇒★Excel が 作り直した 物では 番号が 並びに 付いて 来て いました★
               ⇒★★つまり その 2本では 「番号当て」でも 通って しまいます★★
               ⇒★だから あの 材料では 番号当ての 良し悪しは 割れません★
               ⇒それでも やめます＝★「たまたま 合って いる」と 「引いて いる」は 別★
               ⇒★他の 道具（LibreOffice・古い Excel・板を 消した 後）は 未測定★
             ★引けない 時は 並びに 戻します★＝★開かなく なる 方が ずっと 悪い★ */
          var 名で引く = null;
          var しまう = function (出) {
            if (!出) return;
            if (Object.keys(出.名表).length) 図形表 = 出.名表;
            if (Object.keys(出.並表).length) 図形の並び = 出.並表;
            図形の当て方 = 出.当て方;
          };
          try {
            if (root.XlsbEdit && typeof root.XlsbEdit.板たち === 'function'
                && z2.has('xl/workbook.bin') && z2.has('xl/_rels/workbook.bin.rels')) {
              return z2.bytes('xl/workbook.bin').then(function (wbb) {
                return z2.text('xl/_rels/workbook.bin.rels').then(function (rx) {
                  名で引く = root.XlsbEdit.板たち(wbb, rx);
                  return 図形を集める(z2, 名で引く).then(しまう);
                });
              });
            }
          } catch (e) { /* ★引けない 時は 下へ★ */ }
          return 図形を集める(z2, null).then(しまう);
        }).catch(function (e) {
          図形表 = 図形表 || null;
          if (root.console) root.console.warn('[Exally] .xlsb の 図形を 読めませんでした', e);
        });
      }
      var マクロ = null;
      if (hasVba && root.Vba && root.ZipSurgeon) {
        pre = pre.then(function () {
          return root.ZipSurgeon.read(bytes).bytes('xl/vbaProject.bin').then(function (bin) {
            var 読み = root.Vba.読む(bin, root.XLSX && root.XLSX.CFB);
            var 見立て = (読み.ok && root.VbaMikata) ? root.VbaMikata.見立てる(読み.モジュール) : null;
            マクロ = { 読み: 読み, 見立て: 見立て };
          }).catch(function (e) {
            マクロ = { 読み: { ok: false, モジュール: [], なぜ: '読めませんでした' }, 見立て: null };
            if (root.console) root.console.warn('[Exally] マクロを読めませんでした', e);
          });
        });
      }
      /* ★★CUT-1 部品の印（2026-12-21・紙 sadame_exally_cut1_buhin）★★＝マスに 付いて 動く 部品（名前・条件付き書式・入力の決まり・
           スパークライン・リンク・図・表・ピボット・外の参照・extLst）が ファイルに 在るか。在れば 切り取り→貼り付けを 断る（付いて 動かすのは CUT-2）。
           うちは ファイルの それらを 読まず 保存は そのまま 残す＝動かすと 空いた マスを 指したまま Excel で 黙って 違う 数に なる。
           ★読めない・分からない 時は 在る（true）★。印は book.html の sheets= と 同じ 所で だけ 付ける（開くのが 落ちたら 前の 本の 印の まま） */
      var 部品が付いて動く = true;
      pre = pre.then(function () {
        return 部品を探す(kind, _zip).then(function (x) { 部品が付いて動く = x; }, function () { 部品が付いて動く = true; });
      });
      return pre.then(function () {
        var res = finish(bytes, kind, wb, file, trFixes, trStats, hasVba, マクロ, tr断り, 字体表, 飾り表, 図形表, 図形の並び, 図形の当て方, ゼロ表, 全部計算の印, 既定行高表, 書いていない表);
        res.部品が付いて動く = 部品が付いて動く;
        return res;
      });
      });
    });
  }

  /** ★★`.xlsb` の 図形を 集める★★（2026-09-21）
   *    `板たち` が 引けた ⇒ ★板の 名前★ で 持ちます（`図形表`）
   *    引けなかった ⇒ ★並びの 番号★ で 持ちます（`図形の並び`・前の やり方）
   *    ★どちらで 読んだかを 画面の 言づてに 出します★＝★黙って 落ちない★ */
  function 図形を集める(z2, 名で引く) {
    var 板たち;
    if (名で引く && 名で引く.length) {
      板たち = 名で引く.map(function (x) { return { 鍵: x.名, 道: x.部品, 名で: true }; });
    } else {
      板たち = z2.names().filter(function (n) {
        return n.indexOf('xl/worksheets/sheet') === 0 && n.indexOf('.bin') === n.length - 4;
      }).sort(function (a, b) {
        var f = function (x) { return parseInt(String(x).replace(/[^0-9]/g, ''), 10) || 0; };
        return f(a) - f(b);
      }).map(function (道, i) { return { 鍵: i, 道: 道, 名で: false }; });
    }
    var 名表 = {}, 並表 = {}, 鎖 = Promise.resolve();
    板たち.forEach(function (板) {
      鎖 = 鎖.then(function () {
        var 名 = 板.道.split('/').pop();
        var relsの道 = 'xl/worksheets/_rels/' + 名 + '.rels';
        if (!z2.has(relsの道)) return null;
        return z2.text(relsの道).then(function (r) {
          /* ★板は 2進なので 字を 渡しません★＝`Type` で 解かせます */
          var 部 = root.XlsxZukei.図形の部品名('', r, 板.道);
          if (!部 || !z2.has(部)) return null;
          return z2.text(部).then(function (d) {
            var 図 = root.XlsxZukei.図形を読む(d);
            if (!図.length) return;
            if (板.名で) 名表[板.鍵] = 図; else 並表[板.鍵] = 図;
          });
        }).catch(function () { /* ★1枚 読めなくても 他は 出す★ */ });
      });
    });
    /* ★★外の 入れ物を 触りません★★＝★返して 呼んだ 側に 入れさせます★
         ＝この 道具は `openFile` の 外に 在るので 中の 変数が 見えません
         ＝★見えないのに 書くと 黙って 窓（global）を 作ります★ */
    return 鎖.then(function () {
      return { 名表: 名表, 並表: 並表, 当て方: 名で引く ? '名前' : '並び' };
    });
  }

  /** 読み終わった物をグリッドの形にして、控え(base)を作る */
  /* ══ ★★開いた 直後に 計算が 要るか★★ ══（2026-09-25）
       ★★なぜ★★
         司さんの 実物は 開くのに ★23秒★。★読み込みは 1〜2%★ で
         ★残りは 「開いた 直後の 計算」★（経営者1 の CPU の 記録）。
         ★実Excel は 保存済みの 答えを 持って いて、開いた だけでは 計算しません★。
         ⇒★だから 「計算する 理由が 1つも 無い 本」は 計算しません★
         ⇒★★これは 「Excel と 同じに する」事です★★（司さんの 決め イ）
       ★★理由が 在る 場合（経営者1 が 挙げて 数えた）★★
         ㋐★開いた 日で 答えが 変わる 関数★（TODAY NOW RAND OFFSET INDIRECT CELL INFO ･･･）
         ㋑★式は 在るのに 答えが 保存されて いない マス★
         ㋓★「開いたら 全部 計算しろ」の 印★
         ⇒★司さんの 実物は ㋐0個 ㋑0個 ㋓立って いない★（★2人が 別々の 道具で 読んだ★）
       ★★1つでも 当たれば 計算します★★＝★迷ったら 計算する 側に 倒す★
         ＝★印が 読めなかった 時（`null`）も 計算します★
         ＝★速さより 答えが 大事★

       ══ ★★数えたが わざと 名簿に 入れて いない 関数が 4つ 在ります★★ ══（2026-09-25）
         ★`WEBSERVICE` ／ `STOCKHISTORY` ／ `TRANSLATE` ／ `DETECTLANGUAGE`★
         （`lib/formula-soto.js:148` が 持って いる ★外へ 出る 関数★・経営者1 が 数えました）
         ★実Excel では この 4つも 「開いた 日で 答えが 変わる」側です★
         ⇒だから ㋐に 入れるのが 「Excel と 同じ」に 見えます。
         ★★それでも 入れて いません＝これは 速さの 話では なく 守りの 話です★★
           `lib/formula-soto.js` の 頭に こう 書いて あります:
             「もらった `.xlsx` の 式は ★式のまま★ 入る＝★開いた だけで 走る★」
             「★画面から 直に 外へ 出さない／行き先は うちが 決める★」
           ⇒★㋐に 足すと 「知らない 人の 本を 開いた だけで 外へ 出る」に なります★
           ⇒★今の 「計算しない」は それを 止めて います★（★ついでに 止まっただけ★）
         ★★だから 決めるのは 司さんです★★（★「誰が 開けるか」が 変わる 事は 先に 訊く★）
           選べる 形 3つ（★どれも まだ 決まって いません★）
             ⑴㋐に 4つ 足す ......... Excel と 同じ 振る舞い／★但し 外へ 出る★
             ⑵足さない（★今これ★） ... 守りは 固い／★答えは 古いまま★
             ⑶4つが 在る 本だけ 訊く ... お客さんに 決めさせる（経営者1 の 推し）
         ★★但し 他の 理由（㋐㋑㋓）で 計算する 本では この 4つも 走ります★★
           ＝★私が 塞いだ のでは ありません＝前から そうでした★ */
  var 日で変わる関数 = /\b(TODAY|NOW|RAND|RANDBETWEEN|RANDARRAY|OFFSET|INDIRECT|CELL|INFO)\s*\(/i;
  /* ══ ★★外へ 出る 関数（4つ）を 数えます★★ ══（2026-09-26）
       ★`lib/formula-soto.js:148` が 持って いる 4つ★（★そこが 正本＝ここで 書き足しません★）
       ★なぜ 数えるか★
         `lib/formula-soto.js` の 頭に こう 書いて あります:
           「もらった `.xlsx` の 式は ★式のまま★ 入る＝★開いた だけで 走る★」
         ⇒★知らない 人の 本を 開いた だけで 外へ 出る★ 事に なります
         ⇒司さん 09-25「★おすすめで 直せ★」／経営者1 の 推し ⑶
         ⇒★★その 4つが 在る 本だけ お客さんに 訊く★★
       ⇒★ここは 数えるだけ＝出すか どうかは お客さんが 決めます★
       ★見張り★ tests/soto-wo-kiku-webkit.mjs */
  var 外へ出る関数 = /\b(WEBSERVICE|STOCKHISTORY|TRANSLATE|DETECTLANGUAGE)\s*\(/i;
  function 開いた直後に計算が要るか(板たち, 全部計算の印) {
    var 訳 = { 日で変わる: 0, 答えが無い: 0, 外へ出る: 0, 全部計算の印: 全部計算の印, 式: 0 };
    for (var i = 0; i < 板たち.length; i++) {
      var d = (板たち[i] && 板たち[i].data) || {};
      for (var k in d) {
        var c = d[k];
        if (!c || typeof c.f !== 'string' || c.f.charAt(0) !== '=') continue;
        訳.式++;
        if (日で変わる関数.test(c.f)) 訳.日で変わる++;
        if (外へ出る関数.test(c.f)) 訳.外へ出る++;
      }
      /* ★★「答えが 無い」は 板が 数えた 物を 使います★★（2026-09-25 ここで 1回 踏みました）
           はじめ `c.d === ''` で 数えたら ★2,255個★ 出ました。
           ＝`=IFERROR(･･･,"")` の 答えは ★空の 字＝立派な 答え★ です。
           ＝経営者1 が 実Excel で 数えた ㋑は ★0個★。
           ⇒★`sheetToGrid` が 「`c.v` が 無い（undefined/null）」時だけ 数えて います★
           ⇒★これを 直すまで 「計算しない」は 1度も 効いて いませんでした★ */
      訳.答えが無い += (板たち[i] && 板たち[i].答えが無い数) || 0;
    }
    訳.要る = !!(訳.日で変わる || 訳.答えが無い || 全部計算の印 !== false);
    return 訳;
  }

  /* ★CUT-1 部品を 探す★（上の 注）。csv＝無い／xls・xlsb＝在る（中を 読まない）／xlsx・xlsm＝名で 探す。読めない＝在る */
  var 部品の道 = /^xl\/(drawings|charts|pivotTables|pivotCache|tables|externalLinks)\//i;
  var 部品の印 = /<(\w+:)?(conditionalFormatting|dataValidations?|sparklineGroups?|hyperlinks?)\b|<extLst\b/;
  function 部品を探す(kind, zip) {
    if (kind === 'csv') return Promise.resolve(false);
    if (kind !== 'xlsx' && kind !== 'xlsm') return Promise.resolve(true);
    if (!zip || typeof zip.names !== 'function' || typeof zip.text !== 'function') return Promise.resolve(true);
    var 名 = zip.names();
    for (var i = 0; i < 名.length; i++) if (部品の道.test(名[i]) || /^xl\/pivot/i.test(名[i])) return Promise.resolve(true);
    var 板 = 名.filter(function (n) { return /^xl\/worksheets\/[^/]+\.xml$/i.test(n); });
    var 鎖 = zip.text('xl/workbook.xml').then(function (wx) { return /<(\w+:)?definedName\b/.test(wx); });
    板.forEach(function (n) {
      鎖 = 鎖.then(function (在る) { return 在る || zip.text(n).then(function (x) { return 部品の印.test(x); }); });
    });
    return 鎖;
  }

  function finish(bytes, kind, wb, file, trFixes, trStats, hasVba, マクロ, tr断り, 字体表, 飾り表, 図形表, 図形の並び, 図形の当て方, ゼロ表, 全部計算の印, 既定行高表, 書いていない表) {
      /* ★その本の 既定の 字体を 覚える★＝列の 幅を 点に 直すのに 要る
         （SheetJS は `wb.Styles.Fonts[0]` に 入れる … 実測 2026-09-11
           {"sz":11,"name":"游ゴシック",...}） */
      既定の字体 = (wb.Styles && wb.Styles.Fonts && wb.Styles.Fonts[0]) ? wb.Styles.Fonts[0] : null;
      var out = wb.SheetNames.map(function (nm, i) {
        /* ★`.xlsx` は 名前で／`.xlsb` は 並びで★（上の 注を 見て ください） */
        var 図 = 図形表 ? 図形表[nm] : null;
        if (!図 && 図形の並び) 図 = 図形の並び[i];
        return sheetToGrid(wb.Sheets[nm], nm, trFixes, 字体表 ? 字体表[nm] : null,
          飾り表 ? 飾り表[nm] : null, 図 || null, (ゼロ表 && ゼロ表[nm]) || false,
          既定行高表 ? 既定行高表[nm] : null, 書いていない表 ? 書いていない表[nm] : null);
      });
      /* ★控えは「見せている文字」ではなく「元の生の値」から作る★（2026-08-09）
         画面用に 46043 を "1/21(水)" にして見せているので、その文字を控えにすると
         ★計算し直した瞬間に 46043 と食い違い、全部「変わった」ことになる★
         （実物14シートで 14,424セルが変わった扱いになり、保存が断られた）。 */
      var base = {}, 字の控え = {};
      /* ★★消した マスも 書く 為の 控え★★（2026-12-19 c0j-a・紙 sadame_exally_c0j_a_keshita_masu_v4）
           控えの板＝板ごとの '行,列' の 表（'板|行,列' を 割って 戻さない＝板の 名に '|' が 在っても 当たる）
           式の控え＝開いた 時に 式の マス（ws.f）＝答えが '' の 式を Delete しても 消す 為（配列の 子 F は 入れない＝a3 の 守り）
           溢れの控え＝控えを 取った 時に 溢れの マス＝後で 溢れが 縮んで 空いても「客が 消した」に しない */
      /* ★c0i A§1★ ファイルの式＝開いた 時に ファイルに 式が 在った 所。凍らせて 以後 誰も 書かない
           （式の控え は rebaseSheet・取り直しで 書き換わる＝c0i は 使わない・t7-2） */
      var 控えの板 = {}, 式の控え = {}, 溢れの控え = {}, ファイルの式 = {};
      wb.SheetNames.forEach(function (nm) {
        var ws = wb.Sheets[nm];
        var 板控 = 控えの板[nm] = {};
        Object.keys(ws).forEach(function (a) {
          if (a.charAt(0) === '!') return;
          var rc = root.XLSX.utils.decode_cell(a);
          var v = ws[a].v;
          板控[rc.r + ',' + rc.c] = true;
          if (ws[a].f !== undefined && ws[a].f !== null && ws[a].f !== '') { 式の控え[nm + '|' + rc.r + ',' + rc.c] = true; ファイルの式[nm + '|' + rc.r + ',' + rc.c] = true; }
          /* ★開いた 時に 字の マス だった 所を 覚える★（2026-12-18 c2）＝数 1 と 字 '001' の 入れ替わりを 「同じ」と 見ない為 */
          if (ws[a].t === 's' && v !== undefined && v !== null && String(v) !== '' &&
              !(ws[a].f !== undefined && ws[a].f !== null && ws[a].f !== '') && !ws[a].F) 字の控え[nm + '|' + rc.r + ',' + rc.c] = true;
          /* ★値で 持つ 誤り（式で ない t:'e'）は 画面と 同じ 誤りの 字で 控える★（2026-12-18 b1-keisan）
             ＝sheetToGrid が v を '#N/A' に したので、控えが 42 の ままだと 触っていない #N/A を「変わった」と 書いた */
          if (ws[a].t === 'e' && !(ws[a].f !== undefined && ws[a].f !== null && ws[a].f !== '') && !ws[a].F) v = 誤りの字(ws[a]);
          base[nm + '|' + rc.r + ',' + rc.c] = (v === undefined || v === null) ? '' : v;
        });
      });

      out.forEach(function (g) {
        Object.keys((g && g.data) || {}).forEach(function (k) {
          if (溢れのマスか(g.data[k])) 溢れの控え[g.name + '|' + k] = true;
        });
      });
      opened = {
        name: file.name, kind: kind, bytes: bytes,
        sheetNames: wb.SheetNames.slice(),
        sheetIds: 板のid(wb),   /* ★SHEETNAME R2★ r:id（XlsxEdit の 板と 結ぶ 鍵） */
        /* ★開いた時の値を覚えておく★
           保存の時は「変わったセルだけ」書く。全部書こうとすると
           ・触っていない所まで書き換える危険
           ・答えがエラーの数式セル（記録11）に当たって★保存そのものが断られる★
           が起きる（実物14シート・2万セルで実際に起きた 2026-08-09）。 */
        base: base,
        字の控え: 字の控え,
        控えの板: 控えの板, 式の控え: 式の控え, 溢れの控え: 溢れの控え,   /* ★c0j-a★ */
        /* ★c0h-L §1★ 開いた 時の 書式の 印（'板|行,列'）。rebaseSheet では 取り直さない。取れなければ null＝数える 時に「数えられません」（0と 言わない・O-d） */
        書式の控え: 書式の控えを取る(out),        /* ★'板|行,列' ⇒ 控えが 字の マス（c2）★ */
        tableRefs: trStats,       // ★何本 直したか（見張りと報告が読む。画面には出さない）
        /* ★★`.xlsb` の 板を どちらで 当てたか★★（2026-09-21）
             '名前' ＝ `workbook.bin` の 並び ⇒ rId ⇒ rels ⇒ 部品名 を ★引いた★
             '並び' ＝ 引けなかったので ★番号で 当てた★（前の やり方）
             ''     ＝ `.xlsb` では ない／図形を 読んで いない
           ★★なぜ 残すか★★
             経営者1「★あなたの 側で どちらを 読んで いるかを 字で 見せて ください★」
             ＝★板の 並びを 入れ替えた 材料でも Excel が 番号を 付け直す ので★
               ★★答えが 合って いても どちらで 読んだかは 分かりません★★
             ⇒★だから 道具の 側に 書き残します★ */
        図形の当て方: 図形の当て方 || '',
        ファイルの式: Object.freeze(ファイルの式),   /* ★c0i A§1★ */
        c0i守り: null                                 /* ★c0i A§1★ 守り表（下で 作る・出来るまで null＝式を 書かない） */
      };
      c0i守りを作る(opened);
      var 計算の訳 = 開いた直後に計算が要るか(out, 全部計算の印);
      return { kind: kind, sheets: out, opened: opened, hasVba: !!hasVba, マクロ: マクロ || null, 計算の訳: 計算の訳,
        表の断り: tr断り || [] };
  }

  /** ★袋から 1本 取り出す★（縮んで いれば ほどく） */
  function 袋から(z, 名) {
    var e = null, list = z.entries || [];
    for (var i = 0; i < list.length; i++) if (list[i].name === 名) { e = list[i]; break; }
    if (!e) return Promise.resolve(null);
    if (e.method === 0) return Promise.resolve(e.raw);
    return Promise.resolve(root.ZipSurgeon.inflateRaw(e.raw)).then(function (b) {
      return b ? new Uint8Array(b) : null;
    });
  }

  /** ★.xlsb の「板ごと・マスごとの 字体」と「ゼロを 隠すか」を 読む★
   *  返り ･･･ { 字体: { 板の名前: { 'r,c': {pt,名} } }, ゼロ: { 板の名前: true/false } }
   *  ★読めなければ null★＝断って 元のまま（勝手に 直さない） */
  function 字体を読む(z) {
    var XE = root.XlsbEdit, JT = root.XlsbJitai;
    return Promise.all([
      袋から(z, 'xl/styles.bin'),
      袋から(z, 'xl/workbook.bin'),
      袋から(z, 'xl/_rels/workbook.bin.rels'),
    ]).then(function (三つ) {
      if (!三つ[0] || !三つ[1] || !三つ[2]) return null;
      var sp = XE.parse(三つ[0]), wp = XE.parse(三つ[1]);
      if (!sp.ok || !wp.ok) return null;
      var 字 = '';
      for (var i = 0; i < 三つ[2].length; i++) 字 += String.fromCharCode(三つ[2][i]);
      /* ★★「開いたら 全部 計算しろ」の 印★★（2026-09-25）
           ＝`workbook.bin` の 記録157 の 26バイト目 ビット0
           ＝★実Excel で 作った 7冊の 差で 決めました★（`lib/xlsb-jitai.js` の 断り）
           ⇒★立って いなければ 開いた 直後に 計算する 理由は ありません★ */
      var 全部計算 = JT.開いたら全部計算するか(wp.recs);
      var 対応 = JT.板とファイル(wp.recs, 字);
      if (!対応) return null;
      var 名ら = Object.keys(対応), 仕事 = [], 出 = {}, ゼロ = {}, 行高 = {}, 既定行高 = {}, 書いていない = {};
      for (var k = 0; k < 名ら.length; k++) {
        (function (名) {
          仕事.push(袋から(z, 対応[名]).then(function (sb) {
            if (!sb) return;
            var p2 = XE.parse(sb);
            if (!p2.ok) return;
            var 表 = JT.板の字体(sp.recs, p2.recs);
            if (表) 出[名] = 表;
            /* ★★同じ 記録を 歩く ついでに 「ゼロを 隠すか」も 読みます★★（2026-09-25）
                 ★2度 歩きません★＝ここは もう 板の 記録を 開いて います */
            var ゼ = JT.ゼロを隠すか(p2.recs);
            if (ゼ !== null) ゼロ[名] = ゼ;
            /* ★行の 高さも 同じ 歩きで★（2026-11-07）＝借り物が 落とす Excel の 自動の 高さ（lib/xlsb-jitai.js） */
            var 高 = JT.行の高さたち(p2.recs);
            if (高) 行高[名] = 高;
            /* ★板の 既定の 行の 高さ も 同じ 歩きで★（2026-11-07）＝custom の 板だけ pt */
            var 既 = JT.既定の行の高さ ? JT.既定の行の高さ(p2.recs) : null;
            if (既) 既定行高[名] = 既;
            /* ★書いて いない 行を 隠す 板（記録485 ビット1）は 在る 行（行の 頭）も 同じ 歩きで★（2026-11-08） */
            if (JT.書いていない行を隠すか && JT.書いていない行を隠すか(p2.recs) === true) 書いていない[名] = JT.在る行たち(p2.recs);
          }, function () { /* 1枚 読めなくても 他は 使う */ }));
        })(名ら[k]);
      }
      return Promise.all(仕事).then(function () {
        if (!Object.keys(出).length && !Object.keys(ゼロ).length && !Object.keys(行高).length && !Object.keys(既定行高).length && !Object.keys(書いていない).length && 全部計算 === null) return null;
        return { 字体: 出, ゼロ: ゼロ, 全部計算: 全部計算, 行高: 行高, 既定行高: 既定行高, 書いていない: 書いていない };
      });
    }, function () { return null; });
  }

  /* ★日本語の曜日（aaa / aaaa）を先に本物の文字へ置き換える★
     SheetJS の書式エンジンは この2つを知らないので、そのまま「(aaa)」と出る。
     実物の代行計算表は日付の書式が `m/d(aaa)` なので、★画面に (aaa) が並ぶ★（2026-08-09 実機で確認）。
     中身(シリアル値)は触らない。見せ方だけ直す。 */
  var WD = ['日', '月', '火', '水', '木', '金', '土'];
  function withWeekday(fmt, serial) {
    if (!/a{3,4}/.test(String(fmt))) return fmt;
    var d = new Date(Date.UTC(1899, 11, 30) + Math.floor(serial) * 86400000);
    var w = WD[d.getUTCDay()];
    return String(fmt).replace(/a{4}/g, '"' + w + '曜日"').replace(/a{3}/g, '"' + w + '"');
  }

  /** SheetJS の1シート → グリッドの形 { name, data:{'r,c':{v,f,d,numFmt}}, colW, ... }
   *  tableFixes … 'シート名|r,c' → 表の参照を A1 範囲に直した式（TableRefs が作る）。
   *               ★無い物は元のまま★＝直せなかったセルは触らない。 */
  /* ★★うちが 溢れで 作った マスと 同じ 印★★
     ★book.html の `溢れの印` と 同じ 字で なければ なりません★
     ＝違うと 画面が「これは 溢れの 先だ」と 気付かず、古い 数が 残ります。
     ★見張り★ … tests/afureru.test.mjs が 両方が 同じ 字か 突き合わせます */
  var 溢れの印 = '_溢れ元';

  /** ★その マスが「広がった 先」か★＝★元では ない★ */
  function 溢れの先か(c, rc) {
    if (c.f !== undefined && c.f !== null && c.f !== '') return false;   // ★式を 持つ＝元★
    var 元 = 溢れの元の場所(c.F);
    if (!元) return false;
    return 元 !== (rc.r + ',' + rc.c);
  }

  /** ★"G1:G5" → "0,6"★（左上＝溢れの 元）／読めない 時は null */
  function 溢れの元の場所(F) {
    var m = /^([A-Z]+)(\d+):/.exec(String(F || ''));
    if (!m) return null;
    var c = 0, s = m[1];
    for (var i = 0; i < s.length; i++) c = c * 26 + (s.charCodeAt(i) - 64);
    return (Number(m[2]) - 1) + ',' + (c - 1);
  }

  /* ══ ★★国で 中身が 変わる 書式番号を 実Excel に 合わせる★★（2026-09-11）══════
     ★★見つけ方★★ 司さんの 実物（代行計算表2026.xlsb）の ★出る字★を
       実Excel と 1マスずつ 突き合わせた（5,437マス）⇒★323マス 違った★
         実Excel「2,220」／うち「2,220 」（★後ろに 空白★）
     ★正体★＝★書式番号 38番★（この ファイルで ★785マス★ 使って いる）
       ★5〜8番と 37〜40番は 国で 中身が 変わります★（Microsoft の 決め）
       借り物（SheetJS）が 持って いるのは ★世界共通（英語）の 表★
         38番 … `#,##0 ;[Red](#,##0)`  ⇒ 後ろに 空白／マイナスは ★括弧★
       ★日本語の Excel の 38番★（実Excel に 打たせて 測った 2026-09-11）
         `#,##0;[赤]-#,##0`            ⇒ 空白なし／マイナスは ★-★
         1234.5→「1,235」／-1234.5→「★-1,235★」／0→「0」／2220→「2,220」
     ★直し方★＝★借り物の 中は 読まず、外から 表を 入れ替える★（`SSF.load` は 公の 口）
       色の 名は `[Red]` の まま＝借り物は `[赤]` を 知りません。
       ★出る 字は 同じ★（色の 名は 字に 出ない）＝実Excel と 合う 事を 測って 確かめた。
     ★まだ 測って いない★＝5・6・7・8・37・39・40番。
       ★この ファイルでは 1マスも 使って いません★（数えた）⇒ 当て推量で 直しません。 */
  /* ★★`SSF.load` では 届きませんでした★★（2026-09-11 実測）
       表そのものは 書き換わります（前『#,##0 ;[Red](#,##0)』→ 後『#,##0;[Red]-#,##0』）が、
       ★.xlsb を 読む 所は 自前の 写しを 持って いて★ 読んだ マスの `z` は 古い まま。
     ⇒★読んだ 後に 直します★（借り物の 中は 1文字も 触って いません） */
  var 世界共通の字 = {
    '#,##0 ;[Red](#,##0)': '#,##0;[Red]-#,##0'   /* 38番 ★実Excel（日本語）に 打たせて 測った★ */
  };
  /** ★国で 中身が 変わる 書式を 日本の Excel の 物に 直す★
   *  ★断り★＝お客さんが わざと 同じ 字の 書式を 作って いたら、それも 直します。
   *    （日本の Excel で その 形を 作ると ★38番として 入る★ので、実害は 無いと 見て います） */
  function 書式を実Excelに合わせる(z) {
    var s = String(z == null ? '' : z);
    return (世界共通の字[s] !== undefined) ? 世界共通の字[s] : z;
  }

  /* ══ ★★列の 幅を 実Excel と 同じ 点(px)に 直す★★（2026-09-11）══════════════
     ★実Excel に 聞いて 決めました★（docs/measured/toru-hashira-haba.ps1）
       打った 字数  2     3     5     8.44   10    12     15     20     30
       実Excel の点 20.5  28.5  44.5  72     84.5  100.5  124.5  164.5  244.5
       ⇒★一直線★＝`点 = 字数 × 8 + 4.5`（游ゴシック 11pt）
     ★ファイルの 中の 数（width）で 突き合わせた★（8列とも ★差 0.00★）
       width 2.5625 → ×8 = 20.5 ／ width 30.5625 → ×8 = 244.5
       ⇒★点 = ファイルの width × 一字の幅★
     ★SheetJS の `wpx` は 使えません★＝1字を 14点と 思い込んで います
       実測 … 5字の 列 … 実Excel ★44.5点★ ／ SheetJS ★78点★
       ⇒ そのまま 使うと ★幅が 足りて しまい `####` に ならない★
     ★一字の幅は 字体で 変わります★＝★その本の 既定の 字体で「0」を 測って 切り捨て★
       游ゴシック 11pt … 8.153 → ★8★（実Excel と 一致）
       Calibri   11pt … 7.430 → ★7★（実Excel と 一致）
       ⇒★2つの 字体で 実Excel と 合う 事を 確かめました★（当て推量では ありません）
     ★まだ 出来て いない 事★
       ・★幅を 書いて いない 列（標準の 幅）★は ファイルの 既定を 読めません
         （SheetJS が `defaultColWidth` を 出さない）
         ⇒ 実Excel の 標準（8.43字）で 置き換えます＝★その本が 標準を 変えて いたら 合いません★ */

  /** ★実Excel の 標準の 列幅（字）★＝どの 版でも 8.43（実測 2026-09-11 … 8.44 と 出る） */
  var 標準の字数 = 8.43;
  /** ★字体が 読めない 時の 逃げ先★＝游ゴシック 11pt の 実測値 */
  var 逃げの字幅 = 8;

  /** ★その本の 既定の 字体★（SheetJS は `wb.Styles.Fonts[0]` に 入れる） */
  var 既定の字体 = null;

  /** ★「0」1文字の 点(px)★＝★画面と 同じ 測り方★（canvas で 測る）
   *  ★切り捨て★＝実Excel も 整数の 点で 持つ（8.153 → 8 ／ 7.430 → 7 で 一致した） */
  /** ★★実Excel が 持つ「0」1文字の 点★★（2026-10-04 夜・経営者の 実測 ㋑ と 司さんの 本 516列）
   *  ★★なぜ 表か★★ お客さんの 機械で 測ると ★その 機械の 字体★で 決まる。
   *    Linux の WebKit には 游ゴシックが 無く 別の 字に 逃げて「0」が 約10点 ⇒ 標準の 列が 74→93点、
   *    ★#### が 出ず 桁が 多く 出た★（kakareta-ji 幅8.44 の 7組）。Mac・iPhone も 同じ 恐れ（未測定）。
   *    ⇒★表に 在る 字体は 機械で 測らない★（表に 無い 字体だけ 今まで 通り 測る）
   *  ★出どころ★ 游ゴシック 11 ＝8 ･･･ 実Excel 16.0.20430 で 列幅 8.43→72px・1→12.5・10→84.5（㋑）、
   *      司さんの 本 15板 516列が 全部「字×8＋5」と ±1px（道具135）
   *    Calibri 11 ＝7 ･･･ 2026-09-11 の 実測（7.430→7 で 実Excel と 一致）
   *  ★字体の 名前は ファイルに 書かれた まま★で 引く。★測って いない 名前（英語名 Yu Gothic 等）は 置かない★
   *    （表に 無い 字体は 下の 測り方へ 落ちる＝前と 同じ） */
  var 実Excelの一字の幅 = {
    '游ゴシック|11': 8,
    'Calibri|11': 7
  };

  function 一字の幅(字体) {
    var 表の名 = ((字体 && 字体.name) ? 字体.name : '游ゴシック') + '|' + ((字体 && 字体.sz) ? 字体.sz : 11);
    if (Object.prototype.hasOwnProperty.call(実Excelの一字の幅, 表の名)) return 実Excelの一字の幅[表の名];
    try {
      var d = root.document;
      if (!d || !d.createElement) return 逃げの字幅;
      var x = d.createElement('canvas').getContext('2d');
      if (!x) return 逃げの字幅;
      var 名 = (字体 && 字体.name) ? 字体.name : '游ゴシック';
      var 大 = (字体 && 字体.sz) ? 字体.sz : 11;
      x.font = 大 + 'pt "' + 名 + '",sans-serif';
      var w = Math.floor(x.measureText('0').width);
      return (w > 0 && w < 100) ? w : 逃げの字幅;
    } catch (e) { return 逃げの字幅; }
  }

  /** ★1列ぶんの 幅を 点に★／読めない 時は 0（＝画面の 既定に 任せる） */
  function 幅を点に(col, 字幅) {
    if (!col) return 0;
    /* ★ファイルの 中の 数を 使う★＝これが 実Excel と 差 0.00 で 合う */
    if (typeof col.width === 'number' && col.width > 0) return Math.round(col.width * 字幅);
    /* ★width が 無い 時だけ 字数から 作る★（`点 = 字数 × 一字の幅 + 余白5`） */
    if (typeof col.wch === 'number' && col.wch > 0) return Math.round(col.wch * 字幅 + 5);
    return 0;
  }

  /** ★飾りを マスに 写す★（★在る 物だけ★＝空の 鍵を 増やさない） */
  function 飾りを写す(cell, 飾) {
    if (!cell || !飾) return;
    if (飾.bold) cell.bold = true;
    if (飾.italic) cell.italic = true;
    if (飾.underline) cell.underline = true;
    if (飾.color) cell.color = 飾.color;
    if (飾.bgColor) cell.bgColor = 飾.bgColor;
    if (飾.border) cell.border = 飾.border;
  }

  /* ★借り物が 渡す 誤りの 答えを 字に★（`w` が 無い 時は 番号から・Excel の 誤りの 番号） */
  var 誤りの番号 = { 0: '#NULL!', 7: '#DIV/0!', 15: '#VALUE!', 23: '#REF!', 29: '#NAME?',
    36: '#NUM!', 42: '#N/A', 43: '#GETTING_DATA' };
  function 誤りの字(c) {
    if (typeof c.w === 'string' && c.w.charAt(0) === '#') return c.w;
    return 誤りの番号[c.v] || '#N/A';
  }
  function sheetToGrid(ws, name, tableFixes, 字体, 飾り, 図形, ゼロを隠す, 既定行高pt, 在る行たち) {

    var data = {}, X = root.XLSX, fixes = tableFixes || {};
    var 答えが無い数 = 0;   /* ★式は 在るのに 答えが 保存されて いない マス★ */
    Object.keys(ws).forEach(function (a) {
      if (a.charAt(0) === '!') return;
      var c = ws[a], rc = X.utils.decode_cell(a);
      var cell = { v: '', f: '', d: '' };
      if (c.f !== undefined && c.f !== null && c.f !== '') {
        var fixed = fixes[name + '|' + rc.r + ',' + rc.c];
        cell.f = fixed !== undefined ? fixed : ('=' + c.f);
        cell.開いた式 = 1;   /* ★INS-REF-1a★ ファイルの 式の 印（消さない）＝行・列の 挿入／削除で この 字が 変わる 時は 断る（ファイルの 中の 写しは INS-REF-3 まで 追えない） */
        cell.d = c.v !== undefined && c.v !== null ? c.v : '';   // ★ファイルの答え（キャッシュ）をそのまま出す★
        /* ══ ★★答えが 誤りで 保存された 式は 誤りの 字で 持ちます★★ ══（2026-10-02）
             ★借り物は ★`t:'e'`・`v`＝誤りの 番号（#REF! なら 23）・`w`＝'#REF!'★ で 渡します★
             ★前は `v` を そのまま 持ち ⇒ ★数の 23★ ⇒ 下で ★書式を 掛けて 数の 字★ に して いました★
             ★実物で 出ました★ ... 司さんの 本の ★記録11（答えが 誤り）69個 とも #REF!（0x17）★
               ＝★実Excel は 開いた だけで #REF! を 出す／うちは 数★（経営者 実測 69個・10-02）
               ＝★計算の 話では ありません★（実Excel は 計算して いない・保存された 答えが #REF!）
             ⇒★字は 計算し直した 時と 同じ 形（'#REF!' の 字）★＝1打ち目の 後と 揃います
             ★見張り★ tests/hozon-no-ayamari-wo-yomu-webkit.mjs */
        if (c.t === 'e') cell.d = 誤りの字(c);
        /* ★★「答えが 無い」と 「答えが 空の 字」は 別物★★（2026-09-25 ここで 1回 踏みました）
             `=IFERROR(･･･,"")` の 答えは ★空の 字★＝★立派な 答え★ です。
             `cell.d === ''` で 数えたら ★2,255個★ 出て、
             ★『答えが 保存されて いない』の 数が 嘘に なりました★
             ⇒経営者1 の 実測は ★0個★（実Excel で 数えた）
             ⇒★`c.v` が 無い（undefined / null）時だけ 数えます★ */
        if (c.v === undefined || c.v === null) 答えが無い数++;
      } else if (c.F && 溢れの先か(c, rc)) {
        /* ══ ★★Excel が 書き込んだ「広がった 先の 答え」★★（2026-09-11）══════
           ★実物で 測った 事★（docs/measured/toru-excel-kara.ps1 で 作った ファイルを
             SheetJS で 読んだ … 2026-09-11）
               G1 … {v:1, f:"_xlws.SORT(E1:E5)", ★F:"G1:G5"★}   ← 溢れの 元
               G2 … {v:1,                        ★F:"G1:G5"★}   ← ★広がった 先★（式は 無い）
               G3 … {v:3,                        ★F:"G1:G5"★}
           ⇒★Excel は 広がった 先の 答えも ファイルに 書きます★
           ⇒ 前は それを ★ただの 数★として 読んで いた
             ⇒ うちの エンジンから 見ると ★溢れ先が 塞がって いる★
             ⇒★#SPILL! ＝ Excel の SORT / UNIQUE / FILTER が 全部 開けない★
                （2026-09-11 実測 … G1・H1・I1 の 3つとも #SPILL!）
           ⇒★うちが 溢れで 作った マスと 同じ 印を 付けます★（book.html の `溢れの印`）
             ＝`v` を 持たせない ⇒ `_pushGrid` は null を 送る ⇒ 塞がない
             ⇒ うちの エンジンが 溢れ直し、`_溢れを写す` が 中身を 入れ直す
           ★断り★＝うちが その 関数を 計算できない 時は、
             ファイルに 在った 答えは ★消えます★（元の 式が エラーに なる）。
             前は「全部 #SPILL!」だったので ★どちらでも 出ません★が、
             ★出なく なる 物が 在る事は 書いて おきます★ */
        cell.d = c.v !== undefined && c.v !== null ? c.v : '';
        if (c.t === 'e') cell.d = 誤りの字(c);   /* ★上の 式の 道と 同じ★（道が 2本） */
        cell[溢れの印] = 溢れの元の場所(c.F);
      } else {
        cell.v = c.v !== undefined && c.v !== null ? c.v : '';
        cell.d = c.w !== undefined ? c.w : cell.v;               // w = Excelが表示していた文字
        /* ══ ★★値で 持つ 誤り（#N/A を 値で 貼った マス）は 誤りの 字で 持つ★★ ══（2026-12-18 b1-keisan）
             ★前★ {t:'e',v:42,w:'#N/A'} を {v:42,d:'#N/A'} で 持ち、計算は ★数の 42★ を 見た
               ⇒ =A1+1 43・SUM 54・ISNA FALSE（Excel は #N/A・#N/A・TRUE）＝黙って 違う
             ★一覧の 中★（lib/ayamari-teisuu.js の 7つ）＝v も d も 大文字の 誤りの 字＝台・HF が 誤りとして 計算する
             ★一覧の 外★（#GETTING_DATA・w が #CALC! 等）＝字の マス（d字）＝画面は 今と 同じ・計算は 字（数に しない）
             守り: tests/ayamari-teisuu-keisan.test.mjs */
        if (c.t === 'e') {
          var 誤り字 = 誤りの字(c);
          var 誤りの定数 = root.AyamariTeisuu ? root.AyamariTeisuu.字(誤り字) : null;
          if (誤りの定数 !== null) { cell.v = cell.d = 誤りの定数; }
          else {
            cell.v = cell.d = 誤り字; cell.d字 = true;
            /* ★一覧の 外の 誤りは 元の 誤りを 覚える★（2026-12-18 本番前 taiketsu の 止め）
               ★前★ 並べ替えで 動くと changedCells が '#' で 飛ばし、動いた 先に ★元の 行の 値が 黙って 残った★（同じ 金額が 2行）
               ⇒ 保存は ★元の 誤りの まま★ 書く（.xlsx）／書けない .xlsb は lib/hairanai.js が 数えて 言う
               守り: tests/ayamari-teisuu-hozon.test.mjs */
            cell._元の誤り = 誤り字;
          }
        }
      }
      /* ══ ★★字の マスは 「答えは 字」の 印を 付ける★★ ══（2026-10-04 夕）
           ★実Excel★ ... 字の マス（'1e-7 ／ ="1e-7"）は ★書式に 関わらず 字の まま「1e-7」★（経営者 真値 組 J 10/10）
           ★前は★ 印が 式の 答え（`d字`＝計算し直した 時 だけ）にしか 付かず、
             画面の forDisplay が 指数の 字を 数に して ★「0.0000001」★（`0.00` なら ★「0.00」★）に 化けて いた
           ★見る 物は 借り物の 型 `t === 's'`★（★typeof v では 見ない★＝打った 数も v は 字の まま 持つ／
             t:'e' 誤りの 値・t:'d' 日付と 取り違えない＝経営者の 叩き⑵）
           ★空の 字（v === ''）には 付けない★（どちらでも 画面は 空）
           ★値の マス・答えが 字の 式・溢れ先 の 3本 とも★（道が 3本＝ここ 1か所で 付ける）
           ★司さんの 本★ ... 式で ない 字の マス 1,571 のうち 数の 形 0（10-04 数えた）＝画面の 字は 動かない 見込み
           ★見張り★ tests/wareki-keika-gamen-webkit.mjs（組 J） */
      if (c.t === 's' && c.v !== undefined && c.v !== null && String(c.v) !== '') cell.d字 = true;
      if (c.z) cell.numFmt = 書式を実Excelに合わせる(c.z);   /* ★38番は 国で 中身が 変わる★ */
      /* ★日付が 46043 という裸の数字で出るのを止める★
         SheetJS が表示用の文字(w)を作らない事がある（.xlsb で実際に起きた 2026-08-09）。
         その時は表示形式(z)を使って自分で作る。★中身(v)はシリアル値のまま持つ★
         ＝保存する時に日付として書き戻せる。 */
      /* ★★2026-09-15＝自前の 台（`lib/shoshiki.js`）に 寄せました★★
         ★★ここは 前から 壊れて いました★★
           `book.html:3466`（★ふだん 通る 道★）は ★書式を 掛ける 前に 15桁に 丸めます★
           （2026-09-11 の 直し＝★実物で お金が 1円 ずれて いた★）。
           ★この 行には その 直しが 在りませんでした★
           ＝★同じ 事を する 道が 2本／片方だけ 直って いた★
           ⇒★15桁の 丸めは 台の 中★に 入れた＝★呼ぶ側が 忘れられません★
         ★測ってから 寄せました★（★壊してから 数えない★）
           司さんの 実物 ★16,536マス（書式つきの 数）★で
           ★台の 字と 今の 字は 1マスも 違いません（16,536/16,536）★
           ★この 行を 通る マスは 0★（ふだんは `c.w`＝ファイルの 字を 出す）
           ⇒★この 1冊の 画面は 1マスも 動きません★
         ★`withWeekday` は 台には 要りません★＝★台が `aaa` を そのまま 読みます★
           （あれは ★SSF が 曜日を 出せない★ から 付けて いた 継ぎ当て） */
      if ((cell.d === '' || typeof cell.d === 'number') && c.z && typeof c.v === 'number') {
        try {
          var t;
          var 書の台 = root.Shoshiki;
          var 台の出 = 書の台 ? 書の台.当てる(c.v, c.z) : null;
          if (台の出 && 台の出.出せる) {
            t = 台の出.字;
          } else {
            /* ★台が まだ 読めない 書式だけ 借り物に 回します★
               ＝`ggge`（和暦）／`[h]`（24時間超）／`?/?`（分数）／`E+`（指数）
               ★司さんの 実物は 1つも 使って いません★（実測）＝★0マス★
               ⇒★同じ 入力を 2か所で 解いて いる のでは なく
                 「★まだ 作って いない 分だけ 借りて いる★」＝★作れば 減ります★ */
            t = root.XLSX.SSF.format(withWeekday(c.z, c.v), c.v);
          }
          /* ══ ★★書式を 掛ける 前の 数を 残します★★ ══（2026-09-25）
               ★★なぜ★★
                 ここで `cell.d` は ★字★ に なり ★元の 数は どこにも 残りません★。
                 画面の `_ゼロを隠すか` は 式の マスで ★その 字を 数に 読み直して★ いました。
                 ⇒書式に 字が 混じると ★`Number('0 円')` ＝ NaN★ ⇒ ★0 と 判じられません★
                 ⇒★実Excel は 空・うちは 「0 円」★＝経営者1 の 実測で 47個★
                    `#,##0" 円"` 22個 ／ `0.00"時間"` 19個 ／ `"¥"#,##0_);…` 6個
                 ⇒★★字を 読み直すのを やめて 元の 数を 渡します★★
               ★数の 時だけ 残します★（字の 答えに 付けると 「字の 0」を 隠す 事に なる）
               ★見張り★ tests/zero-wo-kakusu-webkit.mjs（★書式に 字が 混じった 0★） */
          if (typeof c.v === 'number') cell.書式前の数 = c.v;
          if (t !== undefined && t !== null && t !== '') cell.d = t;
        } catch (e) { /* 作れなければ数のまま出す */ }
      }
      /* ★飾りを 付ける★（`lib/xlsx-kazari.js` が 作った 物）
           ★台が 前から 持って いる 名前に 合わせて います★
           ＝`bold` / `italic` / `underline` / `color` / `bgColor` / `border`
           ＝★画面の 描き手を 1行も 変えずに 出ます★ */
      var 飾 = 飾り ? 飾り[a] : null;
      if (飾) 飾りを写す(cell, 飾);
      data[rc.r + ',' + rc.c] = cell;
    });
    /* ══ ★★中身が 空でも 飾りだけ 在る マス★★ ══（2026-09-21）
         ★実Excel の `BorderAround` は 空の マスにも 罫線を 付けます★
         ⇒`<c r="B3" s="4"/>`（値も 式も 無い）
         ⇒借り物は `sheetStubs: false` で ★この マスを 丸ごと 捨てます★
         ⇒★上の 回では 1つも 拾えません★＝★四角の 下の 辺が 消えます★
         ⇒★だから ここで 入れ直します★ */
    if (飾り) {
      Object.keys(飾り).forEach(function (a) {
        var rc2;
        try { rc2 = X.utils.decode_cell(a); } catch (e) { return; }
        var k2 = rc2.r + ',' + rc2.c;
        if (data[k2]) return;
        var 空 = { v: '', f: '', d: '' };
        飾りを写す(空, 飾り[a]);
        data[k2] = 空;
      });
    }
    /* ══ ★★結合した マスを 読む★★（2026-09-11）══════════════════════════
       ★前は 1組も 読んで いませんでした★（`!merges` を 一度も 見て いない）
       ⇒ 実Excel で ★G1:H1★ と 2マス分 に 広げて ある 所を 1マス分と して 扱い、
         字が 入らず ★`######`★ に なって いました
         実測 … 司さんの 実物「給料表」G1「640,098 円」/ 幅59点（本当は 2マス分）
       ★画面の 持ち方★（book.html と 同じ）
         元の マス … `mergeEnd = {r, c}`（右下の 場所）
         中の マス … `merged = {r, c}`（元の 場所）
       ★SheetJS は `!merges` で くれます★（実測 … 給料表で 24組） */
    var 結合の数 = 0;
    (ws['!merges'] || []).forEach(function (m) {
      if (!m || !m.s || !m.e) return;
      if (m.s.r === m.e.r && m.s.c === m.e.c) return;      /* ★1マスだけは 結合では ない★ */
      var 元 = data[m.s.r + ',' + m.s.c];
      if (!元) 元 = data[m.s.r + ',' + m.s.c] = { v: '', f: '', d: '' };
      元.mergeEnd = { r: m.e.r, c: m.e.c };
      for (var r = m.s.r; r <= m.e.r; r++) {
        for (var c = m.s.c; c <= m.e.c; c++) {
          if (r === m.s.r && c === m.s.c) continue;
          var 子 = data[r + ',' + c];
          if (!子) 子 = data[r + ',' + c] = { v: '', f: '', d: '' };
          子.merged = { r: m.s.r, c: m.s.c };
        }
      }
      結合の数++;
    });

    var colW = {};
    var 字幅 = 一字の幅(既定の字体);
    (ws['!cols'] || []).forEach(function (col, i) {
      var px = 幅を点に(col, 字幅);
      if (px) colW[i] = px;
    });
    /* ★★行の 高さ・隠した 行と 列も 読む★★（2026-11-07）
         前は 3つとも ★いつも 空★＝隠した 行も 列も 見えて、行は 全部 既定の 24点だった
         ★物差しは 列と 同じ＝画面の 点 ＝ pt × 4/3★（Excel 54pt が 72・6pt が 8・30pt が 40）
         ★SheetJS の hpx は pt と 同じ 数を 入れる★＝使わない（実Excel で 作った 材料で 見た）
         ★高さを 決めてから 隠した 行は 高さも 隠しも 両方 来る★＝両方 入れる（再表示で 元の 高さに 戻る＝Excel と 同じ）
         ★高さ 0 は Excel では 隠れた 行★ */
    var rowH = {}, hiddenRows = {}, hiddenCols = {};
    /* ★★板の 既定の 行の 高さ（点）＝★出どころは ここ 1つ★★★（2026-11-07）
         板の `既定の行高` と 図形の 置き場（台に載せる形）の 両方に ★この 変数を 渡す★
         ＝画面の rowY と 図形が 同じ 数で 数える（片方だけ 24 だと 判子が 行ごとに ずれる） */
    var 既定の行の点 = (既定行高pt > 0) ? Math.max(1, Math.round(既定行高pt * 4 / 3)) : 0;
    (ws['!rows'] || []).forEach(function (row, i) {
      if (!row) return;
      var hpt = (typeof row.hpt === 'number') ? row.hpt : -1;
      if (row.hidden || hpt === 0) hiddenRows[i] = true;
      if (hpt > 0) rowH[i] = Math.max(1, Math.round(hpt * 4 / 3));
    });
    (ws['!cols'] || []).forEach(function (col, i) {
      if (col && (col.hidden || col.width === 0)) hiddenCols[i] = true;
    });
    /* ★★書いて いない 行を 隠す 板（zeroHeight）★★（2026-11-08・実Excel 16.0 で 測った）
         ★在る 行＝ファイルの 行の 札 ∪ 値の 在る 行 ∪ 高さ・隠しの 鍵★（どれか 1つから 漏れても 見える 行が 消えない ように）
         ★最後の 在る 行より 下＝板の `下を隠す`（この 番号から 下は 全部 隠れ）★＝100万 行を 鍵に しない
         ★間（下を隠す より 上で 在る 行に 無い 行）＝`書いていない間`★＝hiddenRows と 分ける
           （Excel の 全部の 再表示で 両方 出る／範囲の 再表示は 選んだ 行だけ＝hakaru-zero4） */
    var 下を隠す = -1, 書いていない間 = null;
    if (在る行たち) {
      var 在る印 = {}, 最後 = -1, ak;
      var 印を付ける = function (r) { if (r >= 0) { 在る印[r] = true; if (r > 最後) 最後 = r; } };
      在る行たち.forEach(印を付ける);
      /* ★data の 鍵は「行,列」（0から）★＝前の 数が 行。結ばれた マスの 子（空）は 数えない＝値か 式の 在る マスだけ */
      for (ak in data) { var dc = data[ak]; if (dc && ((dc.v !== '' && dc.v != null) || dc.f)) 印を付ける(parseInt(ak, 10)); }
      for (ak in rowH) 印を付ける(+ak);
      for (ak in hiddenRows) 印を付ける(+ak);
      下を隠す = 最後 + 1;
      書いていない間 = {};
      for (var gr = 0; gr < 下を隠す; gr++) if (!在る印[gr]) 書いていない間[gr] = true;
    }
    /* ★表の枠（!ref）も 覚えておく★（2026-08-27 指示役の指摘）
       ＝★「値か式が在る所」と「表の枠」は 違う★。
         実物 計算シート … ★値か式 400行×72列／表の枠 404行×152列★
       ★地図が 72列と言うと AIは 73列目から先を 一生 掘らない★ので、
       ★両方を 名前つきで 出す★ため ここで拾う（捨てない）。 */
    var 枠 = null;
    try {
      if (ws['!ref']) {
        var rg = X.utils.decode_range(ws['!ref']);
        枠 = { 行数: rg.e.r + 1, 列数: rg.e.c + 1 };
      }
    } catch (e) { /* 読めない時は null＝「未測定」（0にしない） */ }
    /* ★幅を 書いて いない 列（標準の 幅）も 実Excel に 合わせる★
       ＝画面の 既定は 80点／実Excel の 標準は ★72点★（8.43字 × 8 + 5）
       ⇒ これが 無いと ★Excel 8桁／うち 11桁★の ままです（実測）
       ⇒★この 板だけの 既定★＝新しく 作る ブックの 既定は 動かしません */
    var 標準の点 = Math.round(標準の字数 * 字幅 + 5);
    /* ★★マスごとの 字体を 足す★★（2026-09-11）
       ★借り物は .xlsb の 字体を くれません★（司さんの 実物 35,760マス中 ★0マス★）
       ⇒ `lib/xlsb-jitai.js` で 自分で 読んだ 物を ここで 付けます
       ⇒ 付けないと 実Excel が 9pt で 書いた 所を 11pt で 描き ★`######`★ に なります */
    if (字体) {
      for (var jk in 字体) {
        var jc = data[jk];
        if (!jc) continue;
        if (字体[jk].pt) jc.fontSize = 字体[jk].pt;
        if (字体[jk].名) jc.fontName = 字体[jk].名;
        /* ★★164未満の 書式番号は 国で 中身が 変わります★★＝借り物は 日本の 物を くれない
           ★借り物は ★間違った 字★を 言う 事が 在ります★（実測 2026-09-11）
             55番 … 実Excel「yyyy"年"m"月"」／借り物「m/d/yy」
             ⇒ D1 は 何も 言わず 直せたが、D45 は `m/d/yy` と 言って いて 直せなかった
           ⇒★測った 番号は こちらが 勝ちます★
             （ここに 書くのは ★実Excel に 聞いて 測った 番号だけ★＝当て推量で 増やさない） */
        if (字体[jk].書式) jc.numFmt = 字体[jk].書式;
      }
    }

    /* ★★図形（判子）を 台に 載せる★★（2026-09-21）
         ★場所は `xfrm` では なく ★マスと ずれ★ から 出します★
         ＝`xfrm` は ★置いた 時の 古い 数★（この 材料では 320pt／実Excel は 449.375pt）
         ＝★往復の 穴では ありません★（元の ファイルでも 449.375・経営者1 の 実測）
         ⇒★うちの 列幅で 解くので そのまま 合います★ */
    var objects = [];
    if (図形 && 図形.length && root.XlsxZukei) {
      /* ★書いて いない 間 も 隠しに 合わせて 渡す★（2026-11-08）＝画面の rowY と 同じ 数え方 */
      var 図形の隠し = hiddenRows;
      if (書いていない間) { 図形の隠し = {}; for (ak in hiddenRows) 図形の隠し[ak] = true; for (ak in 書いていない間) 図形の隠し[ak] = true; }
      objects = root.XlsxZukei.台に載せる形(図形, colW, 標準の点, rowH, 既定の行の点 || 24, hiddenCols, 図形の隠し, 下を隠す);
      /* ★行の 高さ・隠した 行と 列も 渡す★（2026-11-07）＝画面の rowY/colX と 同じ 数え方 */
    }
    var 板 = { name: name, data: data, colW: colW, 既定の列幅: 標準の点, objects: objects,
      /* ★★ゼロを 隠す 板か★★（2026-09-25）
           経営者1 の 実測 ... 表示が 実Excel と 違う 9,163個の うち
           ★6,743個（74%）が 「Excel は 空・うちは `0`」★
           ＝★計算の 間違いでは なく 板の 設定を 読んで いなかった★ */
      ゼロを隠す: !!ゼロを隠す,
      答えが無い数: 答えが無い数,
      /* ★その ブックの 既定の 字体★＝画面も 同じ 字で 描く
         ⇒ 同じ 幅に 入る 桁数が 実Excel と 揃う（うちの 字は 細くて 多く 入って いた） */
      既定の字体名: (既定の字体 && 既定の字体.name) ? 既定の字体.name : '',
      既定の字大: (既定の字体 && 既定の字体.sz) ? 既定の字体.sz : 0,
      rowH: rowH, hiddenRows: hiddenRows, hiddenCols: hiddenCols, 枠: 枠, _fromFile: true };
    /* ★custom の 既定が 在る 板だけ 持つ★＝無い 板（新しく 作る 板も）は 今まで 通り 画面の ROW_H */
    if (既定の行の点) 板.既定の行高 = 既定の行の点;
    /* ★zeroHeight の 板だけ 持つ★＝無い 板は 今まで 通り */
    if (下を隠す >= 0) { 板.下を隠す = 下を隠す; 板.書いていない間 = 書いていない間; }
    return 板;
  }

  /* ── 保存：★元のバイト列を書き換える★ ── */

  /** セルの「今の値」（式なら答え、そうでなければ打った値） */
  /* ★頭印の マスか（KIERU-2b-2x-c2 §1a）★＝客が 打った（外から 貼った）頭の ' の 印。保存は 頭の ' を 外した 字（Excel と 同じ）。
       lib/grid-xlsx.js の 頭印のマスか と 同じ 式（変える 時は 両方） */
  function 頭印のマスか(cell) {
    return !!cell && cell.頭印 === true && !cell.d字 &&
      !(typeof cell.f === 'string' && cell.f.charAt(0) === '=') &&
      typeof cell.v === 'string' && cell.v.charAt(0) === "'";
  }
  function valueOf(cell) {
    if (頭印のマスか(cell)) return cell.v.slice(1);
    var isF = typeof cell.f === 'string' && cell.f.charAt(0) === '=';
    var v = isF ? cell.d : (cell.v !== undefined && cell.v !== '' ? cell.v : cell.d);
    return v === undefined || v === null ? '' : v;
  }
  /** 開いた時の値を控えておく（'シート名|r,c' → 値） */
  function baselineOf(sheets) {
    var base = {};
    (sheets || []).forEach(function (sh) {
      Object.keys(sh.data || {}).forEach(function (k) {
        base[sh.name + '|' + k] = valueOf(sh.data[k]);
      });
    });
    return base;
  }
  /** ★開いた時から変わったセルだけ★を集める（触っていない所は1つも書かない） */
  /* ★見た目の違いを「変わった」と数えない★（2026-08-09 指示役が実機で発見）
     開いた時の控えは ファイルの表示文字（例 "1,000"）、
     計算し直した後は 生の数（1000）になる。そのまま比べると
     ★1つも触っていないのに 数式セルが全部「変わった」ことになり、
       文字を返す数式セル（記録8）に当たって保存そのものが断られた★。
     司さんの実物には BrtFmlaString が 2,866個＝必ず当たる。 */
  function normForCompare(v) {
    if (v === undefined || v === null) return '';
    /* ★誤りの 定数は 大文字で 比べる★（'#n/a' と '#N/A' は Excel でも 同じ #N/A・2026-12-17 b1-hozon） */
    var 誤り = root.AyamariTeisuu && root.AyamariTeisuu.字(v);
    if (誤り) return 誤り;
    if (typeof v === 'number') return String(v);
    var s = String(v).trim().replace(/[,\s¥￥]/g, '');
    if (s !== '' && !isNaN(Number(s))) return String(Number(s));   // "1,000" と 1000 は同じ
    return String(v).trim();
  }
  /* ══ ★★字の マスか（TEXT-KIND）★★ ══（2026-12-18 c2）
       ＝保存で ★字の まま 書く★ マス。ここ 1か所（lib/hairanai.js も changedCells.字のマスか で 同じ 物を 使う・写さない）
       式（'=' 始まり）・溢れ先・開いた 時の 誤り（_元の誤り）は 違う。
       ファイルの 字（d字）か、打った '#..' で 誤りの 定数で ない 物（Excel でも 字）。
       ★前は★ '001' を 数 1 で 書き、'#abc' と 字の '#N/A' は 書かずに 元の 値が 黙って 残った */
  /* ★有限で ない 値か★（2026-12-18 c0a-xlsx）＝数の ±Infinity/NaN と、Number() が ±Infinity に なる 字だけ。
       'abc' 'NaN' '' '#N/A' と 有限の 値は 偽＝今までの 道の まま */
  function 非有限か(v) {
    if (typeof v === 'number') return !isFinite(v);
    if (typeof v !== 'string') return false;
    var n = Number(v);
    return n === Infinity || n === -Infinity;
  }
  function 字のマスか(cell) {
    if (!cell) return false;
    if (typeof cell.f === 'string' && cell.f.charAt(0) === '=') return false;
    if (頭印のマスか(cell)) return true;   /* ★c2★ 溢れ・元の誤り より 先（v4 taiketsu 止め T1＝開いた #GETTING_DATA に '123 が 数で 書かれた） */
    if (Object.prototype.hasOwnProperty.call(cell, '_溢れ元')) return false;
    if (Object.prototype.hasOwnProperty.call(cell, '_元の誤り')) return false;
    if (cell.d字) return true;
    var v = cell.v;
    return typeof v === 'string' && v.charAt(0) === '#' &&
      !(root.AyamariTeisuu && root.AyamariTeisuu.誤りの定数か(v));
  }
  /* ★溢れの マス★（book.html の 溢れの印 '_溢れ元'・台の 溢れ '_台溢れ元'・開いた 時の Excel の 溢れ先）＝印の 名は 写さず 字で 見る */
  function 溢れのマスか(cell) {
    return !!cell && (Object.prototype.hasOwnProperty.call(cell, '_溢れ元') || !!cell._台溢れ元);
  }
  /* ★今 空か★（c0j-a §4）＝無い・または 式で なく 値が ''（d字 は 見ない）。答えが '' の 式は 空で ない */
  function 今空か(cell) {
    if (!cell) return true;
    if (typeof cell.f === 'string' && cell.f.charAt(0) === '=') return false;
    return valueOf(cell) === '';
  }
  /* ★★式の 上に 打った 値か★★（2026-12-19 c0j-b・紙 sadame_exally_c0j_b_shiki_no_ue_v4）
       ＝開いた 時（控え）は 式・今は 式で ない 値（空でも 溢れでも ない）。保存で <f> を 外す（前は <f> が 残り Excel が 計算し直して 打った 値が 消えた）。
       .xlsb は 外す 口が 無い＝変わった 鍵には 入れ（前の 答えと 同じ 数でも）、保存で 書かずに 数えて 言う（c0j-c1 §3） */
  function 式の上の値か(sh, k) {
    var cell = sh.data && sh.data[k];
    if (!opened || !cell || 今空か(cell) || 溢れのマスか(cell)) return false;
    if (typeof cell.f === 'string' && cell.f.charAt(0) === '=') return false;
    return !!(opened.式の控え || {})[sh.name + '|' + k];
  }
  /* ★★ファイルに 式の 無かった 所の 式か★★（2026-12-19 c0g §2）＝新しい マス・値の マス・足した 板 に 打った 式。
       .xlsx の 保存は <f> を 書けない（答えの 値で 入る・<f> を 書くのは c0i）＝黙らずに hairanai が 数えて 言う */
  function 式が新しいか(sh, k) {
    var cell = sh && sh.data && sh.data[k];
    if (!opened || opened.kind === 'xlsb' || !cell || 溢れのマスか(cell)) return false;
    if (!(typeof cell.f === 'string' && cell.f.charAt(0) === '=')) return false;
    return !(opened.式の控え || {})[sh.name + '|' + k];
  }
  /* ══ ★★c0i：ファイルに 式の 無かった 所に 打った 式を <f> で 書く★★（2026-12-22・紙 sadame_exally_c0i_a_v12 / d_v12）══
       書くのは 下の 印 c0iで書くか が 真の マス だけ。印は 書き手（collectValues）と 帯（hairanai ①の5）が 同じ 物を 見る。
       どこかが 欠けたら 偽＝今日の 保存と 1バイトも 違わない（§3） */
  /* ★SHEETNAME R1・R2★ SheetJS の 板ごとの r:id（無ければ 空＝結ばず 今日の まま） */
  function 板のid(wb) {
    var S = wb && wb.Workbook && wb.Workbook.Sheets;
    if (!S || !S.length) return [];
    return S.map(function (x) { return x && typeof x.id === 'string' ? x.id : ''; });
  }
  function 名を合わせる(book, names, ids) {
    var XE = root.XlsxEdit;
    if (!XE || typeof XE.名を合わせる !== 'function') return false;
    try { return XE.名を合わせる(book, names || [], ids || []); } catch (e) { return false; }
  }
  function c0i守りを作る(op) {
    try {
      if (!op || (op.kind !== 'xlsx' && op.kind !== 'xlsm')) return;
      var XE = root.XlsxEdit;
      if (!XE || XE.c0i !== 2 || typeof XE.c0iの守り !== 'function') return;
      var 開いた本 = null;
      op.c0i守りの約束 = XE.open(op.bytes).then(function (book) { 開いた本 = book; 名を合わせる(book, op.sheetNames, op.sheetIds); return XE.c0iの守り(book); })
        .then(function (表) { if (opened === op && 表) op.c0i守り = 表; return 改名を調べる(XE, 開いた本, 表); })
        .catch(function () { /* 作れない＝null の まま＝式を 書かない */ });
    } catch (e) { /* 同じく null */ }
  }
  /* ★TABLE-HEAD-B2-2 R4★ 守り表を 置いた 後に、見出しの 名を 替えられる 本かを 調べて 同じ 物に 足す（足すまで・調べられない 時は 見出しは 書けない まま）。
       ★外へ 投げない★＝守り表（式・集計の 札）は 生きた まま */
  function 改名を調べる(XE, book, 表) {
    try {
      if (!表 || typeof XE.改名の調べ !== 'function') return;
      return XE.改名の調べ(book).then(function (調) { Object.keys(表).forEach(function (名) { 表[名].改名 = 調; }); }).catch(function () { /* 見出しは 書けない まま */ });
    } catch (e) { /* 同じ */ }
  }
  /* ★うちだけの 誤りの 字★（#CYCLE! #ERROR! 等＝Excel の 7つの 外）＝書くと 開けない／嘘の 答え ⇒ 式も 書かない */
  function うちだけの誤りか(val) {
    return typeof val === 'string' && val.charAt(0) === '#' && !(root.AyamariTeisuu && root.AyamariTeisuu.字(val));
  }
  function c0iの門(cell) {
    var C = root.C0iMon, H = root.hf;
    if (!C || typeof C.書けるか !== 'function' || !H || typeof H.validateFormula !== 'function' || typeof H.getSheetNames !== 'function') return null;
    var r = C.書けるか(cell.f, { sheets: H.getSheetNames(), validate: function (t) { return H.validateFormula(t); } });
    return r && r.ok === true && typeof r.canon === 'string' ? r.canon : null;
  }
  /** ★印★ 真なら canon（'=' 無し）を 返す・偽なら null */
  function c0iの式(sh, k) {
    try {
      if (!opened || (opened.kind !== 'xlsx' && opened.kind !== 'xlsm')) return null;
      if (!opened.c0i守り || !root.XlsxEdit || root.XlsxEdit.c0i !== 2) return null;
      var cell = sh && sh.data && sh.data[k];
      if (!cell || typeof cell.f !== 'string' || cell.f.charAt(0) !== '=' || cell.f.length < 2) return null;
      if (溢れのマスか(cell)) return null;
      if (!opened.ファイルの式 || opened.ファイルの式[sh.name + '|' + k]) return null;
      /* 答えが 溢れる 式（隣が この マスの 溢れ先）は 書かない */
      var p = k.split(','), r = parseInt(p[0], 10), c = parseInt(p[1], 10);
      var 右 = sh.data[r + ',' + (c + 1)], 下 = sh.data[(r + 1) + ',' + c];
      if ((右 && 右._溢れ元 === k) || (下 && 下._溢れ元 === k)) return null;
      var val = valueOf(cell);
      if (うちだけの誤りか(val)) return null;   /* ★c0i-2★ 答えが 空・Excel の 誤りの 式も 書く */
      var a1 = root.XLSX.utils.encode_cell({ r: r, c: c });
      var 守 = opened.c0i守り[sh.name];
      /* ★SHEETNAME R4★ 元の 板で 守りが 引けない＝書かない（fail-closed）／足した 板は 守りが 要らない（今日の まま） */
      if (opened.sheetNames.indexOf(sh.name) >= 0) { if (!守 || 守(a1)) return null; }
      return c0iの門(cell);
    } catch (e) { return null; }
  }
  function c0iで書くか(sh, k) { return c0iの式(sh, k) !== null; }
  /* ══ ★★c0i-2：答えが 空・元と 同じ・誤りの 新しい 式★★（2026-12-22・紙 sadame_exally_c0i2_ab_v4）══
       前は 保存で 黙って 消えた。<f> で 書ける 物だけ 変わった マスに 入れ、書けない 物は ★ファイルに 触らず 別に 数えて 言う★。
       ★うちの '' や 誤りは うちが 計算 できなかった だけ かも しれない★（読み込まない 名前の 定義 等）＝書けない 時に 客の 値を 消さない */
  function 落ちる新式か(sh, k) {
    return !!opened && (opened.kind === 'xlsx' || opened.kind === 'xlsm') && 式が新しいか(sh, k) &&
      !!opened.ファイルの式 && !opened.ファイルの式[sh.name + '|' + k];
  }
  function 落ちる新式を書けるか(sh, k) {
    try {
      if (c0iの式(sh, k) === null) return false;
      if (opened.sheetNames.indexOf(sh.name) < 0) return true;
      var p = k.split(','), a1 = root.XLSX.utils.encode_cell({ r: parseInt(p[0], 10), c: parseInt(p[1], 10) });
      return opened.c0i守り[sh.name].置けるか(a1, 打った箱か(sh, a1)) === true;
    } catch (e) { return false; }
  }
  /** 書けない 新しい 式の 鍵（窓・保存の 後の 言葉が 同じ 物を 数える） */
  function 書けない新式(sh) {
    var 集め = {};
    changedCells(sh, 集め);
    return 集め.書けない新式 || [];
  }
  function 書けない新式の数(sheets) {
    return (sheets || []).reduce(function (n, sh) { return n + 書けない新式(sh).length; }, 0);
  }
  /* ★★客が 打った 箱が その まま 在るか★★（2026-12-20 c0g v5.1 §1・紙 sadame_exally_c0g_v5_2026-12-20）
       同じ 箱（貼る・埋める・取り消し・やり直しは 箱を 替える／挿入・削除・並べ替えは 箱を 動かす）＋ v・f が 打った 時の まま。
       控えが 無い・読めない・違う ⇒ false（足さずに 声を 出す 側に 倒す） */
  function 打った箱か(sh, a1) {
    try {
      var map = opened && opened.打った, rec = map && map.get(sh);
      if (!rec) return false;
      var p = root.XLSX.utils.decode_cell(String(a1)), k = p.r + ',' + p.c, 控 = rec[k], 箱 = sh.data && sh.data[k];
      return !!(控 && 箱 && 箱 === 控.obj && 箱.v === 控.v && 箱.f === 控.f);
    } catch (e) { return false; }
  }
  /* ★★.xlsb の 値の 鍵★★（c0j-c1 §1）＝今は 式で ない 数・溢れの 印だけの マスは 除く（客が 打った 箱なら 入れる）。
       書くか どうかは ファイルの 記録で editSheet が 決める（式の 記録なら 書かない） */
  function 値の鍵か(sh, k, val) {
    var cell = sh.data && sh.data[k];
    if (!cell || 字のマスか(cell)) return false;
    if (typeof val !== 'number' && (val === '' || isNaN(Number(val)))) return false;
    if (typeof cell.f === 'string' && cell.f.charAt(0) === '=') return false;
    if (溢れのマスか(cell)) {
      var p = k.split(',');
      return 打った箱か(sh, root.XLSX.utils.encode_cell({ r: parseInt(p[0], 10), c: parseInt(p[1], 10) }));
    }
    return true;
  }
  /* ★式の 上に 打った 数か★（c0j-c1 v2 S4）＝値の 鍵 かつ 開いた 時は 式＝lib/hairanai.js ①の6 が 書き出す 前に 言う */
  function 式の上か(sh, k, val) {
    return !!opened && 値の鍵か(sh, k, val) && !!(opened.式の控え || {})[sh.name + '|' + k];
  }
  /* ══ ★★TABLE-HEAD-A：表の 見出し・集計の 行★★（2026-12-22・紙 sadame_exally_tablehead_a_v4）══
       Excel は 見出しの 字が 列の 名と 違う・集計の 行に 決まりと 違う 値が 在る ファイルを 開けない。
       ⇒ その マスは 書かずに 数えて 言う（R2）／行・列・マスが 動いて 表の 場所と ずれた 本は 書き出さない（R3・動かした 記録で 見る） */
  function 表の守り(sh) {
    if (!opened || (opened.kind !== 'xlsx' && opened.kind !== 'xlsm') || !sh || opened.sheetNames.indexOf(sh.name) < 0) return null;
    var 守 = opened.c0i守り && opened.c0i守り[sh.name];
    return 守 && 守.表たち ? 守 : { 無い: true, 表たち: [], 表不明: true };
  }
  function 表に書けないか(sh, k, val) {
    var 守 = 表の守り(sh);
    if (!守 || !守.表たち.length) return false;
    var p = k.split(','), r = parseInt(p[0], 10), c = parseInt(p[1], 10);
    if (!守.表たち.some(function (t) { return (r === t.見出し行 || r === t.集計行) && c >= t.c1 && c <= t.c2; })) return false;
    /* ★TABLE-HEAD-B2-2★ 同じ 見出しの 行の 今の 字（書けない 物も 入れる＝同じ 名が 2つに ならない） */
    var 見出したち = null, 頭 = 守.表たち.filter(function (t) { return r === t.見出し行 && c >= t.c1 && c <= t.c2; })[0];
    if (頭) for (見出したち = []; 見出したち.length <= 頭.c2 - 頭.c1;) { var 隣 = sh.data && sh.data[r + ',' + (頭.c1 + 見出したち.length)]; 見出したち.push(隣 ? String(valueOf(隣)) : ''); }
    var sp = 箱の中身(sh, k, val, true), cell = sh.data && sh.data[k];
    return 守.表で書けないか(root.XLSX.utils.encode_cell({ r: r, c: c }), {
      種: sp.消す ? '消す' : (sp.t === 's' && !sp.数なら ? '字' : '他'), 字: String(sp.v), 見出したち: 見出したち,
      定数: !!sp.消す || !(cell && ((typeof cell.f === 'string' && cell.f.charAt(0) === '=') || 溢れのマスか(cell))),   /* ★TABLE-HEAD-B1 R1b★ 式の 答え・溢れは 札に ならない */
      式のまま: !!(opened.ファイルの式 && opened.ファイルの式[sh.name + '|' + k]) && !!cell && typeof cell.f === 'string' && cell.f.charAt(0) === '='
    });
  }
  /** 書けない 表の マスの 鍵（窓・保存の 後の 言葉が 同じ 物を 数える） */
  function 書けない表(sh) {
    var 集め = {};
    changedCells(sh, 集め);
    return 集め.書けない表 || [];
  }
  function 書けない表の数(sheets) {
    return (sheets || []).reduce(function (n, sh) { return n + 書けない表(sh).length; }, 0);
  }
  function 表の印の番地(守) {
    var 出 = [];
    守.表たち.forEach(function (t) {
      [t.見出し行, t.集計行].forEach(function (r) { if (r >= 0) for (var c = t.c1; c <= t.c2; c++) 出.push(r + ',' + c); });
    });
    return 出;
  }
  /** ★R3★ マスを 動かす 所（book.html の 9つ）が 控えを 積んだ 後に 呼ぶ。写す(r,c)＝動いた 先 [r,c]・消えたら null。
      板の 鍵 見出しの印＝{'今の r,c': 'ファイルの r,c'}（中身は 見ない）／0＝追えない。★外へ 投げない★
      ★鍵が 在るかは in で 見る（0 も 値・!鍵 で 見ると 0 が「動いて いない」に 化ける）★ */
  function 見出しの印を動かす(sh, 写す) {
    try {
      var 守 = 表の守り(sh);
      if (!守) return;
      if (守.無い) { sh.見出しの印 = 0; return; }
      if (守.表不明) sh.不明で動いた = 1;   /* ★下の「行が 無い」より 先★ */
      var 番 = 表の印の番地(守);
      if (!番.length) return;
      if ('見出しの印' in sh && !sh.見出しの印) return;
      var 前 = {}, 後 = {};
      if ('見出しの印' in sh) 前 = sh.見出しの印; else 番.forEach(function (k) { 前[k] = k; });
      Object.keys(前).forEach(function (k) {
        var p = k.split(','), q = 写す(parseInt(p[0], 10), parseInt(p[1], 10));
        if (q) 後[q[0] + ',' + q[1]] = 前[k];
      });
      sh.見出しの印 = 後;
    } catch (e) { if (sh) sh.見出しの印 = 0; }
  }
  /** ずれた 表の 断り（無ければ ''）。帯は HTML＝板の 名は 逃がして 返す */
  function ずれた表の断り(sheets) {
    var 出 = [], E = root.XLSX && root.XLSX.utils;
    (sheets || []).forEach(function (sh) {
      var 守 = 表の守り(sh);
      if (!守 || !('見出しの印' in sh)) return;
      var 印 = sh.見出しの印;
      守.表たち.forEach(function (t) {
        var 番 = 表の印の番地({ 表たち: [t] });
        if (番.length && (!印 || 番.some(function (k) { return 印[k] !== k; })))
          出.push(sh.name + '!' + E.encode_cell({ r: t.r1, c: t.c1 }) + ':' + E.encode_cell({ r: t.r2, c: t.c2 }));
      });
    });
    if (!出.length) return '';
    return '表（' + 字を逃がす(出.slice(0, 3).join('・')) + (出.length > 3 ? ' ほか' + (出.length - 3) + 'つ' : '') + '）の 行か 列が ずれて います。この ままでは 正しく 書けません。行・列の 挿入・削除・並べ替えを ↩で 元に 戻して から 書き出して ください';
  }
  function 字を逃がす(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }
  /** ★R4★ 表を 読めない 板で 直した・動かした 物が 在る 時の 1文（無ければ ''）。窓は 逃がして 出す・保存の 後は 字を逃がす */
  function 表不明の窓の行(sheets) {
    var 名 = (sheets || []).filter(function (sh) {
      var 守 = 表の守り(sh);
      if (!守 || !守.表不明) return false;
      return !!sh.不明で動いた || ('見出しの印' in sh && !sh.見出しの印) || Object.keys(changedCells(sh)).length > 0;
    }).map(function (sh) { return sh.name; });
    return 名.length ? '板' + 名.join('・') + ' の 表を 読めません。見出し・集計の 行を 変えたり 行・列の 挿入・削除・並べ替えを して いたら Excel で 開けない ファイルに なります' : '';
  }
  function changedCells(sh, 集め) {
    var out = {}, base = opened.base || {}, 控字 = opened.字の控え || {};
    var data = sh.data || {}, keys = Object.keys(data);
    var 板控 = (opened.控えの板 || {})[sh.name] || {}, 式控 = opened.式の控え || {}, 溢控 = opened.溢れの控え || {};
    /* ★★控えに 在って 今 無い マスも 歩く★★（c0j-a・前は 今の マス だけ＝消した マス・行を 消して 空いた 最後の 行は 前の 値が 黙って 残った） */
    Object.keys(板控).forEach(function (k) { if (!Object.prototype.hasOwnProperty.call(data, k)) keys.push(k); });
    keys.forEach(function (k) {
      var p = k.split(','), r = parseInt(p[0], 10), c = parseInt(p[1], 10);
      if (isNaN(r) || isNaN(c)) return;
      var bk = sh.name + '|' + k;
      /* ★TABLE-HEAD-A R2★ 変わった マスに 入れる 口は ここ 1つ＝表の 見出し・集計で 書けない 物は 入れずに 数える */
      var 入れる = function (値) {
        if (!表に書けないか(sh, k, 値)) out[k] = 値;
        else if (集め) (集め.書けない表 = 集め.書けない表 || []).push(k);
      };
      /* ★c0i-2★ ここから 下で「書かない」と 決まる 新しい 式の 行き先 */
      var 落とす = function (答え) {
        if (!落ちる新式か(sh, k)) return;
        if (落ちる新式を書けるか(sh, k)) 入れる(答え);
        else if (集め) (集め.書けない新式 = 集め.書けない新式 || []).push(k);
      };
      /* ★空は 字の 道より 先に 見る★（c0j-a S-B）＝控えが 値・式なら 消す（'' を 返す）。溢れだった マスは 飛ばす（Excel が 計算し直す） */
      if (今空か(data[k])) {
        var b00 = base[bk];
        if (((b00 !== undefined && b00 !== null && b00 !== '') || 式控[bk]) && !溢控[bk]) 入れる('');
        return;
      }
      var now = valueOf(data[k]);
      var 今字 = 字のマスか(sh.data[k]), 前字 = !!控字[bk];
      if (今字 || 前字) {
        /* ★字が 絡む 時は 字の まま 比べる★（'001'・'1'・' 001'・数 1 は 全部 別物＝Excel と 同じ） */
        var b0 = base[bk];
        /* ★前が 字で 今も 全く 同じ 字なら 変わっていない★（本番前 止め S1・2026-12-18）
             F2＋Enter で 確定すると d字 が 消える＝今字 は 偽。それでも 同じ 字なら 書かない（前は 数 123 で 書いた） */
        if (前字 && typeof now === 'string' && now === String(b0 === undefined || b0 === null ? '' : b0) && !式の上の値か(sh, k)) return 落とす(now);
      } else if (normForCompare(now) === normForCompare(base[bk]) && !式の上の値か(sh, k)) return 落とす(now);  // 変わっていない（★式の 上に 前の 答えと 同じ 値を 打った 時は 書く＝c0j-b K5★）
      if (now === '') return 落とす(now);                            // 答えが 空の 式（空に する 操作は 上で 済み）
      if (今字) { 入れる(now); return; }                             /* ★字の '#..' は 飛ばさない（c2）★ */
      /* ★うちの計算が答えを出せなかったセルは、元のまま置いておく★
         #ERROR や #NAME? を書き込むと、★開ける物を自分で壊す★。
         （実物には うちのエンジンが読めない式がある。読めない物は触らないのが正しい） */
      /* ★★ただし 誤りの 定数の マス（#N/A を 値で 持つ・式でない）は 書く★★（2026-12-17 b1-hozon）
           飛ばすと 並べ替えで 動いた #N/A の 先に ★元の 行の 値が 黙って 残り 同じ 金額が 2行★ に なる。
           ★一覧は lib/ayamari-teisuu.js の 1か所★（無ければ 前の 通り 飛ばす） */
      if (typeof now === 'string' && now.charAt(0) === '#') {
        var AT = root.AyamariTeisuu;
        if (AT && AT.マスか(sh.data[k])) now = AT.字(now);
        else if (!(sh.data[k] && sh.data[k]._元の誤り === now)) {   /* ★一覧の 外は 開いた 時の 誤りの まま 動いた 物だけ 書く★ */
          /* ★c0j-c1 v2 S3★ 式で うちが 答えを 出せない マス＝ファイルの 答えは 古い まま ⇒ 呼ぶ 側（.xlsb）が 印の 門に 数える */
          if (集め && sh.data[k] && typeof sh.data[k].f === 'string' && sh.data[k].f.charAt(0) === '=') (集め.誤りで飛ばした = 集め.誤りで飛ばした || []).push(k);
          return 落とす(now);
        }
      }
      入れる(now);
    });
    return out;
  }
  /** ★そのシートの控えを、今の値で取り直す★
   *  うちの計算エンジンは Excel と答えが違う式がある（実物で771セル）。
   *  それを「客が変えた」と数えると、★うちの間違った答えでファイルを上書きしてしまう★。
   *  ⇒ ★シートを計算する側へ流して計算し直した直後に、控えを取り直す★
   *     こうすると「控え＝うちのエンジンから見た今のファイル」になり、
   *     ★そのあとの違い＝客が触った所★だけになる。 */
  /* ══ ★★2つ目の 引数 `除く`（2026-09-25）★★ ══
       ★★何が 起きて いたか（実測・経営者1 が 数えました）★★
         1マスだけ 打って 「書き出す」を 押すと 窓に ★「この3044か所を直して 書き出す」★
         ⇒★実際に 書き込まれたのは 1個だけ★（2通りで 数えて 1個・式は 0個）
         ⇒★★窓の 数が 嘘でした★★＝お客さんは 怖くて 「やめる」を 押します
       ★★因★★
         上の 断りの 通り、控えは ★「計算し直した 直後」に 取り直す★ 決まりです。
         ⇒★開いた 直後に 計算しなく なった ので 控えが 「本の 値」に なりました★
         ⇒1打ちで 旗が 下り、その後 計算し直すと ★答えが 控えと 違う★
         ⇒★うちの 答えが 全部 「客が 変えた」に 数えられました★
       ★★だから 計算し直した 後は また 取り直します★★
         ＝★但し お客さんが 打った マスは 取り直しては いけません★（打った 事が 消える）
         ＝★`除く` に 「板名|行,列」の 表を 渡すと その マスだけ 残します★
       ★見張り★ tests/mado-no-kazu-to-kaita-kazu-webkit.mjs */
  function rebaseSheet(sh, 除く) {
    if (!opened || !sh) return;
    if (!opened.控えの板) opened.控えの板 = {};
    if (!opened.式の控え) opened.式の控え = {};
    if (!opened.溢れの控え) opened.溢れの控え = {};
    var 板控 = opened.控えの板[sh.name] || (opened.控えの板[sh.name] = {});
    Object.keys(sh.data || {}).forEach(function (k) {
      if (除く && 除く[sh.name + '|' + k]) return;   /* ★お客さんが 打った マス★ */
      opened.base[sh.name + '|' + k] = valueOf(sh.data[k]);
      板控[k] = true;   /* ★c0j-a★ 控えの 板と 式・溢れの 控えも 一緒に 取り直す */
      var 式か = typeof sh.data[k].f === 'string' && sh.data[k].f.charAt(0) === '=';
      if (式か) opened.式の控え[sh.name + '|' + k] = true; else delete opened.式の控え[sh.name + '|' + k];
      if (溢れのマスか(sh.data[k])) opened.溢れの控え[sh.name + '|' + k] = true; else delete opened.溢れの控え[sh.name + '|' + k];
      if (!opened.字の控え) opened.字の控え = {};
      if (字のマスか(sh.data[k])) opened.字の控え[sh.name + '|' + k] = true;   /* ★控えと 一緒に 字かも 取り直す（c2）★ */
      else delete opened.字の控え[sh.name + '|' + k];
    });
  }

  /** ブック全体で1つでも変わったか（★0件なら元のバイト列をそのまま返す★） */
  /* ══ ★★「変わった」に 板が 増えた事も 入れます★★ ══（2026-09-21）
       ★★何が 起きて いたか★★
         `saveOpened()` は 1つも 変わって いなければ
         ★元の バイト列を そのまま 返します★（作り直さないのが 一番 安全・良い 決め）。
         ⇒でも ここが ★元に 在る 板しか 見て いません★でした
           （`indexOf(...) < 0` なら ★飛ばす★）
         ⇒★★板を 足しただけ では 「変わって いない」★★ に なり、
           ★出た ファイルが 元と 1バイトも 同じ★ でした（2026-09-21 実測・sha256 一致）
         ⇒★板を 足す 所を 直しても ここが 通さなければ 出ません★
       ★★記憶「作る道が 2本 在る時は 両方 直せ」の 形です★★
         ＝`saveXlsxLike()` を 直しただけでは 足りませんでした。
       ★消えた 板は ここでは 見て いません★
         ＝★今の 道は 板を 消せません★（消すのは 別の 話） */
  function anyChanged(sheets) {
    for (var i = 0; i < sheets.length; i++) {
      if (opened.sheetNames.indexOf(sheets[i].name) < 0) return true;   /* ★足した 板★ */
      if (Object.keys(changedCells(sheets[i])).length) return true;
    }
    return false;
  }

  /** .xlsx 用に A1 形式へ直す。★式のセルは <v>(答え)をうちの計算結果で埋める★ */
  /* ══ ★★打った 日付・1,234 を Excel と 同じ 数に する 候補★★（2026-12-20 c0h-D v7・紙 sadame_exally_c0h_D_v7）══
       前は 開いた .xlsx に 打った 2026/8/1・1,234 が 字で 書かれ、Excel の SUM が 黙って 飛ばした（お金が 抜ける）。
       ★形は 実Excel COM で 測った 2つだけ★＝日付（通し日 61＝1900/3/1 以上）と 桁区切り（ー ― － を 含まない）。
       ★数に するかは 書く 側（xlsx-edit.js 数ならを当てる）が ファイルの 本当の 書式で 決める★＝ここは 候補を 渡すだけ。
       返す 物：null＝候補で ない／{失敗:true}＝道具が 無い・投げた（数えて 帯で 言う）／{n, 形, 書式} */
  function 数ならの値(v) {
    var s = String(v);
    if (!/[0-9０-９]/.test(s) || !/[\/\-,，]/.test(s)) return null;   /* ★日付・桁区切りの 形で ない 字は 見ない★ */
    try {
      var G = root.GridXlsx, T = root.TypedValue;
      if (!G || !T || typeof G.asValue !== 'function' || typeof G.dateFmtFor !== 'function' || typeof T.parseTyped !== 'function') return { 失敗: true };
      var df = G.dateFmtFor(s);
      if (df) {
        var n = G.asValue(s);
        return (typeof n === 'number' && isFinite(n) && n >= 61) ? { n: n, 形: 'date', 書式: df } : null;   /* ★1900/2/29 以前は 字（D2）★ */
      }
      if (/[ー―－]/.test(s)) return null;   /* ★ー１２３ は Excel では 字（m9）★ */
      var tv = T.parseTyped(s);
      return (tv && tv.grouped && typeof tv.num === 'number' && isFinite(tv.num)) ? { n: tv.num, 形: 'grouped', 書式: tv.numFmt || '#,##0' } : null;
    } catch (e) { return { 失敗: true }; }
  }
  /** この マスに 書く 箱（{消す}／{v,t,数なら}）＝書き手（collectValues）と 表の 門（表の箱）が 同じ 物を 見る */
  function 箱の中身(sh, k, val, 元の板) {
    /* ★消した マス（''）は 一番 先★（c0j-a S-B）＝字の 道で {v:'',t:'s'} に しない */
    if (val === '' && 今空か(sh.data[k])) { return { 消す: true }; }
    /* ★字の マスは 先に 見る★＝字の まま t:'s'（'001' を 数 1・字の '#N/A' を 誤りに しない・2026-12-18 c2） */
    if (字のマスか(sh.data[k])) {
      return { v: String(val), t: 's' };
    }
    /* ★有限の 数だけ 数で 書く★（2026-12-18 c0a-xlsx）＝<v>Infinity</v> は Excel が 開けない ファイル（COM o2.ps1） */
    var num = typeof val === 'number' ? (isFinite(val) ? val : null)
      : (val !== '' && isFinite(Number(val)) ? Number(val) : null);
    /* ★誤りの 定数は Excel の 誤りとして 書く★（t:'e'・字で 書くと 開き直した 時に 合計へ 入らない） */
    var c9 = sh.data[k], 字の式 = !!c9 && c9.d字 && typeof c9.f === 'string' && c9.f.charAt(0) === '=';   /* ★c0i-2★ 答えが 字の '#N/A' の 式は 字 */
    var 誤り = 字の式 ? null : (root.AyamariTeisuu && root.AyamariTeisuu.字(val)) ||
      (sh.data[k] && sh.data[k]._元の誤り === val ? val : null);   /* ★一覧の 外（#GETTING_DATA 等）も 元の 誤りの 字で t="e"★ */
    /* ★有限で ない 物（c0a-xlsx）★ 式の 数の 答え・数の マス ⇒ Excel の #NUM!（桁あふれの 答え）。
         打った 字・答えが 字の 式（d字）の 'Infinity' '1e400' ⇒ 字の まま（Excel も 字） */
    if (!誤り && 非有限か(val)) {
      var c0 = sh.data[k] || {}, 式 = typeof c0.f === 'string' && c0.f.charAt(0) === '=';
      if ((式 && !c0.d字) || typeof val === 'number') 誤り = '#NUM!';
    }
    var sp0 = 誤り ? { v: 誤り, t: 'e' } : (num !== null ? { v: num, t: 'n' } : { v: String(val), t: 's' });
    /* ★c0h-D W2★ 字に なる 物だけ・元の 板だけ（足した 板は 今日の まま）・式／溢れで ない。
         ★画面の 書式では 絞らない★（v7.1・12-20 席37）＝空いた マスに 打つと 画面が 自動で yyyy/m/d・#,##0 を 付ける（WebKit 実測 gd/run.txt 0,3）
         ので 絞ると 一番 多い 道が 黙って 字の まま。ファイルの 書式・画面の 書式の 食い違いは 書く 側（数ならを当てる）が 見て 数える */
    if (元の板 && sp0.t === 's') {
      var c3 = sh.data[k] || {};
      var 式3 = typeof c3.f === 'string' && c3.f.charAt(0) === '=';
      if (!式3 && !溢れのマスか(c3)) {
        var 候補 = 数ならの値(val);
        if (候補) sp0.数なら = 候補;
      }
    }
    return sp0;
  }
  function collectValues(sh, opts) {
    var cells = {}, X = root.XLSX, ch = changedCells(sh), 元の板 = !!(opts && opts.元の板);
    Object.keys(ch).forEach(function (k) {
      var p = k.split(',');
      cells[X.utils.encode_cell({ r: parseInt(p[0], 10), c: parseInt(p[1], 10) })] = 箱の中身(sh, k, ch[k], 元の板);
    });
    /* ★c0h v2★ 画面の 表示形式を 添える（書くのは ファイルの 書式が 標準の マスだけ＝xlsx-edit.js 書式のs） */
    Object.keys(cells).forEach(function (a1) {
      var sp = cells[a1];
      if (!sp || sp.消す) return;
      var rc = X.utils.decode_cell(a1), c2 = sh.data[rc.r + ',' + rc.c];
      if (c2 && typeof c2.numFmt === 'string' && c2.numFmt !== '' && c2.numFmt.toLowerCase() !== 'general') sp.書式 = c2.numFmt;
    });
    /* ★式の 答え・溢れの マスに 印★（c0j-a3）＝共有の 式の 元・配列の 中で 書かなかった 時に 数えない（Excel が 開いた 時に 計算し直す＝客の 打った 物は 失って いない） */
    Object.keys(ch).forEach(function (k) {
      var c1 = sh.data[k], a1 = X.utils.encode_cell({ r: parseInt(k.split(',')[0], 10), c: parseInt(k.split(',')[1], 10) });
      if (cells[a1] && !cells[a1].消す && c1 && ((typeof c1.f === 'string' && c1.f.charAt(0) === '=') || 溢れのマスか(c1))) {
        cells[a1].答え = true;
        if (溢れのマスか(c1)) cells[a1].溢れ = true;   /* ★c0g §3★ ファイルに 無い 溢れ先は 足さない（定数を 置くと Excel で #SPILL!） */
      }
      /* ★式の 上に 打った 値は 式を 外す★（c0j-b §3・字の 道も 同じ） */
      else if (cells[a1] && !cells[a1].消す && 式の上の値か(sh, k)) cells[a1].式を外す = true;
      /* ★c0i A§1★ 印が 真の マスだけ 式（canon）を 添える。溢れ・消す には 付けない */
      var sp9 = cells[a1];
      if (sp9 && !sp9.消す && !sp9.溢れ && !sp9.式を外す) {
        var 式9 = c0iの式(sh, k);
        if (式9 !== null) sp9.式 = 式9;
      }
    });
    return cells;
  }

  /** .xlsx / .xlsm を直して返す */
  function saveXlsxLike(sheets) {
    return root.XlsxEdit.open(opened.bytes).then(function (book) {
      名を合わせる(book, opened.sheetNames, opened.sheetIds);   /* ★SHEETNAME R2★ */
      book.書いた数 = book.書いた数 || 0;   /* ★SHEETNAME R3★ 何も 書かない 保存は 0（total に 逃げない） */
      /* ★c0h v2 §3★ styles を 先に 読む（板を足す・setValues の 前） */
      var chain = typeof root.XlsxEdit.書式を読む === 'function' ? root.XlsxEdit.書式を読む(book) : Promise.resolve();
      /* ★★うちで 足した 板も 書き出します★★（2026-09-21）
           司さん「★全部 保存しろや、断る 理由が なんか あるんか★」（ア）
           ★前は ここで 「元に無いシートは触らない」と 返して いました★
           ⇒`lib/hairanai.js` が 「入りません」と 数えて 言う 物の 因
           ⇒★「出来ない から」では ありません★＝足りないのは 口 だけ でした
         ★★足す 順に 気を 付けます★★
           ★先に 板を 足してから 値を 入れます★＝足す 前に 値を 入れると 行き先が 無い
         ★★元の 板の 値は 今まで 通り★★＝★触って いない 部品は 1バイトも 変わりません★
           （2026-09-21 実測 … 部品 14本 ⇒ 15本／★減った 0本★／
             変わった 3本＝[Content_Types].xml・rels・workbook.xml だけ／
             ★判子も 飾りも 入った 11本は 中身が 同じ★） */
      sheets.forEach(function (sh) {
        if (opened.sheetNames.indexOf(sh.name) >= 0) return;    // 元に在る板は 下で 直す
        if (typeof root.XlsxEdit.板を足す !== 'function') return;
        chain = chain.then(function () {
          var 足す値 = collectValues(sh);
          Object.keys(足す値).forEach(function (a) { if (足す値[a] && 足す値[a].消す) delete 足す値[a]; });   /* ★新しい 板に 消す 物は 無い（c0j-a）★ */
          root.XlsxEdit.板を足す(book, sh.name, 足す値);
          book.書いた数 = (book.書いた数 || 0) + Object.keys(足す値).length;   /* ★足した 板に 渡した 数も 書いた 数（xlsb と 同じ 数え方）★ */
        });
      });
      sheets.forEach(function (sh) {
        if (opened.sheetNames.indexOf(sh.name) < 0) return;      // 足した 板は 上で 入れた
        chain = chain.then(function () {
          /* ★c0g v5.1 §1★ ファイルに 無い マスを 足して よいのは 客が 打った 箱が その まま 在る マスだけ（他は 声を 出して 止める） */
          var 値 = collectValues(sh, { 元の板: true });
          if (!Object.keys(値).length) return;   /* ★SHEETNAME R3★ 書く 物が 無い 板は 開かない（名が 引けない 板で 保存ごと 断らない） */
          return root.XlsxEdit.setValues(book, sh.name, 値, { 足してよい: function (a1) { return 打った箱か(sh, a1); } });
        });
      });
      return chain.then(function () { return root.XlsxEdit.save(book); }).then(function (出) {
        /* ★本当に 書いた 数と 守りで 書けなかった 数を 添える★（c0j-a S6・前は 直した 数を 書いた 数と 言った） */
        if (出 && typeof 出 === 'object') {
          if (typeof book.書いた数 === 'number') 出.書いた数 = book.書いた数;
          出.消せなかった数 = (book.書けなかった || []).length;
          出.書式を書いた数 = book.書式を書いた数 || 0;   /* ★c0h v2 §4★ 別の 欄（消せなかった 数に 混ぜない） */
          出.書式を書けなかった数 = (book.書式を書けなかった || []).length;
          出.型を直せなかった数 = (book.型を直せなかった || []).length;   /* ★c0h-D W5★ 日付・1,234 を 数に 直せず 字で 書いた 数 */
          出.式を書いた数 = book.式を書いた数 || 0;           /* ★c0i A§4★ */
          出.c0i守り数 = (book.c0i守り || []).length;
          出.式を書けなかった数 = 書けない新式の数(sheets);   /* ★c0i-2 R4★ */
          出.表を書けなかった数 = 書けない表の数(sheets);   /* ★TABLE-HEAD-A R4★ */
          出.表不明の文 = 表不明の窓の行(sheets);
          書式の数えを添える(出, sheets, { kind: 'xlsx',
            書いた所: 組にする(book.書式を書いた所, function (x) { return x; }),
            書けなかった所: 組にする(book.書式を書けなかった, function (x) { return x.sheet + '|' + x.addr; }) });
        }
        return 出;
      });
    });
  }

  /** .xlsb を直して返す（★歩けなければ断る★） */
  function saveXlsb(sheets) {
    var Z = root.ZipSurgeon, E = root.XlsbEdit, X = root.XLSX;
    var zip = Z.read(opened.bytes);
    // シート名 → 部品名（workbook.bin を読まずに、開いた時の並びで対応させる）
    var parts = zip.names().filter(function (n) { return /^xl\/worksheets\/sheet\d+\.bin$/.test(n); })
      .sort(function (a, b) {
        return parseInt(a.replace(/\D+/g, ''), 10) - parseInt(b.replace(/\D+/g, ''), 10);
      });
    var chain = Promise.resolve(), touched = [];
    var 触れなかった数 = 0;   /* ★答えが 字の 式（記録 8）＝触れない マスの 数★ */
    /* ★★有限で ない 数（Infinity 等）は .xlsb に 書きません★★（2026-12-19 c0a-xlsb・紙 sadame_exally_c0a_xlsb_v8 v9.1）
         ＝前は Number(val) を そのまま 送り ★式の 答え・実数の マス・足した 板に Infinity★ が 入り 誰も 言わなかった
         式数＝★ファイルの 記録★が 式の マス（本の .f は 見ない）／値数＝それ 以外
         書いた数＝★本当に 書いた マス★（editSheet done ＋ 足した ＋ 足した 板に 渡した 数） */
    var 非有限式数 = 0, 書けない値数 = 0, 書いた数 = 0;
    /* ★★書かなかった 変わった 鍵は 全部 数える★★（2026-12-20 c0j-c1 §4・v2 S3）＝字・''・式の 上・うちが 答えを 出せない 式
         ＝書かない マスの 値で うちが 計算した 下の 答えが ファイルに 入る ⇒ 開いたら 全部 計算しろの 印を 立てる 門に 入れる */
    var 飛ばした数 = 0, 式の上数 = 0;
    /* ══ ★★うちで 足した 板も 書き出します★★ ══（2026-09-22）
         司さん「★全部 保存しろや★」（ア）＝★司さんの 実物は この 形★
         `.xlsx` の 側は 2026-09-21 に 直しました。こちらは ★別の 道★
           ＝`workbook.bin` も `sheetN.bin` も 2進
         ★★実Excel で 数えて もらいました★★（経営者1・2026-09-22・★赤 0件★）
           `Open` が ★投げない★ ／ 判子 1つ そのまま ／
           ★溢れが 3組 とも 生きて いる★ ／ 元の 板の 値 19マス とも 同じ
         ★★数しか 書けません★★
           ＝字の マスは `sharedStrings.bin` を 指します
           ＝足すと ★元の 板が 指す 番号が ずれる 恐れ★
           ⇒★字の マスは 「入りません」と 言い続けます★（`lib/hairanai.js`）
         ★`xl/metadata.bin` は 1バイトも 触りません★（★触ると 溢れが 壊れます★） */
    if (typeof E.xlsb板を足す === 'function') {
      var 見本 = null;
      sheets.forEach(function (sh) {
        if (opened.sheetNames.indexOf(sh.name) >= 0) return;   /* 元に 在る 板は 下で 直す */
        chain = chain.then(function () {
          /* ★見え方と 行の 頭を 元の 板から 写す為に 1枚目を 見本に します★
             ＝★当て推量で 作らない★ */
          var 先 = 見本 ? Promise.resolve(見本) : zip.bytes(parts[0]).then(function (b0) {
            var r0 = E.parse(b0 instanceof Uint8Array ? b0 : new Uint8Array(b0), E.SHAPE.sheet);
            見本 = r0.ok ? r0.recs : [];
            return 見本;
          });
          return 先.then(function (み) {
            var 数だけ = {}, ch = changedCells(sh);
            Object.keys(ch).forEach(function (k) {
              var p2 = k.split(','), val = ch[k];
              if (字のマスか(sh.data[k]) || (typeof val !== 'number' && (val === '' || isNaN(Number(val))))) { 飛ばした数++; return; }   /* ★字の マスは 数で 書かない（c2）★・数える（c0j-c1 §4） */
              if (非有限か(val)) {
                /* ★書かない★。lib/hairanai.js が もう 言った 物（字の マス・v が 数で ない 字）は 数えない（同じ 線＝hairanai.js の 足した 板） */
                var v0 = sh.data[k] && sh.data[k].v;
                if (!(typeof v0 === 'string' && v0 !== '' && isNaN(Number(v0)))) 書けない値数++;
                return;
              }
              数だけ[X.utils.encode_cell({ r: parseInt(p2[0], 10), c: parseInt(p2[1], 10) })] =
                { v: Number(val), t: 'n' };
            });
            書いた数 += Object.keys(数だけ).length;
            return E.xlsb板を足す(zip, み, sh.name, 数だけ).then(function (足) {
              touched.push(足.部品);
            });
          });
        });
      });
    }
    sheets.forEach(function (sh) {
      var i = opened.sheetNames.indexOf(sh.name);
      if (i < 0 || !parts[i]) return;
      chain = chain.then(function () {
        return zip.bytes(parts[i]).then(function (bin) {
          var 集め = {}, cells = {}, ch = changedCells(sh, 集め), 見る = [], 値の鍵 = {};
          飛ばした数 += (集め.誤りで飛ばした || []).length;
          Object.keys(ch).forEach(function (k) {
            var val = ch[k];
            /* ★字の マス（'001' 等）は 数に 見えても 数で 書かない★（2026-12-18 c2）＝書けない 物は lib/hairanai.js が 数えて 言う */
            if (字のマスか(sh.data[k]) || (typeof val !== 'number' && (val === '' || isNaN(Number(val))))) { 飛ばした数++; return; }  // 数だけ扱う
            if (非有限か(val)) { 見る.push(k); return; }   /* ★書かない・ファイルの 記録で 分ける（c0a-xlsb）★ */
            cells[k] = Number(val);
            if (値の鍵か(sh, k, val)) 値の鍵[k] = true;   /* ★c0j-c1★ 式の 記録なら editSheet が 書かない */
          });
          if (!Object.keys(cells).length && !見る.length) return;
          var ed = E.editSheet(bin, cells, 見る, 値の鍵);
          式の上数 += (ed.式の上 || []).length; 飛ばした数 += (ed.式の上 || []).length;
          if (!ed.ok) throw new Error('このファイルは直せません（' + sh.name + '：' + ed.why + '）');
          (ed.非有限 || []).forEach(function (x) { if (x.式) 非有限式数++; else 書けない値数++; });
          書けない値数 += (ed.書かなかった || []).length;
          書いた数 += (ed.done || []).length + (ed.足した || []).length;
          if (!Object.keys(cells).length) return;   /* ★1つも 書かない 板は 差し替えない★ */
          /* ★c0j-c1 v2 S2★ 式の 上 だけ（何も 書かず 触れなかった も 無い）板も 差し替えない＝ファイルは 元の まま */
          if (!(ed.done || []).length && !(ed.足した || []).length && !(ed.触れなかった || []).length) return;
          /* ★★答えが 字の 式（記録 8）は 触れません★★（2026-09-25）
               ＝★前は ここで 本 1冊 まるごと 出ませんでした★
               ＝実測（経営者1・お客さんの 道）･･･ ★入力値を 1つ 直すと 書き出せない★
                 帯 ･･･「この数式セルの答えの形は まだ直せません（記録 8）」
                 ⇒★本番と 同じ 木でも 同じ＝元から です★
               ⇒★今は 触らずに 数えて 先へ 進みます★
               ⇒★★触れなかった 物が 在れば 下で 「開いたら 全部 計算しろ」の 印を 立てます★★ */
          if (ed.触れなかった && ed.触れなかった.length) {
            触れなかった数 += ed.触れなかった.length;
          }
          zip.replace(parts[i], ed.bytes);
          touched.push(parts[i]);
        });
      });
    });
    return chain.then(function () {
      /* ★触れなかった 数も 呼ぶ 側へ 渡します★＝★お客さんに 言う 為★ */
      var 印 = false;
      function 数を添える(出) {
        if (出 && typeof 出 === 'object' && !(出 instanceof Uint8Array)) {
          出.触れなかった数 = 触れなかった数;
          出.非有限式数 = 非有限式数; 出.書けない値数 = 書けない値数; 出.書いた数 = 書いた数; 出.印 = 印;
          出.飛ばした数 = 飛ばした数; 出.式の上数 = 式の上数; 出.変えた = touched.length > 0;   /* ★c0j-c1 v2 S1★ 帯の 言葉は 数で 決める */
          書式の数えを添える(出, sheets, { kind: 'xlsb' });   /* ★c0h-L★ xlsb は 書式を 書かない */
        }
        return 出;
      }
      if (!touched.length && 非有限式数 + 書けない値数 === 0) return Promise.resolve(zip.build()).then(数を添える);
      /* ══ ★★触れなかった 式が 在れば 実Excel に 計算し直させます★★ ══（2026-09-25）
           ＝★触れなかった マスの 答えは 古いまま 残ります★
           ⇒★印を 立てて おけば 開いた 時に 直ります★
           ＝印は `workbook.bin` の 記録157 の 26バイト目 ビット0
           ＝★経営者1 が 実Excel で 7冊 作って 決めた 所★（読む 側は `lib/xlsb-jitai.js`）
           ★立てられない 時は 黙って 進みます★＝★本が 出ない より 良い★
             ⇒但し ★何個 触れなかったかは 下で 言います★ */
      /* ★何個 触れなかったかを 声に 出します★＝★後から 数えられる ように★
         （見張りが この 声を 読んで 「印を 立てるべきか」を 決めます） */
      if (root.console) {
        root.console.log('[Exally] 触れなかった 式 ' + 触れなかった数 + '個'
          + '（答えが 字の 式＝記録8 は 書き換えられません）');
        root.console.log('[Exally] 書けない 数（Infinity 等） 式 ' + 非有限式数 + '個・値 ' + 書けない値数 + '個');
        root.console.log('[Exally] 書かなかった 変わった マス ' + 飛ばした数 + '個（字の 答え・数で ない 値・式の 上 ＝ 印の 門に 入る）');   /* ★c0j-c1 §4★ 見張り（naoshite-hozon-webkit）が 印を 見る 時に 数える */
      }
      var 印を立てる = Promise.resolve();
      /* ★書けなかった 値も 印を 立てる★（c0a-xlsb）＝ファイルに 残る 古い 値を 見る 式は 計算し直しが 要る
         ★印は 立てる 関数の 答えで 決める★（workbook.bin が 差し替わったか では 見ない＝足した 板でも 差し替わる） */
      if (触れなかった数 + 非有限式数 + 書けない値数 + 飛ばした数 > 0 && typeof E.全部計算の印を立てる === 'function') {
        var wbName = zip.names().filter(function (n) { return /^xl[/]workbook[.]bin$/.test(n); })[0];
        if (wbName) {
          印を立てる = zip.bytes(wbName).then(function (wbb) {
            var 出 = E.全部計算の印を立てる(wbb instanceof Uint8Array ? wbb : new Uint8Array(wbb));
            if (出 && 出.ok && 出.bytes) { zip.replace(wbName, 出.bytes); touched.push(wbName); 印 = true; }
          }).catch(function () { /* ★立てられなくても 本は 出します★ */ 印 = false; });
        }
      }
      return 印を立てる.then(function () {
      /* ★binaryIndex は「何バイト目に何がある」の索引。長さが変わると嘘になるので外す。
         ★部品を消すだけでは足りない。rels と [Content_Types].xml の参照も外す★ */
      return zip.text('[Content_Types].xml').then(function (ct) {
        var relsNames = zip.names().filter(function (n) { return /worksheets\/_rels\/sheet\d+\.bin\.rels$/.test(n); });
        var got = {}, c2 = Promise.resolve();
        relsNames.forEach(function (n) { c2 = c2.then(function () { return zip.text(n).then(function (t) { got[n] = t; }); }); });
        return c2.then(function () {
          var r = E.dropBinaryIndex(zip, ct, got);
          zip.replaceText('[Content_Types].xml', r.contentTypes);
          Object.keys(r.rels).forEach(function (n) { zip.replaceText(n, r.rels[n]); });
          return Promise.resolve(zip.build()).then(数を添える);
        });
      });
      });
    });
  }

  /* ══ ★★書き出した 後の 帯の 言葉★★ ══（2026-12-19 c0a-xlsb）＝book.html が 使う（ここで 試験 できる 様に 純な 関数）
       書いた数＝xlsb は 本当に 書いた 数（res.書いた数）・他は 直した 数（total）
       言う 事は ★印が 本当に 立ったか★ で 分ける */
  /* ══ ★c0h-L★ 書式の 変更が ファイルに 入らない 数（紙 sadame_exally_c0h_L_v2_2026-12-20）══
       FMT_KEYS＝book.html fillFromEdge と 同じ 1つの 一覧（§2）。書式の外の鍵＝書式のキー（book.html）にだけ 在る 物も 印に 入れる */
  var FMT_KEYS = ['numFmt', 'bold', 'italic', 'underline', 'strike', 'align', 'color', 'bgColor', 'wrap', 'indent', 'fontSize', 'border', 'fontName', '向き'];
  var 書式の外の鍵 = ['bg', 'valign', 'borderTop', 'borderBottom', 'borderLeft', 'borderRight'];
  function 線が無いか(x) {
    if (x === undefined || x === null || x === '' || x === 0 || x === false || x === 'none' || x === '0') return true;
    if (typeof x === 'object') { var st = x.style; return Object.keys(x).length === 0 || st === 0 || st === 'none' || st === '' || st === undefined && x.color === undefined; }
    return false;
  }
  /** §3 正規化した 書式（物）。無ければ {} */
  function 書式の形(cell, 板) {
    var o = {};
    if (!cell || typeof cell !== 'object') return o;
    var 鍵 = FMT_KEYS.concat(書式の外の鍵);
    for (var i = 0; i < 鍵.length; i++) {
      var k = 鍵[i], x = cell[k];
      if (x === undefined || x === null || x === false || x === '') continue;
      if (k === 'numFmt') { if (String(x).toLowerCase() === 'general' || cell._自動書式 === true) continue; }
      if (k === 'border' || /^border[A-Z]/.test(k)) {
        if (typeof x === 'object') {
          var b = {};
          Object.keys(x).sort().forEach(function (sd) { if (!線が無いか(x[sd])) b[sd] = x[sd]; });
          if (!Object.keys(b).length) continue;
          x = b;
        } else if (線が無いか(x)) continue;
      }
      if (k === 'color' || k === 'bgColor' || k === 'bg') x = String(x).toLowerCase();
      if (k === 'fontSize' && +x === +((板 && 板.既定の字大) || 11)) continue;
      if (k === 'fontName' && 板 && 板.既定の字体名 && x === 板.既定の字体名) continue;
      o[k] = x;
    }
    return o;
  }
  function 並べた字(x) {
    if (x === null || typeof x !== 'object') return JSON.stringify(x);
    return '{' + Object.keys(x).sort().map(function (k) { return JSON.stringify(k) + ':' + 並べた字(x[k]); }).join(',') + '}';
  }
  function 書式の印(cell, 板) { var o = 書式の形(cell, 板); return Object.keys(o).length ? 並べた字(o) : ''; }
  function 書式の控えを取る(grids) {
    try {
      var 控 = {};
      (grids || []).forEach(function (g) {
        var 板控 = 控[g.name] = {};
        Object.keys((g && g.data) || {}).forEach(function (k) { var s = 書式の印(g.data[k], g); if (s) 板控[k] = s; });
      });
      return 控;
    } catch (e) { return null; }
  }
  /** ★§5 §6★ A＝書式の 変更で ファイルに 入らない マス／B＝打った 時に 自動で 付いた 表示形式を 書けない マス
      opt.kind 'xlsx'|'xlsb'／opt.前＝保存の 前（窓）＝表示形式だけの 違いは 書けるかも＝数えない（xlsb は 書けないので 数える）
      opt.書いた所・書けなかった所＝'板|A1' の 物。★投げる 時は 投げる★（呼ぶ 側が「数えられません」と 言う・0に しない） */
  function 書式の変更を数える(sheets, opt) {
    opt = opt || {};
    if (!opened || !opened.書式の控え) throw new Error('書式の 控えが ありません');
    var 控 = opened.書式の控え, X = root.XLSX, A = 0, B = 0;
    var 書いた所 = opt.書いた所 || {}, 書けなかった所 = opt.書けなかった所 || {}, xlsb = opt.kind === 'xlsb';
    (sheets || []).forEach(function (sh) {
      var 板控 = 控[sh.name] || {}, data = sh.data || {}, 見た = {};
      var 鍵 = Object.keys(data).concat(Object.keys(板控));
      for (var i = 0; i < 鍵.length; i++) {
        var k = 鍵[i];
        if (見た[k]) continue; 見た[k] = true;
        var 今 = 書式の印(data[k], sh), 前 = 板控[k] || '';
        if (今 === 前) continue;
        var 今o = 書式の形(data[k], sh), 前o = 前 ? JSON.parse(前) : {};
        delete 今o.numFmt; delete 前o.numFmt;
        if (並べた字(今o) === 並べた字(前o)) {   /* 表示形式だけの 違い */
          if (opt.前 && !xlsb) continue;
          var p = k.split(','), a1 = X.utils.encode_cell({ r: +p[0], c: +p[1] });
          if (書いた所[sh.name + '|' + a1]) continue;
        }
        A++;
      }
      if (opt.前) return;
      var ch = changedCells(sh);
      Object.keys(ch).forEach(function (k) {
        var c = data[k];
        if (ch[k] === '' || !c || c._自動書式 !== true || !c.numFmt || String(c.numFmt).toLowerCase() === 'general') return;
        if (xlsb) { B++; return; }
        var p = k.split(','), a1 = X.utils.encode_cell({ r: +p[0], c: +p[1] });
        if (書けなかった所[sh.name + '|' + a1]) B++;
      });
    });
    return { A: A, B: B };
  }
  /** 保存の 答えに A・B を 添える（★数えが 投げたら 書式を数えられなかった＝true★・保存は 続ける §10） */
  function 書式の数えを添える(出, sheets, opt) {
    if (!出 || typeof 出 !== 'object') return 出;
    try {
      var n = 書式の変更を数える(sheets, opt);
      出.書式が入らない数 = n.A; 出.表示形式を書けない数 = n.B;
    } catch (e) { 出.書式を数えられなかった = true; }
    return 出;
  }
  function 組にする(list, f) { var o = {}; (list || []).forEach(function (x) { o[f(x)] = true; }); return o; }
  /** §7 言葉は ここ 1か所（帯・何も変えない 時・窓） */
  function 書式の句(r) {
    r = r || {};
    var 句 = [];
    if (r.書式を数えられなかった) { 句.push('書式の 変更を 数えられませんでした（保存されて いない かも しれません）'); return 句; }
    if (r.書式が入らない数 > 0) 句.push(r.書式が入らない数 + 'か所の 書式（表示形式・太字・色・罫線など）の 変更は この ファイルに 保存できません');
    if (r.表示形式を書けない数 > 0) 句.push(r.表示形式を書けない数 + 'か所は 打った 日付・%などの 表示形式を 書けません（Excel では ファイルの 表示形式で 出ます）');
    return 句;
  }
  /** §8 窓の 1行（保存の 前）。数えが 投げたら その 旨（黙って 落とさない） */
  function 書式の窓の行(sheets) {
    var n;
    try { n = 書式の変更を数える(sheets, { kind: opened && opened.kind, 前: true }); }
    catch (e) { return '書式の 変更を 数えられませんでした'; }
    return n.A > 0 ? n.A + 'か所の 書式（太字・色・罫線など）の 変更は 入りません' : '';
  }
  /* ★c0i-2 R4★ 書けなかった 新しい 式（保存の 後の 言葉は ここ 1か所） */
  function 書けない式の句(r) {
    var n = (r && r.式を書けなかった数) || 0, 表 = (r && r.表を書けなかった数) || 0;
    var 句 = n ? [n + '個の 式は 書けませんでした（ファイルは 前の 値か 空きの まま）'] : [];
    /* ★TABLE-HEAD-A R4★ */
    if (表) 句.push(表 + 'か所は 表の 見出し・集計の 行なので 書けません（ファイルは 前の まま。それを 見る 式は Excel で 前の 値から 計算し直されます）');
    if (r && r.表不明の文) 句.push(字を逃がす(r.表不明の文));
    return 句;
  }
  /** §9 何も 変えない 道の 言葉 */
  function 変えない時の言葉(r) {
    var 句 = 書式の句(r), 式句 = 書けない式の句(r);
    if (式句.length) {
      var 全 = 式句.concat(句);
      return { 文: '<span class="toast-h">変える 値は ありません</span>元のまま 書き出しました。'
        + 全.map(function (x) { return '<span class="toast-n">' + x + '</span>'; }).join(''),
        ms: 5000 + 3000 * 全.length, 種: 'warn', 書式: 句.length > 0, 式: r.式を書けなかった数 || 0, 表: r.表を書けなかった数 || 0 };
    }
    if (!句.length) return { 文: '<span class="toast-h">変える所はありません</span>元のまま書き出しました（1バイトも変えていません）', ms: 4000, 種: '', 書式: false };
    var 文 = r.書式を数えられなかった
      ? '<span class="toast-h">変える 値は ありません</span>元のまま 書き出しました。<span class="toast-n">' + 句[0] + '</span>'
      : '<span class="toast-h">変える 値は ありません</span>元のまま 書き出しました。<span class="toast-n">' + r.書式が入らない数 + 'か所の 書式の 変更は この ファイルに 保存できません</span>';
    return { 文: 文, ms: 5000 + 3000 * 句.length, 種: 'warn', 書式: true };
  }

  function 保存の言葉(res, total) {
    var r = res || {};
    var 書いた = typeof r.書いた数 === 'number' ? r.書いた数 : total;
    var 印 = !!r.印, 句 = [];
    var 触れず = r.触れなかった数 || 0, 式数 = r.非有限式数 || 0, 値数 = r.書けない値数 || 0, 守り数 = r.消せなかった数 || 0;
    if (触れず) 句.push(触れず + 'か所は 形が 違う ので 触って いません（答えが 字の 式）。'
      + (印 ? 'Excel で 開くと 直ります（開いたら 計算する 印を 立てました）' : 'Excel で 開いて Ctrl+Alt+F9 で 計算し直して ください'));
    if (式数) 句.push(印
      ? 式数 + 'か所は 式の 答えが Infinity など＝書けません。Excel で 開くと 計算し直します（開いたら 計算する 印を 立てました）'
      : 式数 + 'か所は 式の 答えが Infinity など＝書けず、古い 答えが 残って います。Excel で 開いて Ctrl+Alt+F9 で 計算し直して ください');
    if (値数) 句.push(値数 + 'か所は Infinity など＝書けません（ファイルは 前の 値・空きの まま。'
      + (印 ? 'それを 見る 式は Excel で 開くと 計算し直します）' : 'それを 見る 式の 答えは 古い まま。Excel で Ctrl+Alt+F9）'));
    /* ★共有の 式の 元・配列の 式の 中は 書かない（Excel が 開けない／Excel 自身も 断る）＝数えて 言う★（c0j-a3） */
    /* ★c0j-c1★ 式の マスに 打った 数（.xlsb は 書かない＝式の まま） */
    var 式上 = r.式の上数 || 0;
    if (式上) 句.push(式上 + 'か所は 式の マスなので 打った 値を 書けません（式の まま。Excel で 開くと 式の 答えに 戻ります）');
    /* ★c0j-c1 v2 S1★ 書かなかった マスが 在り ファイルを 変えたのに 印が 立たなかった＝他の 句が Ctrl+Alt+F9 を 言って いない 時だけ */
    if ((r.飛ばした数 || 0) > 0 && r.変えた && !印 && 触れず + 式数 + 値数 === 0)
      句.push('開いた 時に 計算し直す 印を 立てられません。Excel で 開いて Ctrl+Alt+F9 で 計算し直して ください');
    if (守り数) 句.push(守り数 + 'か所は 共有の式の元・配列の式の中なので 書けません（ファイルは 前の まま）');
    /* ★c0h v2 §4★ 表示形式 */
    var 書式数 = r.書式を書いた数 || 0, 書式不可 = r.書式を書けなかった数 || 0;
    /* ★c0h-L §7★ c0h の 文は 置き換えた（書けなかった 表示形式は A か B に 入る・二重に 言わない） */
    var 書式句 = 書式の句(r);
    句 = 句.concat(書式句);
    /* ★c0h-D W5★ 日付・1,234 を 数に 直せず 字で 書いた（Excel の 合計に 入らない）＝黙らない */
    var 型数 = r.型を直せなかった数 || 0;
    if (型数) 句.push(型数 + 'か所は 数・日付に 直せず 字で 書きました（Excel で 打ち直して下さい）');
    /* ★c0i A§4★ ファイルに 式の 無かった 所に 打った 式 */
    var 式書数 = r.式を書いた数 || 0, c0i守数 = r.c0i守り数 || 0;
    if (式書数) 句.push(式書数 + ' 個は 式のまま 書きました');
    var 式句 = 書けない式の句(r);
    句 = 句.concat(式句);
    if (c0i守数) 句.push(c0i守数 + ' 個は 配列・表の 範囲の 中なので 答えだけ 書きました');
    var 尾 = 書式数 > 0 ? '値と 表示形式（' + 書式数 + 'か所）を 書き換えました。' : (式書数 > 0 ? '値と 式を 書き換えました。' : '値だけ書き換えました。');
    var 頭 = 書いた > 0 ? 書いた + 'か所 直して 書き出しました' : '書き出しました（書けた マスは ありません）';
    return {
      書いた数: 書いた, 頭: 頭, 句: 句, 書けなかった: 式数 + 値数 + 守り数 + 式上 + (r.式を書けなかった数 || 0) + (r.表を書けなかった数 || 0), 表を書けなかった: r.表を書けなかった数 || 0, 書式を書いた数: 書式数, 書式を書けなかった数: 書式不可,
      書式が入らない数: r.書式が入らない数 || 0, 表示形式を書けない数: r.表示形式を書けない数 || 0, 書式を数えられなかった: !!r.書式を数えられなかった,
      型を直せなかった数: 型数,
      種: (書式句.length || 型数 || 式句.length) ? 'warn' : '',
      文: '<span class="toast-h">' + 頭 + '</span>'
        + '<b>元のファイルは変わっていません</b>。同じ名前で1本 書き出しました。'
        + 句.map(function (x) { return '<span class="toast-n">' + x + '</span>'; }).join('')
        + '罫線・判子・グラフ・結合・列幅は触っていません。' + 尾,
      ms: 5000 + 3000 * 句.length
    };
  }

  /** 保存の入口。★受け取ったファイルかどうかで道を分ける★ */
  function saveOpened(sheets) {
    if (!opened) return Promise.reject(new Error('開いたファイルがありません'));
    if (opened.kind === 'xls') return Promise.reject(new Error(MSG_XLS));
    var ずれ = ずれた表の断り(sheets);   /* ★TABLE-HEAD-A R3★ バイトを 1つも 作る 前に 断る */
    if (ずれ) return Promise.reject(new Error(ずれ));
    /* ★1つも変わっていないなら、元のバイト列をそのまま返す★
       作り直さないのが いちばん安全（1バイトも動かない）。 */
    if (!anyChanged(sheets)) {
      /* ★c0h-L §9★ 値は 変えない＝バイトは 元の まま。書式の 変更が 在れば 数えて 添える */
      return Promise.resolve(書式の数えを添える({ bytes: opened.bytes, 式を書けなかった数: 書けない新式の数(sheets), 表を書けなかった数: 書けない表の数(sheets), log: { compressed: 0, stored: 0, why: '', noChange: true } }, sheets, { kind: opened.kind }));
    }
    return (opened.kind === 'xlsb' ? saveXlsb(sheets) : saveXlsxLike(sheets));
  }

  /* ★lib/hairanai.js は 変わったマス（＝changedCells）しか 受けない★＝同じ 決めを 札で 付けて 渡す（写さない） */
  changedCells.字のマスか = 字のマスか;
  changedCells.式の上か = 式の上か;   /* ★c0j-c1 v2 S4★ lib/hairanai.js ①の6（写さない） */
  changedCells.非有限か = 非有限か;   /* ★c0a-xlsb で hairanai が 使う（写さない）★ */
  changedCells.式が新しいか = 式が新しいか;   /* ★c0g §2 hairanai ①の5（写さない）★ */
  changedCells.溢れのマスか = 溢れのマスか;
  changedCells.書けない新式 = 書けない新式;   /* ★c0i-2 R4★ hairanai ①の7（写さない） */
  changedCells.書けない表 = 書けない表;   /* ★TABLE-HEAD-A R4★ hairanai ①の8（写さない） */
  changedCells.c0iで書くか = c0iで書くか;   /* ★c0i A§4★ hairanai ①の5 は 書き手と 同じ 印で 引く（写さない） */

  root.BookOpen = {
    openFile: openFile, saveOpened: saveOpened,
    isOpened: function () { return !!opened; },
    current: function () { return opened; },
    reset: function () { opened = null; },
    /* ★c0i★ 守り表が 出来るまで 待つ（試験 用・出来なくても 解ける） */
    c0i守りを待つ: function () { return (opened && opened.c0i守りの約束) || Promise.resolve(); },
    /* ★c0g v5.1 §1★ 客が 打った 箱を 控える（book.html _打つ だけが 呼ぶ）。板の 物 そのものに 結ぶ＝名前を 変えても 付いて 行く・板が 替われば 消える */
    打った: function (sh, key) {
      if (!opened || !sh || !sh.data || typeof WeakMap === 'undefined') return;
      var 箱 = sh.data[key];
      if (!箱) return;
      var map = opened.打った || (opened.打った = new WeakMap());
      var rec = map.get(sh);
      if (!rec) { rec = {}; map.set(sh, rec); }
      rec[key] = { obj: 箱, v: 箱.v, f: 箱.f };
    },
    見出しの印を動かす: 見出しの印を動かす, ずれた表の断り: ずれた表の断り, 表不明の窓の行: 表不明の窓の行,   /* ★TABLE-HEAD-A★ */
    detectKind: detectKind, sheetToGrid: sheetToGrid, collectValues: collectValues,
    baselineOf: baselineOf, changedCells: changedCells, valueOf: valueOf, withWeekday: withWeekday,
    anyChanged: anyChanged, normForCompare: normForCompare, rebaseSheet: rebaseSheet,
    字のマスか: 字のマスか, 保存の言葉: 保存の言葉,
    /* ★c0h-L★ */
    書式の鍵: FMT_KEYS, 書式の外の鍵: 書式の外の鍵, 書式の印: 書式の印, 書式の変更を数える: 書式の変更を数える,
    書式の句: 書式の句, 書式の窓の行: 書式の窓の行, 変えない時の言葉: 変えない時の言葉,
    MSG_XLS: MSG_XLS,
    MSG_VBA: MSG_VBA,
  };
})(typeof self !== 'undefined' ? self : this);
