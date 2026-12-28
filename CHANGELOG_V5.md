# ReportBinder V5 実装履歴

## PDF 処理の更新（2026-12-28）

- RuntimeVersion `2026.10.30.47`。Windows 標準の描画と同梱 Python 3.13.14 による構造検査・分割・結合、単ページ直接取り込み、描画条件別キャッシュ、HTTP 範囲配信を追加。ページ番号は回転後の可視領域の下端中央に Helvetica で印字。保護された PDF は登録時に拒否。

## スクロールバー・記号・仕上げ欄の調整（2026-12-26）

- スクロールバーを細いつまみだけにし、上下の矢印と灰色の溝を出さないようにした。
- 画面の文言から三点リーダーとダッシュの飾りを除いた。
- ステップ3の内訳表に「仕上げ」の行（とじ穴余白・通し番号・しおり）を戻した。
- RuntimeVersion `2026.10.30.46`、`app.js` `v20261030_v234`、`style.css` `v20261030_v141` へ更新した。

## 画面の仕上げ6項目（2026-12-26）

- 並べ替えや保存の履歴が0件のときは、実体の無い行を出さず、空状態の案内だけを表示する。
- 通知は右下に出し、フォルダー変更・ページ選択バー・小窓を塞がないようにした。
- 使用中のファイルは未取り込み一覧で自動チェックしない。複数原稿の変換中は件数を表示し、完了の文言を「原稿の取り込みが完了しました」にした。
- 順番の札をサムネイルの外へ移し、拡大プレビューのPDFツールバーを隠して、ボタンの文字切れを直した。ステップ3の「状態を確認中」の残留を直した。
- 見開き移動の画面から特殊記号を除き、ステップ3の作成前に重複していたページ数表示を整理した。
- RuntimeVersion `2026.10.30.45`、`app.js` `v20261030_v233`、`style.css` `v20261030_v140` へ更新した。

## 日本語PDFの描画と、ステップ3・保存履歴の表示を直した（2026-12-26）

- PDF.js の CMap と標準フォントを同梱した。フォントを埋め込んでいない日本語PDFも、サムネイルと紙面プレビューに文字が描かれる。
- 半角数字名のシートが無い Excel は、ステップ3でも実際の原因を示し、その場の「表示中の全シートで取り込む」で進められる。
- 保存履歴の理由は日本語で表示する。
- ステップ3の左余白の丸印をなくし、紙面プレビューの開閉ボタンは状態に合わせた文言にした。
- RuntimeVersion `2026.10.30.44`、`app.js` `v20261030_v232`、`style.css` `v20261030_v139` へ更新した。

## 画面の装飾・重複する説明・操作の手間を減らした（2026-12-26）

- 初回画面の飾り図と3段の説明、ホームの4つの数字の箱と「最近の状況」を外し、次にやることと一式の一覧を中心にした。
- 状態の札は対処が必要な行にだけ付ける。正常に変換できた原稿の行には札を出さない。
- PDFにできなかった原稿の理由と直し方はその原稿の行に出し、同じ内容の全体エラー欄は出さない。
- ステップ3は、問題が無いときは出力前チェックの枠を出さず「最新状態を再確認」だけを残し、保存される実際のファイル名とページ数をボタンの上に出す。
- 読み込み中の表示を1種類の骨組み表示（`.ui-skeleton`）にそろえ、ファイルの付け替え先は一覧から直接選ぶ形にした。
- RuntimeVersion `2026.10.30.43`、`app.js` `v20261030_v231`、`style.css` `v20261030_v138` へ更新した。

## 一本道の3ステップへの組み直しと、取り込み・診断の改善（2026-12-26）

- 画面を「1. 原稿をそろえる → 2. 順番とページを整える → 3. 提出用PDFをつくる」の一本道にした。左の固定サイドバーをやめ、上部の手順バーと「綴じる机」の意匠（綴じ代の2つ穴）にそろえた。初回は「資料フォルダーを選んで始める」1つで、一式はフォルダー名で自動作成する。
- 取り込みは1操作でPDF化まで進む（`register-batch` の `autoFallbackToFirstTarget` / `autoStartRender` / `excelSheetSelectionMode`）。配置先は一式の設定と必要原稿の指定に従う（「補足」指定はそのまま補足へ）。
- 半角数字名のシートが無いExcelは「表示中の全シートで取り込む」1回で取り込み直せる。数字シート以外を外した場合は、除外した枚数と「全シートを含める」を行に出す。
- 出力先が未定のページは、ページ盤面からまとめて追加でき、「元に戻す」で戻せる。利用者が「出力から外す」にしたページは戻さない。
- ページ番号の印は出力と同じ計算（`physicalPages`）から出し、番号なし指定と一致させた。
- 原稿が使用中・空・見つからない状態と、前に作った提出用PDFを開いたままの状態を、作成を押す前に手順3の点検欄へ出す（`GET /api/v2/sources/preflight`）。閉じたあとは「閉じたので、もう一度確かめる」で確かめ直せる。
- 失敗の文面を原因と次の一手の日本語にした。技術的な詳細は折りたたむ。小窓はすべて「閉じる」・Esc・背景クリックで閉じる。
- 別のPDF作成が進行中で変換を始められなかったときは、その旨を知らせ、先行ジョブを自分の変換として扱わない。
- 出力状況の一時的な読み取り失敗（`missing`）では打ち切らず、続いた場合だけ失敗として知らせる。
- 起動用の `.cmd` は、ブラウザが開くまで起動中の案内を出し、開いたあとに窓を残さない。
- ステップ1: Excel候補があるときは、シートの選び方を取り込みの主ボタンより上に置いた。初回の変換後に「見た目を比較できません」を出さない。「原稿の扱いを変更」の項目が狭い幅で重ならないようにした。
- ページがある原稿の登録解除では、消えるページ数を確認文と実行ボタンに出す。必須原稿と同じ名前のファイルを取り込むと、その枠に割り当てる。
- ステップ2: 本体を広い列で表示し、「補足（別冊PDF）」と表記した。Excelのカードにシート名を出す。範囲外のページ指定はカード上にエラーを出し、ステップ3からステップ2へ案内する。
- 提出用PDFのしおりは、「ファイル名 / ファイル名 / Page 1」のように同じ原稿名が2回並ぶ形をやめた。
- 通知は手順バーの下の中央に出し、右端のボタンを隠さない。
- 終了した変換の「PDF作成を中止」ボタンが進捗パネルに残るのを直した（`.btn` の `display` が `hidden` 属性を打ち消していた）。
- ホームの全体状況で、開いている一式の「完了 X件・作業が残っている一式 Y件」と行の状態札を同じ判定から出すようにした。
- 提出用PDFのしおりの原稿名は、Excel原稿でも拡張子（.xlsx など）を付けない。
- ステップ1の長い警告バッジ（半角数字名のシートがない）は枠内で折り返す。
- 終了画面の案内が「ウィンドウ」の途中で改行しないようにし、起動中の案内の所要時間を「15〜30秒ほど」にした。
- RuntimeVersion `2026.10.30.42`、`app.js` `v20261030_v230`、`style.css` `v20261030_v137` へ更新した。

## 画面のデザインを「綴じる机」の考え方で組み直した（2026-12-05）

- 目的: 白地に同じ枠の箱が並び、どれが主役でどれが補助かが見分けにくかった。箱の中に箱が入る箇所（出力前チェック、作成中の一式）や、ナビと進捗が同じ強さで並ぶ点を、色や角丸の変更ではなく面と強弱の設計で直す。
- 面を3つに決めた: 紺の表紙（サイドバー）・机（背景）・白い紙（作業面）。いまの画面は机と同じ色の見出しタブとして作業面につながる。
- 進捗バーは中央寄せをやめ、本文と同じ左端にそろえた。現在の手順に下線を付け、狭い幅でも現在の手順名だけは残す。各手順の画面見出しに「手順 n／3」を足した。
- ホーム: 「次にやること」を唯一の主役（紺の面）にした。4つの数字は4枚の箱から罫線で割った1枚にし、数字ごとに繰り返していた一式名をやめた（`renderSummary`）。「変換PDF作成が必要」が1件以上のときだけ「要対応」を出す。
- 出力前チェック: 項目ごとの色付きの箱をやめ、結論の帯＋罫線の一覧にした。止まる項目は塗りの印、確認の項目は線の印。
- 開閉する補助情報（出力ファイル名・確認の記録・出力履歴・表示/履歴）は箱から罫線の行に変え、開閉の印を同じ山形にそろえた。
- ページ構成: レーンを沈んだ面、ページを白い紙にして図と地を分けた。選択中の操作バーで「移動先」が縦書きに潰れ、隣のボタンに重なっていたのを直した（1行のままの設計は変えていない）。
- 状態札はエラーをひし形、要対応を丸にして色以外でも区別する。空の状態に絵を足した。ブランドの印を8pxの点からバインダーの記号（ローカルSVG）にした。
- 狭い画面: 登録済み原稿の表で原稿名が1文字ずつ縦に折れていたのを縦積みにした。長い一式名で上部が横にはみ出すのを直した。
- 色は `:root` の後段で役割ごとに定義し直した（文字と背景は 4.5:1 以上、入力欄の枠は 3:1 以上）。外部フォント・外部リソースは使っていない。DOM の id・API・データ構造は変えていない。
- 残したこと: ページ構成の操作バーは未選択時に1366px幅で収まらず横スクロールになる（2段化は `docs/uiux-review.md` の needs-owner-decision のまま）。`style.css` の上書き層の整理も未着手で、今回の層は末尾に1つ足している。
- RuntimeVersion `2026.10.30.39`、`app.js` `v20261030_v227`、`style.css` `v20261030_v133` へ更新した。

## 未登録原稿の一覧をふつうの名前順にした（2026-11-04）

- 目的: 原稿の登録画面の「未登録の原稿」の並びが分かりにくかった。
- 原因: 画面（`visibleUnregisteredFiles`）は登録済みを除くだけで並べ替えず、サーバー（`/api/submission-files` の `Get-SourceCandidates`）の `Sort-Object relativePath, sourceType` の並びをそのまま出していた。数字を文字として比べるので「資料10」が「資料2」より前に来ていた。
- `compareUnregisteredFiles` を足し、`visibleUnregisteredFiles` が表示名（`fileDisplayName`）の名前順（`localeCompare` の `ja`・`numeric`・`sensitivity:'base'`。ページ構成の並びと同じ）で返すようにした。同じ表示名は `relativePath` で決める。表の行・検索の結果・Shift の範囲選択・「表示中をすべて選択」はどれもこの関数の並びを使うので、画面の順と一致する。`availableFiles` そのものは並べ替えない。選択の絞り込み（一覧の読み直し時）が選択1件ごとにこの関数を呼ぶため、比べるのは `localeCompare` ではなく使い回す `Intl.Collator`（同じ比べ方。300件・全選択で約2.2秒 → 約0.07秒）にした。
- `tests/unregistered-file-sort-regression.mjs` を足し（修正を戻すと落ちることを確かめた）、`selfcheck.py` から動かす。
- サーバー（PowerShell）・`style.css` は変えていない。
- RuntimeVersion `2026.10.30.38`、`app.js` `v20261030_v226` へ更新した。

## 変更点PDFの枠がページ全体になる・「文字の変化は取り出せませんでした」になるのを減らした（2026-11-04）

- 目的: 変更点PDFの詳細ページで、実際は1か所しか変わっていないのにページ全体が枠になることが多く、枠の文字の一覧がほぼ毎回「文字の変化は取り出せませんでした。画像の枠（…）で確認してください。」になっていた。
- 原因1（ページ全体の枠）: 変更点PDF用の収集（`collectPackChangeReportDetails`）は、行の組（前回 `fromSheetName` の `fromSourcePageNumber` ↔ 今回の `toSourcePageNumber`）ではなく、原稿単位の比較のシートの対応表で計算していた。比較情報（`New-DiffDetailSkeleton`）の `pages` は常に空なので、前後とも「今回のページ番号」のページを比べる。シートの対応が確定できない（`unknown`。同じ区間でシートやページの追加・削除と変更が重なるとき）・増えた／なくなったシートだと、`computeDiffPageResult` は計算せずにページ全体の枠だけを返していた。前後のページ番号が違う行は前回の別のページと比べ、サーバー（`ConvertTo-PackChangeReportDetails`）がその結果を捨てて、文字の無い予備の枠になっていた。
- 原因2（文字が取り出せない）: 枠に変更前後の文字が付くのは、数値の照合（`numeric`）と文字片の照合（`text-fragment`）で作った枠だけだった。行の増減（`row`）・ずれ（`layout`）・画素だけの枠（`image`、`numeric-supplement` の画素の枠）・ページ全体の枠には文字が無い。変わった数値が多いページ（数値の組が8を超える・文字片が12か所を超える）や行を足したページはここに落ちる。
- `packChangeDetailRowSheet` を足し、収集は行の組どうしを内容の変更として計算する（対応表の写しの `kind` を `modified`、`pages` をその1組、前回のシートを行の `fromSheetName` にし、シート単位の `unchangedPageNumbers` は使わない。前回のシートが対応表と違うときは PDF のキャッシュの鍵を分ける）。詳細ページの画像（`Get-PackChangeReportImageSides`）も行の組で作っているので、枠はその2枚の違いと一致する。行のページ番号が無い古い記録は今までどおり。差分画面（くわしく見る）は変えていない。
- `attachDiffRegionChangedText` を足し、`computeDiffPageResult` の最後に、文字の付いていない枠へ枠の中の PDF の文字を添える。増えた枠は今回の文字、なくなった枠は前回の文字、変更・不明の枠は前後で同じ文字（ずれただけ）を除いた残りだけを読む順に並べる（残りが無ければ添えない）。すでに文字のある枠は変えない。表示には使わない（変更点PDF用）。
- `tests/pack-change-view-regression.mjs` に行の組で計算すること（unknown・added の対応表、前回のシートが違うとき、古い記録）を、`tests/diff-regression.mjs` に行の増減・ページ全体・ずれただけ・なくなった枠の文字と、計算の流れで画素だけの枠に文字が付くことを足した（どちらも修正を戻すと落ちることを確かめた）。`selfcheck.py` に配線の検査を足した。
- サーバー（PowerShell）・`style.css`・`diff-worker.js` は変えていない。
- RuntimeVersion `2026.10.30.37`、`app.js` `v20261030_v225` へ更新した。

## 変更点PDFの作成を速くした（詳細ページの画像を行のページだけで作る・版の解析の画像を使う）（2026-11-03）

- 目的: 変更点PDF（`POST /api/v2/outputs/changes/report`）の作成が遅い。変わったページが1枚でも、そのページを含むシートのページ数に比例して時間がかかっていた。
- 原因: 詳細ページの画像を作る `Invoke-PackChangeReportImages` が、差分画面と同じ一括処理（`diff-image-batch.ps1`）に原稿の変換PDFをシートごと渡していた。一括処理はシートの全ページを Java で画像化し、全ページの見た目の署名（PowerShell の `GetPixel` を1ページ4096回）と m×n の対応付け（PowerShell のループ）を作り、全ページを比べて作業フォルダーへ複製していた。変更点PDFが使うのは、そのうち行の組（前回 pN ↔ 今回 pM。アーカイブで決まっている）の1〜2枚だけ。また、版の見た目の解析（`PdfPageAnalyzer`）が同じ 120dpi・RGB で保存しているページ画像（`raster-v1`）を使わず、毎回画像化し直していた。
- 計測（1シート・変わったページ1枚、120dpi、8論理CPU、一括処理の所要時間）: 10ページ 3.2秒 → 1.6秒（保存画像あり 0.5秒）、30ページ 6.3秒 → 2.6秒（保存画像あり 0.6秒）、60ページ 12.9秒 → 4.2秒（保存画像あり 0.5秒）。シートごとにかかるので、変わったシートが多い一式ほど差が大きい。前後で、詳細ページの画像（PNG のハッシュ）と枠の座標は同じだった。
- `diff-image-batch.ps1` の要求に任意の `pagePairs`（`[{ beforePageNumber, afterPageNumber }]`、片側は 0）を足した。指定があれば全ページの対応付けを省き、その組だけを指定の順に比べ、使う画像は永続の画像フォルダーを読むだけにして必ず `outputDirectory` へ複製する。範囲外・重複の組は捨てる。指定の無い呼び出し（差分画面）は今までどおり。
- `Invoke-PackChangeReportImages` は行の組を `pagePairs` で渡す。版の解析の画像は `Get-PackChangeReportRasterCache` が、記録（`visual-hashes.json` の `visualHashProfile`）が今と同じ描き方の版（`profileVersion`）・解像度・色・PDFBox で、そのシートが解析でき（`status` が `ok`）、ページ数がわかり、フォルダーがあるときだけ渡す。画像の枚数がページ数と合わなければ一括処理が使わない（`Get-CachedRasterPages`）。どれかが欠ければ今までどおり変換PDFから画像化する。
- 変わったこと: 画面の計算（details）の無い行の予備の枠は、行の組どうしをそのまま比べた枠になった。以前は、シート全体の対応付けが行の組と同じ組を作ったときだけ使い、違えば「変更箇所を特定できませんでした」としていた。詳細ページに載る画像は以前から行の組なので、枠はその2枚の違いと一致する。ただし、原稿のページ数が変わった行（`partCountChanged`。シートの途中でページが増減し、行の組が中身のずれた2枚になる）は、ずれによる全面の枠を出さないよう、以前どおり予備の枠を使わない（敵対的レビューの指摘）。
- `pack-change-selfcheck.ps1` の偽の一括処理を本物と同じ契約（頼まれた組だけを 1, 2, … の番号で返す）にし、行の組だけを頼むこと・増えたページは今回だけの組になること・保存画像の条件（フォルダー・描き方の版・解像度・PDFBox・色・解析の失敗・別のシート）・ページ数が変わった行に予備の枠を使わないこと・作成ジョブが使える側だけ保存画像を渡すことを足した。`pdf-diff-corpus-selfcheck.ps1` に、実物の一括処理で組を指定したときの順番・捨てる組・作業フォルダーへの複製・永続の画像フォルダーへ書かないこと・全ページを対応付けたときと同じ枠になること（2組以上を突き合わせたこと）を足した。`selfcheck.py` の `beforeRasterDirectory = ''` の固定を、組の指定と保存画像の条件の検査に置き換えた。足した検査は、どれも修正を戻すと意図した文言で落ちることを確かめた。
- 画面（`app.js`・`style.css`・`diff-worker.js`）は変えていない。Java（`ReportPdfComposer.jar`）は作り直していない。
- RuntimeVersion `2026.10.30.36`、`app.js` `v20261030_v224` へ更新した。

## 提出用PDFを開いた最初の描画で「出力先」が一瞬 danger になるのを直した（2026-11-03）

- 目的: #107 のあとも、提出用PDFの画面を開いた最初の描画だけ、出力前チェックの「出力先」が「N件の出力先に解消が必要な問題があります」（danger）になり、すぐ「準備完了」に戻っていた。
- 原因: 普通の `refresh()`（PDF作成の完了・原稿の登録・登録解除・つなぎ直し・「更新」ボタンなど）は、0ページの一瞬表示を避けるため、前の readiness を引き継ぐだけで読み直していなかった。引き継いだ readiness には PDF作成前の blocker（`stale-content`・`content-missing` など）が残る。一方で原稿の状態は新しくなるので「変換PDF」は ok になり、「出力先」だけが danger になる。`finalReadinessLoaded()` は entry があれば true なので、ほかの描画でも取り直さない。提出用PDFの画面に入ったときの `loadFinalPanels` で初めて読み直され、その前の最初の描画が古い blocker のままだった。ヘッダー・ナビの「提出用PDFを出力できません」も同じ理由で、画面を開くまで残っていた。
- `refresh()` で描く呼び出しは、区切り番号を進めてから readiness を取り直し、届いてから描くようにした。取り直しの間も引き継いだ entry は残すので、ほかの描画が0ページ・確認中に戻ることはない。`render:false` の呼び出し元（出力完了）は、そのあと自分で `loadFinalPanels({force:true})` をするので、二重には取らない。`authoritativeReadiness` の扱いは今までどおり。
- 確かめたが原因ではなかったもの: `/api/state` の ecm/bod/dmm の readiness（`CheckOutputExists=$false`）は、公開の一式一覧（`Get-PublicPackList`）が組み込み一式を除くため、画面の `finalReadinessKey()` からは引かれない。`replaceStatePayload` の差し替え・確認中の数え方・readiness-failed の取り直しは #93・#107 で塞がっている。
- `tests/final-target-readiness-regression.mjs` に、普通の `refresh()` が readiness を1回取り直し、古い blocker のまま描かないこと、取り直しの間は引き継いだ entry を残すこと、`render:false` では取り直さないことを足した（修正を戻すと落ちることを確かめた）。
- サーバー（PowerShell）・`style.css`・`diff-worker.js` は変えていない。
- RuntimeVersion `2026.10.30.35`、`app.js` `v20261030_v223` へ更新した。

## 出力前チェックの「確認できませんでした」の一瞬表示と、構成変更後の確認中の止まりを直した（2026-11-03）

- 目的: 出力先に問題が無いのに、出力前チェックが一瞬「出力先の状態を確認できませんでした」（danger）や確認中になる残りの経路を塞ぐ。レビュー（`rb_preflight_flash_review.md`）の推奨1〜4は #93 で入っていることを現行コードで確かめた（確認中を件数に入れない `renderFinalPreflight`、`replaceStatePayload`、readiness-failed の1回の取り直し、欠けた出力先の扱い）。今回はその残り。
- readiness-failed の取り直しを、すぐではなく少し（`finalReadinessRetryDelayMs` = 1.2秒）待ってからにした（`loadFinalReadiness`）。readiness-failed は変換PDFの置き換え中・ファイルロックなど一時的な失敗で起きるが、すぐ取り直すと同じ失敗にまた当たり、2回目の失敗として danger を描いてから次の読込で直っていた。待つ間は確認中のまま描き、この要求を進行中に残すので、同じ世代の呼び出しは新しい要求を重ねず取り直しまで含めた要求を待つ。待つ間に一式を切り替えたり区切り番号が進んだりしたら、古い世代の取り直しはせず新しい読込に任せる（取り直し待ちの間は `finalReadinessLoaded` が false なので確認中で止まらない）。2回続けて失敗したら今までどおり danger で件数に入れ、出力も止める。
- ページ構成の変更の応答（`applyPageMutationResult`）で、`/api/v2/state` の readiness に今の一式の出力先が欠けていたら、その entry を採らずに読み直すようにした。サーバーの `Get-V2StatePayload` は確認に失敗した出力先を `catch {}` で落とすため、欠けた entry を採ると、その出力先が確認中（既定値）のまま取り直しも起きずに止まっていた。そろっている entry は今までどおりそのまま採る。
- `tests/final-target-readiness-regression.mjs` に、待ち時間の前には取り直さないこと・待つ間は確認中で同じ世代の読込を重ねないこと・待つ間に区切り番号が進んだり一式を切り替えたりしたら古い取り直しをしないこと、構成の変更の応答で出力先が欠けていたら採らずに読み直し、そろっていれば採ることを足した（どちらも修正を戻すと落ちることを確かめた）。
- サーバー（PowerShell）・`style.css`・`diff-worker.js` は変えていない。three.js／WebGL は使っていない。
- RuntimeVersion `2026.10.30.34`、`app.js` `v20261030_v222` へ更新した。

## UI/UXレビューのP0・P1を直した（2026-11-03）

- レビュー本文は `docs/uiux-review.md`、要約は `docs/SUMMARY.md`。
- 原稿の登録に失敗したとき、理由を画面に出すようにした（P0）。以前は「詳細を確認してください」とだけ出し、詳細は非表示の `#log` にしか書いていなかった。同じ理由はまとめ（「3件とも同じ理由です。」）、違う理由はファイル名つきで3件まで。一部だけ失敗したときも理由を出す。失敗したファイルは選択したまま残す。
- 登録のあと、選択0件なら「選択した原稿を登録」を押せない状態へ戻す（`runBusy` が無条件に有効へ戻していた）。
- 原稿0件の段階で、進捗のステップ1を警告の「!」ではなく数字の「1」にした。
- 原稿フォルダーのパスを末尾で省略せず、折り返して全体を出す（フォルダー名が見えなかった）。
- 一式メニューの「使用するパックを選択します」を「使用する一式を選びます」にした。`selfcheck.py` に、`index.html` に「パック」が戻らないことと、登録失敗の理由を画面に出すことの検査を足した（どちらも元に戻すと落ちることを確かめた）。
- ページ構成の操作バーで「変更分のみ」が1〜2文字ずつ折り返して潰れるのを止めた。
- 変更履歴・比較で原稿が0件のとき、「まだ原稿が登録されていません」と次の一手を出す。
- PDFプレビューの iframe の title を「PDFプレビュー」にした。
- RuntimeVersion `2026.10.30.33`、`app.js` `v20261030_v221`、`style.css` `v20261030_v132` へ更新した。

## 高速化: readiness の応答を軽くし、出力のジャーナル・独自一式の更新確認・ハッシュの読み込みを軽くした（2026-11-02）

- 目的: 速度レビュー（PR-1・PR-3・PR-4 の範囲）のうち、正しさを変えずにできるものを入れる。更新確認のあとの画面更新、まとめて出力、独自一式の出力、共有フォルダー上の大きなファイルのハッシュ・コピーで、ページ数・原稿数・ファイルの大きさに比例して増えていた処理を減らす。提出用PDFの指紋（「最新」かどうかの判定値）・出力可否・出力されるPDFは変えていない。実機（PowerShell 5.1・Office・共有フォルダー）での前後の計測はまだしていない。
- readiness の応答を絞った（PR-1・A1）: 新規`ConvertTo-FinalReadinessResponse`。`/api/state`（`Get-AllFinalReadiness`）・`/api/v2/state`（`Get-V2StatePayload`）・`GET /api/v2/outputs/readiness`・`GET /api/final/readiness`・独自一式の出力結果（ジョブの状態ファイルの`built[].readiness`）で、`snapshot`を画面が読む`itemCount`・`outputFileName`・`physicalPages`だけの写しにした。`pages`（ページ構成の実体）・`manifestPages`・`fingerprintInput`・`document`などは返さない（ページ数×出力先の数だけ`ConvertTo-Json -Depth 50`していた）。サーバー内部（出力・共有コピー・変更点・出力前の確認）は今までどおり`Get-FinalBuildReadiness`の返り値全体を使い、元の readiness・スナップショットは書き換えない。画面（`app.js`）は`snapshot`のこの3項目しか読んでいないことを確かめた（`volumeReadiness`・`targetItemCount`・見開き・サムネイルの頁数・出力ファイル名）。
- 入力スナップショット1回の固定費を下げた（PR-1・A3）: `Get-FinalBuildInputSnapshot`で、配列への`+=`（ページ数の2乗）を`List[object]`にし、返す前・指紋を作る前に配列へ戻した。変換PDFの確認を`Test-Path`＋`Get-Item`から`IO.FileInfo`1回にした（要求内キャッシュの照合`Test-FinalSnapshotContentUnchanged`と同じ読み方。共有フォルダーへの往復が1回減る）。対象ページの絞り込みを`Where-Object`から素のループにした（並べ替えは同じ`Sort-Object`に同じ順で渡す）。指紋を作る行と指紋のページの形は1文字も変えていない。以前の`Get-Item`（`-Force`なし）は隠し属性の変換PDFを返さず「見つからない」扱いにしていたので、FileInfo でも隠しファイルは今までどおり見つからない扱いにした（指紋・ブロッカーを変えないため）。変換PDFの場所にフォルダーがあるという異常なときだけ、以前は頁数1のページとして扱っていたのを「レンダリング済みPDFが見つかりません」にした。
- 要求内の重複を減らした（PR-1）: `/api/v2/state`は、旧形式の state を作るときに読んだ structure とその版を使い回す（`Get-StatePayload`の`$StructureViewSink`）。以前は同じ要求の中で structure を読み直しており、その間に版が変わると要求内のスナップショットのキャッシュが外れて全出力先を作り直し、旧形式の部分と新しい部分で違う版を返すことがあった。キャッシュの有効期間（要求1件・出力ジョブ1件）と照合の条件は変えていない（プロセス全体へ延ばす案はやらない）。
- まとめて出力のジャーナルから manifest を外した（PR-3・C1）: `Invoke-FinalBuildTransaction`は出力先ごとの manifest をジャーナル（`targets[].manifest`）に入れず、処理中だけ`$manifests`に持って`exports\manifest_*.json`へ書く。ジャーナルは1回の出力で (9+2T) 回書き直すため、全ページぶんの manifest を毎回 JSON にしていた。復旧（`Restore-FinalTransaction`・`Recover-FinalTransactions`）は manifest を読まないことを確かめた。組版直後の書き込みは、続く`backups-created`の phase の書き込みと同じ内容（間に副作用なし）なので1回にまとめた。以前の版のジャーナルに manifest が残っていても読める。
- 独自一式の出力前の更新確認を、その一式の原稿に絞った（PR-3・C2）: `Scan-Updates`に`$PackId`を足し、`Build-DocumentPackPdf`は出力先ごとにその一式の原稿だけを確かめる（以前は出力先ごとに全一式の全原稿）。出力の入力（スナップショット）になるのはその一式の原稿だけで、原稿ごとの判定・保存の規則は全件のときと同じなので、出力できるか・どの版で出力するかは変わらない。ほかの一式の原稿の更新は、次の更新確認（5分ごと・画面の更新）で検出する。出力先ごとに確かめるのは変えていない（2冊目の作成中に原稿が変わっても見逃さない）。
- 細かいもの（PR-3・C7）: `Add-FinalSnapshotSourceWorkbooks`とまとめて出力の入力固定で、原稿ごとに全ブックを`Where-Object`で探していたのを、`workbookId`の辞書（新規`Get-WorkbookByIdMap`。同じ ID なら先にあるもの＝今までと同じ）で引くようにした。`Copy-FinalBuildInputPdfs`の`+=`を List にした。
- ハッシュとコピーの読み込みバッファを大きくした（PR-4・A4-1／C4）: 新規`Open-FileSharedRead`（`$Script:FileReadBufferSize` = 1MB、`FileOptions.SequentialScan`）。`New-Sha256`と`Copy-FileSharedRead`がこれで読む（コピーの書き込み側も 1MB）。共有モード（`FileShare.ReadWrite`＋`Delete`。Excel で開いていても読める）・読む中身・ハッシュの値は変わらない。
- やっていないこと: Java（`ReportPdfComposer.java`の二重読み込み、C6）は、この環境に JDK が無く jar を作り直して確かめられないため見送った。PR-2（structure.json の保存）・PR-5〜7、`Scan-Updates`の`Test-Path`＋`Get-Item`のまとめ（A4-2）、コピーしながらのハッシュ（B7）、写し先のローカル化（C5）、`/api/state`の`finalReadiness`の扱い（A2-1）、キャッシュの期間の延長（A2-2）は今回の範囲外。
- テスト: 新規`tests/speed-regression.ps1`（変更ごとの門にも入れた）で、変更前の`Get-FinalBuildInputSnapshot`の写しを基準に、同じ structure から指紋・指紋の入力・manifest・物理ページ・ブロッカー・ページの並びが1文字も違わないこと（複数ページ・1ページ・0ページ、同じ order、変換PDFが無い・未作成・範囲外・隠し属性のページ、ほかの一式のページ。出力ファイル名の日付が2回の呼び出しの間に変わったら作り直す）、返り値が配列のままであること、要求内キャッシュの照合が一致し変換PDFの差し替えで外れること、応答の`snapshot`が3項目だけで元の readiness を書き換えないこと（`/api/state`・`/api/v2/state`も）、`New-Sha256`が 0・1・4095・4096・4097 バイトとバッファの境目の前後・3倍超で .NET の SHA-256 と同じ値になり書き込み中のファイルも読めること、`Copy-FileSharedRead`が同じバイト列を写すこと、`Scan-Updates`に一式を渡すとその一式の原稿だけを確かめることを見る。`app/tools/output-publish-selfcheck.ps1`に、まとめて出力のジャーナルに manifest が無く`exports`の manifest は今までどおり書かれること、独自一式の出力結果の readiness が絞られていることを足した（PowerShell が無い環境では未実行。Windows の CI・実機で確認する項目）。`tests/final-target-readiness-regression.mjs`に、絞った形の readiness で出力前チェックが動くことと、`app.js`が`snapshot`から読む項目が3つだけであることを足した。`app/tools/selfcheck.py`に、指紋を作る行と指紋のページの形が変わっていないこと（回帰テストの基準とも同じ）、スナップショットで`+=`・`Get-Item`を使わないこと、応答を通す経路（API の readiness はすべて`ConvertTo-FinalReadinessResponse`を通す）、画面が読む`snapshot`の項目、`/api/v2/state`の版の使い回し、ジャーナルに manifest を入れない・復旧が manifest を読まないこと、一式だけの更新確認、辞書引き、読み込みバッファと共有モードの静的検査を足した（どれも、わざと元に戻して意図した文言で落ちることを確かめた）。
- `docs/API.md`: readiness の`snapshot`が3項目だけになったこと（以前返していた項目と代わりに使う項目）、出力ジョブの`built[].readiness`、独自一式の出力前の更新確認の範囲、まとめて出力のジャーナルが manifest を持たないことを書いた。
- three.js／WebGL は使っていない。PowerShell 5.1 で使えない構文は使っていない（`List[object]`・`IO.FileInfo`・`[IO.FileStream]::new`・`FileOptions.SequentialScan`は .NET Framework 4.x で使える）。`app.js`・`style.css`・`diff-worker.js`の中身は変えていない。
- RuntimeVersion `2026.10.30.32`、`app.js` `v20261030_v220`へ更新した。

## 共有用フォルダーへのコピー: 変更点PDFの作成・同梱を既定でオフにした（2026-11-02）

- 目的: 共有用フォルダーへのコピーのたびに変更点PDFが作られ・同梱されると、作成に時間がかかり、確認用のPDFを望まない提出先にも入ってしまう。利用者が選んだときだけ作る・入れるようにする。
- `app.js`: `confirmPublishChangeReports`の「変更点PDFもいっしょにコピーする」を最初はチェックなし（`checked:false`）にした。チェックを付けないままなら確認ボタンは「コピーする」のまま、変更点PDFを作らず（`preparePublishChangeReports`は`plan.create`を作らない）、`includeChangeReports:false`で提出用PDFだけをコピーする。チェックを付けたときだけ、まだ作っていないものがあればボタンが「変更点PDFを作ってからコピーする」になり、先に作ってから`includeChangeReports:true`でコピーする（今までどおり）。確認画面の説明も「チェックを付けると、まだ作っていない…の変更点PDFを先に作ってからコピーします。」にした。
- サーバー: `POST /api/v2/outputs/publish`・`publish-all`の`includeChangeReports`は今までどおり省略時 false（変更なし）。
- テスト: `tests/pack-change-view-regression.mjs`の共有コピーの流れを、チェックが最初は外れていること、そのままなら作らず（「くわしく見る」の収集もしない）作成済みでも同梱しないこと、チェックを付けたときだけ作成・同梱しボタンの文言が変わることに合わせた。`app/tools/selfcheck.py`の静的検査を`checked:false`（`checked:true`が無いこと）にした。
- `docs/API.md`: 画面での使い方の「最初からチェックあり」を「最初はチェックなし」にし、チェックを付けたときだけ同梱することを書いた。
- three.js／WebGL は使っていない。PowerShell のコードは変えていない。`diff-worker.js`とその`?v=`、`style.css`は変えていない。
- RuntimeVersion `2026.10.30.31`、`app.js` `v20261030_v219`へ更新した。

## 提出用PDF一式の変更点: 変更点PDFの「ページごとの詳細」の画像を大きくした（PR-A、2026-11-02）

- 目的: 詳細ページの画像の枠が最大 133×95mm で、縦長の原稿（A4 縦の Excel シートなど）は実物の約 32%（10pt の文字が約 3.2pt）にしかならず読めなかった。左右に並べたまま、画像の高さを文字の一覧に合わせて広げ（縦長の原稿で約 53%、約 1.7 倍）、解像度も上げた。横長の原稿は幅で決まるので大きさは変わらない（変わった箇所の拡大図は別の PR）。
- `New-PackChangeReportHtml`（副作用なしのまま）: 凡例（変更・追加・削除・不明）を見出しと同じ行の右端（`.dhr`）に移し、凡例だけの 5mm の行をなくした。画像の枠の高さをページごとに決め、`.pic`と`img`の`style`に mm で書くようにした（新規`Get-PackChangeReportDetailLayout`: 文字の一覧が全部入る高さまで広げ、最大 158mm・最小 110mm。最小まで縮めても入らない分は今までどおり「（続き）」のページ。新規`Get-PackChangeReportImageMm`: 縦横比を保って枠に収めた寸法。縦長は高さで、横長は幅で決まる）。`.pic`は上寄せから中央寄せにした。
- 寸法を`$Script:PackChangeReportBodyWidthMm`・`BodyHeightMm`・`MarkMm`・`SideHeadMm`・`PairGapMm`・`PairMarginMm`・`DetailSlackMm`・`LegendWidthMm`・`HeadingCharMm`・`HeadingLineMm`・`HeadingMarginMm`・`PicMaxMm`・`PicMinMm`の変数にし、CSS とページ割りの見積もりの両方がそこから作るようにした（これまでは見積もりの`104.0`などと CSS の`96mm`／`95mm`が別々に書かれていて、片方だけ直すと`.sheet{overflow:hidden}`で文字の一覧が黙って切れるおそれがあった）。
- `New-PackChangeReportDetailPage`: 前回・今回の画像に画素の寸法（`width`／`height`）を持たせた（HTML の関数は画像を読まないまま、枠に収める mm を決めるため）。
- `$Script:PackChangeReportImageDpi`を 96 から 120 にした（差分画面の`DiffDetailDpi`と同じ。高さ 158mm に A4 縦を置いて約 225dpi で、PDF を 200% に拡大しても読める。サーバーの画素比較の枠の値も差分画面と同じ条件になる）。画素数は約 1.56 倍で、PDF も大きくなる。
- `Get-PackChangeReportTimeoutSeconds`: 画像1枚あたりを 1.5 秒から 2.5 秒に、上限（`$Script:EdgePrintMaxTimeoutSeconds`）を 600 秒から 900 秒にした（60秒＋一覧1件 0.5 秒＋画像1枚 2.5 秒、最大 15 分）。係数は画素数の比からの見積もりで、実機では未計測。
- `$Script:PackChangeReportVersion`は 2 のまま（見た目だけの変更なので、作成済みの変更点PDFは作り直さなくてよい。作り直すと新しい大きさになる）。
- テスト: `app/tools/pack-change-selfcheck.ps1`に、120dpi・版 2 のまま、詳細ページが画像の寸法を持つこと、文字の一覧が短い・無い・長い（最小まで縮む）ときの画像の高さ、見出しが長い場合も含めて見積もりの合計（印＋見出し＋左右の見出し＋画像＋余白＋一覧）が本文 186mm を超えないこと（続きのページも）、縦長・横長の画像の mm、寸法の分からない画像、HTML の凡例の位置・枠と画像の`style`が見積もりと同じ値であること・手書きの`96mm`／`95mm`が無いこと、新しい待ち時間の式を足した（PowerShell が無い環境では未実行。Windows の実機で確認する項目）。`app/tools/selfcheck.py`に、120dpi・版 2 のまま、寸法が名前の付いた変数であること・本文の寸法が`.sheet`と合うこと・最小の画像でも文字の一覧の場所が残ること、`Get-PackChangeReportDetailLayout`に手書きの mm が無いこと、HTML がその結果で CSS とページ割りを作ること、手書きの寸法が残っていないこと、待ち時間の係数の静的検査を足した。
- `docs/API.md`: 凡例の位置、画像の枠の高さの決め方（最大 158mm・最小 110mm）と寸法の変数、120dpi、待ち時間の式を書いた。
- 実機での確認が要る項目: 実際の Edge で印刷して、A4 縦・A4 横・A3 の原稿で文字が読めること、ページが紙からはみ出さないこと、200件近い一式で時間と PDF の大きさが許せる範囲であること。
- RuntimeVersion `2026.10.30.30`、`app.js` `v20261030_v218`へ更新した。

## 提出用PDF一式の変更点: 変更点PDFに「ページごとの詳細」（前回・今回の画像、番号つきの枠、文字の変化）を載せた（2026-11-02）

- 目的: 変更点PDFの一覧は、内容が変わったページについて「見た目が変わっています（アプリの「くわしく見る」で確認できます）」としか書けず、アプリを持たない受け取り手にはどこが変わったか分からなかった。ページごとに前回・今回の画像と変わった箇所の枠、「① 変更: 1,234 → 1,240」のような文字の変化を載せる。
- **注意（作り直しが必要）: `$Script:PackChangeReportVersion`を 2 に上げた。これまでに作った変更点PDF（版 1。ページごとの詳細が無い）は作成済みとみなさず（`report.reason: "outdated"`）、共有用フォルダーへも同梱しない。変更点の画面の「変更点PDFを作り直す」、または共有コピーの確認画面の「変更点PDFを作ってからコピーする」で作り直す必要がある。**
- `New-PackChangeReportHtml`（副作用なしのまま）: 変更一覧の後に「ページごとの詳細」を足した。一覧の並び順で、内容が変わった（かもしれない）行と増えた・なくなった行を最大 200 件（`$Script:PackChangeReportDetailLimit`、`Get-PackChangeReportDetailTargets`）、1件1ページ。見出しは「今回 p.12（右） ← 前回 p.10（右）／原稿名 / シート名（シート内 2/3 ページ）」（頁・左右は`pages[]`の値のまま。`Get-PackChangeReportPageLabel`）。左に前回・右に今回の画像、枠は CSS の絶対配置で、色はアプリの凡例と同じにし、色だけに頼らず「①変更」「②追加」のように番号と種類を書く（追加は今回だけ、削除は前回だけ、変更・不明は両方。アプリの差分画面と同じ）。下に番号つきの文字の一覧（文字が取れた枠だけ。取れなかった枠は番号をまとめて1行）、入りきらなければ「（続き）」のページ。増えた・なくなったページは片側の画像とページ全体の枠。201件目からは載せず、表紙と一覧でそう書く。表紙に詳細の始まるページを書き、総ページ数は表紙＋一覧＋詳細でサーバーが決める。
- `Get-PackChangeReportVisualText`: 「アプリの『くわしく見る』で確認できます」をやめ、「変更 3か所・追加 1か所（詳細 p.5）」のように枠の数と詳細ページの番号を書くようにした。詳細の無い行は「変更箇所を特定できませんでした（ページ全体を確認してください）」、上限を超えた行は「詳細は省略しました（…）」。
- 一覧のセルの`.clip`（3行で黙って切る）をやめた。行の高さを中身の長さから見積もり（`Get-PackChangeReportTextUnits`・`Get-PackChangeReportLineCount`）、見積もった高さでページを分ける（`Split-PackChangeReportPages`。短い行だけなら今までどおり1ページ12行）。1つの欄だけで1ページを超える長さの文字は「…（長いため省略しました）」と分かる形で短くする（`Limit-PackChangeReportText`）。欄の幅を 12/12/24/27/25% にした。
- `details`の検証（新規`ConvertTo-PackChangeReportDetails`。§6 リスク6）: `POST /api/v2/outputs/changes/report`の本文の`details`を`Start-PackChangeReportJob`が比べ直した結果と突き合わせ、実在する`rowKey`（内容が変わった行だけ。大文字・小文字も区別）で、版（`fromVersionId`・`toVersionId`）と原稿内のページ番号（`beforePageNumber`＝`fromSourcePageNumber`・`afterPageNumber`＝`toSourcePageNumber`）が行と同じものだけを、表示用の座標（数値だけ。0〜1 に丸め、はみ出しを削る）と文字（制御文字を除き 200 字まで）に整えてジョブの入力に入れる。種類は4つだけ、枠は1行 30 件まで、200 件まで、全体の見積もり 2MB まで。作成ジョブも入力ファイルの`details`を同じように突き合わせ直す。要求の中では画像を作らない。変更前後の文字・名前は`ConvertTo-PackChangeHtmlText`で必ずエスケープする。
- 画像（`Invoke-PackChangeReportJobCore`→新規`Invoke-PackChangeReportImages`）: 作成ジョブが、アーカイブに記録された版の原稿の変換PDF（`Resolve-DiffContentPdfPath`。別の版に代えない）から、差分画面のサーバー側の画像化`Invoke-DiffImageBatchGeneration`（`$Dpi`を足し、変更点PDFは 96dpi 相当の`$Script:PackChangeReportImageDpi`）で前後のページを PNG にし、TEMP の作業フォルダーの`img\`に置いて`report.html`から相対パスで読む。同じ原稿・シートの組み合わせは1件にまとめる。画像を作るあいだは使う版に lease を取り（新規`New-PackChangeReportLeases`。`New-DiffJobLeases`と同じ順にロックを持つ）、作り終えたら`finally`で外す（PR4 の「画像を使わないので lease を取っていない」は解消）。画像を作れなくても変更点PDFは作り、表紙に「n ページは画像を用意できなかったため…」と書き、ジョブの`warnings[]`に理由を残す。
- 予備の枠（§3.3 案 A）: `details`の無い・使えない行は、同じバッチが返す、行と同じ前後のページどうしの画素比較の枠で埋め、「枠は、前回と今回のページの画像の違いから自動で検出した範囲です。」と書く（`New-PackChangeReportDetailPage`）。`meta.json`に`detailSource`（`browser`／`server`／`mixed`／`none`）と`detailPageCount`を残し、`Get-PackChangeReportState`の`report.detailSource`で返す。画面（`packChangeReportView`→新規`packChangeReportDetailNote`）は`server`・`mixed`のとき「（一部の）ページの詳細の枠は、画像の違いから自動で検出した範囲です。」を変更点PDFの欄に添える。
- 座標の換算（§6 リスク2）: 枠は前後のうち大きい方の寸法（左上合わせ）に対する割合で受け取り、前後それぞれの画像の寸法（PNG の IHDR から読む。新規`Get-PngImageSize`）に対する割合に換算して描く（`ConvertTo-PackChangeReportImageBox`）。用紙サイズが前後で違ってもずれず、画像に入らない枠は描かない。
- `Compare-PackArchivePageMaps`: 行に`fromSourceId`・`fromSheetName`（前回のページの原稿とシート名）を足した。原稿の差し替え・シート名の変更があっても前回の画像を前回の原稿・シートから作るため。足しただけなので`PackChangeAlgorithmVersion`は 2 のまま。これらの無い古い`summary.json`では、同じ原稿と分かる行（くわしく見られる行・なくなった行）だけ今回の原稿・シート名で前回を引き、それ以外は前回の画像を作らない（`Get-PackChangeReportImageSides`）。
- `Get-PackChangeReportTimeoutSeconds`: 詳細ページの画像の枚数を数えに入れた（60秒＋一覧1件 0.5 秒＋画像1枚 1.5 秒、最大 10 分）。
- 画面側: 「変更点をPDFにする」（`createPackChangeReport`）と共有コピーの確認画面からの作成（`createPublishChangeReports`）は、PR-B1 で入れた`collectPackChangeReportDetails`の結果を`details`として送る経路のまま（どちらもサーバーが読むようになった）。
- テスト: `app/tools/pack-change-selfcheck.ps1`に、`details`の検証（JSON を通した形で、実在しない・内容の変わっていない・増えた行の`rowKey`、大文字違い、版やページ番号の違い、2件目、種類の大文字違い・不正な種類、範囲外の座標の丸め、文字列の座標、200字の切り詰め、30件の上限、全体の大きさの上限、壊れた入力）、座標の換算（半分の大きさの画像・画像の外の枠）、詳細ページの中身（追加は今回だけ・変更は両方、一部だけ表示の注記、予備の枠の印、特定できないときの文言、画像の無いとき、増えたページのページ全体の枠、`detailSource`）、HTML（総ページ数・詳細ページの番号・見出し・画像・枠の座標と番号・文字の一覧・`<script>`を含む変更後の文字のエスケープ・「くわしく見る」と`line-clamp`が無いこと・表紙の案内）、長い名前で行の高さが伸びてページが分かれること・1ページを超える欄の省略、高さでのページ割り、続きのページと 20 を超える番号、200件の上限、詳細を作る行の種類、前回の画像の原稿・シート、待ち時間、偽の画像化・lease・変換PDFの解決で作成ジョブを通し、画面の計算の枠と文字・用紙サイズ違いの換算・解像度・記録された版・lease を外すこと・画像の枚数を含む待ち時間・予備の枠への切り替え・版の違う`details`を使わないこと・画像を作れないときも作成して伝えること・版 1 の作成済みPDFを作成済みにしないことを足した（PowerShell が無い環境では未実行。Windows の実機で確認する項目）。`tests/pack-change-view-regression.mjs`に`detailSource`の表示を足した。`app/tools/selfcheck.py`に、「くわしく見る」の案内が`server.ps1`に無いこと、`PackChangeReportVersion = 2`、一覧で切らないこと、HTML が純粋なまま（画像を読まない）であること、`details`の検証の要素、要求の中で画像化しないこと、ジョブが検証し直した`details`から詳細を作ること、画像が記録された版から lease の下で作られ`finally`で外すこと、最新の版に代えないこと、作業フォルダーの PNG だけを参照すること、座標の換算、画面の`detailSource`の表示、`fromSourceId`・`fromSheetName`の静的検査を足した。
- `docs/API.md`: 変更点PDFの中身（ページごとの詳細・一覧の書き方・`.clip`をやめたこと）、`PackChangeReportVersion` 2 で作成済みのものは作り直しが必要なこと、`details`のサーバーでの検証、画像の作り方と lease、予備の枠、座標の換算、待ち時間、`meta.json`の`detailSource`・`detailPageCount`、`report.detailSource`、`pages[].fromSourceId`・`fromSheetName`を書き、「ページごとの画像はまだ載せません」を消した。
- 実機で確かめること: Edge で画像 200 ページ分（前後 400 枚）を印刷したときの時間とファイルの大きさ、日本語と空白の入ったパス、2000 ページの一式。
- 見開きの`buildSpreadLayout`と頁・左右をサーバー値で決める契約には手を入れていない（詳細ページの頁・左右も`pages[]`の値のまま）。three.js／WebGL は使っていない。PowerShell 5.1 で使えない構文は使っていない（`?.`・`??`・三項演算子なし）。`diff-worker.js`とその`?v=`、`style.css`は変えていない。
- RuntimeVersion `2026.10.30.29`、`app.js` `v20261030_v217`へ更新した。

## 提出用PDF一式の変更点: 「くわしく見る」の計算を画面から切り離し、変更点PDF用に集めるようにした・比べる版を提出用PDFに入った版に固定した（2026-11-02）

- 目的: 変更点PDFに「ページごとの詳細」（前回・今回の画像と変更／追加／削除の枠、文字の変化）を載せる準備として、アプリの「くわしく見る」で見た枠とまったく同じものを、画面を開かずに行ごとに集められるようにする。あわせて、比べる版が提出用PDFに実際に入った版（アーカイブの`metadata.sourceWorkbooks[].versionId`）と食い違う問題を直す（「くわしく見る」は、同じ snapshot を後で描き直した新しい版と比べることがあった）。変更点PDFの中身（HTML・`PackChangeReportVersion`）はまだ変えていない。サーバーは送られた`details`をまだ読まない。
- `app.js`: `buildDiffBrowserPage`から、画面に依存しない計算`computeDiffPageResult(sheet,pageIndex,{isStale,onProgress,source})`を切り出した。`buildDiffBrowserPage`は表示の通し番号（`diffBrowserRenderSerial`）と進み具合の帯（`setDiffBrowserProgress`）をつないで呼ぶだけ。計算が読むもの（原稿・2つの版・PDF と文字のキャッシュ・描画中のタスク・画素比較）は`source`（`newDiffComputeSource`／差分画面用の`diffViewComputeSource`）で渡し、`fetchDiffPdfDocument`・`renderDiffPdfPage`・`extractDiffPdfTextItems`・`extractDiffPdfDocumentTextPages`・`diffHistoryPdfParams`・`diffPdfDocumentKey`もそれを受けるようにした（省略時は今までどおり差分画面の状態）。画素比較が失敗した結果には`analysisFailed`を付けた。差分画面の表示は変えていない。
- `buildNumericTextDiffResult`・`buildTextFragmentDiffResult`の枠に、変更前後の文字`beforeText`／`afterText`（`diffRegionText`。200字まで）を足した。表示には使わない。
- 新規`collectPackChangeReportDetails`: `pages[]`のうち内容が変わった（かもしれない）くわしく見られる行を最大200件選び（`packChangeDetailTargets`）、原稿ごとに`GET /api/history/diff-detail`を行の版を指定して1回だけ読み、比較の版が行の版と同じときだけ（`packChangeDetailMatchesRow`）、シートとページ（`toSourcePageNumber`＝`pages[].afterPageNumber`。出力ページ番号では引かない。`packChangeDetailPage`）を引いて`computeDiffPageResult`を回す。結果は`{rowKey, fromVersionId, toVersionId, sheetName, beforePageNumber, afterPageNumber, width, height, status, changedRatio, regionCount, regions:[{kind, before, after, beforeText, afterText}]}`（`packChangeDetailEntry`。座標は0〜1、種類は4つ、枠は30件まで）。全体はサーバーの要求本文の上限（1MB）より小さい768KBまでに収め、入りきらない行は外す（`packChangeDetailsWithinBudget`）。計算に失敗した行は送らない。途中で組み合わせを切り替えたら null を返す。画素比較は差分画面とは別の Worker（`createDiffAnalysisSession`）と別の PDF キャッシュで行い、差分画面を開いたり閉じたりしても止まらない。
- `createPackChangeReport`・`createPublishChangeReports`: ジョブを始める前に`collectPackChangeReportDetails`を回し（進み具合「変わったページを比べています（n / N ページ）」を変更点PDFの欄、共有コピーの流れでは通知に出す）、本文に`details`を足した。集めている間に組み合わせを切り替えた・閉じたら作成を始めない。集めること自体に失敗しても`details: []`で作成は続ける。
- 版の固定: `GET /api/history/diff-detail`に任意の`fromVersionId`／`toVersionId`を足した（`Get-DiffDetail`→`Get-DiffDetailContext`→新規`Resolve-DiffHistoryVersionId`）。指定があれば`Get-PreferredHistoryRenderVersion`を使わず、その snapshot に存在し画像ハッシュと変換PDFがそろった版のときだけその版を使い、そうでなければ別の版に代えずに「比べられない」を返す（`Resolve-DiffContentPdfPath`と同じ考え方）。版を指定したときは同じ snapshot の別の版どうしも比べられる。片方だけ・履歴版なしの指定は 400。ローカルの比較情報のキャッシュ（`Get-LocalDiffDetailCacheIdentity`）も同じ版で引く。`POST /api/history/diff-review`も本文の`fromVersionId`／`toVersionId`で同じ比較を確かめる。画面は`openPackChangeDetail`（`packChangeDetailRange`）が行の`fromVersionId`／`toVersionId`を渡し、`diffViewState`・`diffDetailPath`・`toggleDiffSheetReviewed`がそれを使う。今の画面の「くわしく見る」も提出用PDFに入った版で開くようになった。
- `Compare-PackArchivePageMaps`: 行に`rowKey`（`<項目のキー>#<項目内の順番>`。出力ページ番号を含まない）と`toSourcePageNumber`／`fromSourcePageNumber`（原稿の変換PDFの中のページ番号）を足した。`$Script:PackChangeAlgorithmVersion`を 2 にし、作成済みの`summary.json`は作り直す（作成済みの変更点PDF・`PackChangeReportVersion`はそのまま有効）。
- テスト: `tests/diff-regression.mjs`に、numeric・text-fragment（追加・削除・変更）の枠が変更前後の文字を持つこと、200字で切ること、偽の PDF.js と偽の画素比較で`computeDiffPageResult`と`buildDiffBrowserPage`の結果が同じこと、計算が文字照合まで進むこと（文字照合を外すと落ちる）、計算が差分画面の進み具合・キャッシュ・描画タスクに触らないこと、古くなったら null を返すこと、画素比較の失敗に`analysisFailed`が付くことを足した。`tests/pack-change-view-regression.mjs`に、`diffDetailPath`の版の付け方、対象の選び方（増えた・なくなった・ずれただけ・くわしく見られない・版の無い行は送らない、200件の上限）、行 → シート・ページの引き方（複数ページのシート・途中に追加ページがある対応表・前回の名前・対応表の無いシート。出力ページ番号で引くと落ちる）、版の違う比較を使わないこと、送る形（座標の丸め・種類・30件の上限・`regionCount`）、大きさの上限、原稿ごとに比較情報を1回だけ版を指定して読むこと、計算の失敗・例外の行を送らないこと、進み具合、Worker を閉じること、途中で組み合わせを切り替えたら何も返さないこと、「変更点をPDFにする」・共有コピーの流れで集めてから`details`付きで作成を始めること、集めている間に切り替えたら作成を始めないこと、集めることに失敗しても作成は続けること、「くわしく見る」が版を渡すことを足した。`tests/history-compare-review-regression.mjs`に、版を指定して開くと要求に版が入り版だけ違う開き方を別のペアとして扱うこと、指定を持ち越さないこと、「確認済み」の保存に同じ版を送ることを足した。`app/tools/pack-change-selfcheck.ps1`に、`rowKey`が前のページの増減で変わらず一意であること、`toSourcePageNumber`／`fromSourcePageNumber`が原稿の途中から載せた項目でも原稿内のページ番号であること（古い形式の版も）、増えた・なくなったページの片側が`null`であること、`algorithmVersion`が 2 であることを足した（PowerShell が無い環境では未実行。Windows の実機で確認する項目）。`app/tools/selfcheck.py`に、計算が画面（`$(`・`setDiffBrowserProgress`・`diffBrowserRenderSerial`・`diffViewState`）に触らないこと、`buildDiffBrowserPage`が包むだけであること、収集の安全策（別の Worker・版の照合・失敗を送らない・大きさの上限が 1MB 未満・200件）、作成の前に集めること、版を別の版に代えないこと（`Resolve-DiffHistoryVersionId`・`Get-DiffDetailContext`が`Get-PreferredHistoryRenderVersion`を直接使わない・ルートが版を読む）、`rowKey`と原稿内ページ番号、`PackChangeAlgorithmVersion = 2`の静的検査を足した。
- `docs/API.md`: `GET /api/history/diff-detail`の`fromVersionId`／`toVersionId`、`POST /api/history/diff-review`の同じ指定、`GET /api/v2/outputs/changes`の`pages[].rowKey`・`toSourcePageNumber`・`fromSourcePageNumber`と`algorithmVersion` 2、`POST /api/v2/outputs/changes/report`の`details`（形・上限・選び方。サーバーはまだ読まない）を書いた。
- 見開きの`buildSpreadLayout`と頁・左右をサーバー値で決める契約には手を入れていない（頁・左右は`pages[]`の値のまま）。three.js／WebGL は使っていない。PowerShell 5.1 で使えない構文は使っていない。`diff-worker.js`とその`?v=`、`style.css`は変えていない。
- RuntimeVersion `2026.10.30.28`、`app.js` `v20261030_v216`へ更新した。

## 差分画面: 計算方法の補足文を消し、メッセージ欄をPDF画像に重ねないようにした（2026-11-02）

- 目的: 原稿単位の比較画面（`#diff-modal`）で、`#diff-state-message` が左右のPDF画像の上端にほぼ不透明な帯として重なり、表題・見出し行・日付などページ上部の変更箇所を隠していた。しかも中身は「PDF内の文字情報を照合し、…を補足しました。」のような計算方法の説明で、利用者には要らなかった。変更点PDF（`server.ps1`）には元から出ていない。
- `selectDiffSemanticResult`: `mode` が `numeric`・`row`（ページ単位と文書全体）・`layout`・`text-fragment`・`numeric-supplement` のときの「〜を照合し、〜しました。」6件の `message` を空にした（`mode` と枠は変えていない）。`document-reflow` は枠が0件になる理由なので、「このページの変更は別のページにあります（改ページで移動しただけです）。」に短くして残した。
- `buildDiffBrowserPage`: `analysis.fallbackUsed`／`analysis.alignmentAdjusted` のときの計算方法の説明を出さないようにし、描画ノイズとして枠を外したときの文を「このページに目に見える変更はありません。」にした。状態を知らせる文（位置を絞り込めないためページ全体を強調、同じ原稿内の別ページに変更あり、ページサイズ違い、`mappingMessage`、比較できない理由、エラー）はそのまま残した。
- `style.css`: `.diff-state-message` を `position:absolute; z-index:6; inset:…` から通常の流れ（`position:static; flex:none; margin:8px 12px 0`）に変え、見出しを避けるための `inset:52px 12px auto` の上書きを消した。どの文が出ても画像の表示欄より上に1行として並び、画像に重ならない。
- テスト: `tests/diff-regression.mjs` に、既存の各ケース（numeric・text-fragment・row・重複行・横並びの表・文書全体の row・layout・rich report の row／numeric・image）で `message` が空であること、`document-reflow` が枠0件で短い文を返すことを足した。`app/tools/selfcheck.py` から補足文そのものを要求していた3か所（数値の照合・行の照合・ノイズ除外）を外し、代わりに `message` に「照合し」を含む文を書くこと・計算方法の説明4種を禁止し、残す状態メッセージの存在、`.diff-state-message` が `position:static` で `position:absolute`／`fixed`・`inset`・`z-index` を持たないこと、回帰テストの存在を検査するようにした。
- `docs/API.md` の `GET /api/history/diff-detail` に、`message`／`mappingMessage` を画像に重ねず表示し、ブラウザ側の計算方法の説明は出さないことを書いた（応答の形は変えていない）。`diff-worker.js` とその `?v=` は変えていない。
- 見開きの `buildSpreadLayout` と頁・左右をサーバー値で決める契約には手を入れていない。three.js／WebGL は使っていない。PowerShell の変更は無い（PowerShell 5.1 で使えない構文は入れていない）。
- RuntimeVersion `2026.10.30.27`、`app.js` `v20261030_v215`、`style.css` `v20261030_v131` へ更新した。

## 提出用PDF一式の変更点: 変更点PDFを共有用フォルダーへ提出用PDFといっしょにコピーできるようにした（2026-11-02）

- 目的: 出力先ごとの変更点PDF（前回共有用フォルダーへコピーした版 → 今の提出用PDF）を、既存の「共有用フォルダーにコピー」と同じ発行フォルダーへ提出用PDFと一緒に入れ、受け取った人が前回の提出からの変更を紙やPDFで確かめられるようにする。確認画面の「変更点PDFもいっしょにコピーする」は最初からチェックあり。組み込み一式は版を保存していないので対象外のまま。
- `Publish-DocumentPackPdfToShared`／`Publish-DocumentPackPdfToSharedLocked`／`Publish-DocumentPackAllPdfsToShared` に `[bool]$IncludeChangeReports`（既定 false）を足した。発行の経路は1本のままで、提出用PDFの確認（最新か・ハッシュ・ファイル名の重複）がすべて通った後で、出力先ごとに `Resolve-PublishableChangeReport` を通ったものだけ `$entries` に `kind='change-report'` の項目として足す。作業用の隠しフォルダーでのコピーとハッシュの照合、名前の切り替え、隠し属性を外す処理（`Clear-PublishHiddenAttribute`）は変更点PDFにもそのままかかる。変更点PDFの名前（`<提出用PDFの名前>_変更点.pdf`）も `$usedFileNames` の重複確認に入れる。出力のロックを持っている間に変更点PDFは作らない。条件に合わない出力先は提出用PDFだけをコピーし、応答の `changeReportsSkipped[]` に理由を返す。同梱したものは `changeReports[]` と `files[].changeReport` に返す。
- `final.published` イベント（と発行記録 `exports/publish-records`）に `changeReport`（`fromBuildId`・`toBuildId`・`fileName`・`destination`・`sha256`）を足し、同梱した変更点PDFごとに `final.change-report.published` を書くようにした。
- 新規 `Resolve-PublishableChangeReport`: 「前回コピーした版 → 今の版」のフォルダー（`exports\change-reports` の下だけ）を見て、①`toBuildId` が今の `buildId` と同じ、②`toOutputPdfSha256` が今の `outputIntegrity.sha256` と同じ、③`fromBuildId` が前回コピーした版と同じ（好きな2回で作ったものは付けない）、④`report.pdf` の中身が `reportSha256` と同じ（作成の版も同じ）、をすべて満たすときだけ ok。
- `POST /api/v2/outputs/publish`・`publish-all` の本文に `includeChangeReports`（省略時は false。古い画面からの呼び出しは今までどおり）。`GET /api/v2/outputs/changes` の `report` に `attachable`（同梱できる組み合わせか）を足し、`publishable` をコピーのときと同じ `Resolve-PublishableChangeReport` で決めるようにした（`Get-PackChangeSummary`）。`reason` の `copy-not-available` をやめ、`publishable`・`not-attachable` を足した（`Get-PackChangeReportState` は作成済みかどうかだけを返し、`reason` は `created`）。
- 画面: `confirmAction` にチェック欄（`check`。`#confirm-check-wrap`・`#confirm-check`・`#confirm-check-label`、`confirmCheckState`）を足した。`publishFinalVolume`・`publishAllFinalVolumes` は、出力先ごとに既定の組み合わせの変更点を読み（`loadPublishChangeReportPlan`・`publishChangeReportPlan`）、`report.attachable` の出力先があれば確認画面に「変更点PDFもいっしょにコピーする」（チェックあり）を出す（`confirmPublishChangeReports`）。まだ作っていなければボタンを「変更点PDFを作ってからコピーする」にし、先に作ってから（`createPublishChangeReports`・`runPackChangeReportJob`）`includeChangeReports:true` でコピーする。作れなかったときは何もコピーせず、チェックを外せば提出用PDFだけをコピーできると伝える（`preparePublishChangeReports`）。付けられるものが無ければ今までどおり確認なしでコピーする。コピーの通知に同梱した変更点PDFの名前と、付けなかった理由（はじめての出力先などの当たり前の理由は除く）を添える（`publishChangeReportNote`）。変更点の画面の変更点PDFの欄に、共有コピーへ同梱できるかを書く（`packChangeReportCopyNote`）。
- テスト: `app/tools/output-publish-selfcheck.ps1` に、はじめてのコピーでは付けないこと、前回コピーした版 → 今の版の変更点PDFが同じ発行フォルダーに入り中身が一致すること、隠し属性を変更点PDFでも外すこと、`final.published` の `changeReport` と `final.change-report.published`・発行記録、`includeChangeReports` の省略時は付けないこと、古い `toBuildId`（条件1）・好きな2回（条件3）・記録の `toBuildId`／`fromBuildId` の食い違い・別の提出用PDF（条件2）・作った後に差し替えた変更点PDF（条件4）は付けないこと、提出用PDFが手で差し替えられていたら（M-2）変更点PDFも含めて何もコピーしないこと、変更点PDFのコピーが一致しなければ何も残さず失敗すること、まとめてコピーで付けられる出力先だけに付け理由を返すこと、同じ版をもう一度コピーしても付けないことを足した。`app/tools/pack-change-selfcheck.ps1` に、既定の組み合わせが `attachable` で作成済みなら `publishable` になりコピーの確認と食い違わないこと、好きな2回で作ったものは `not-attachable`、提出用PDFを書き換えたら同梱できると言わないことを足した。`tests/pack-change-view-regression.mjs` に、付けられる組み合わせだけを候補にすること、確認画面のチェックが最初から入っていること、作成済みなら作らずにコピーすること、未作成なら作ってからコピーすること（ボタンの文言も）、作れなければコピーしないこと、チェックを外すと作らずに提出用PDFだけをコピーすること、キャンセル、付けられるものが無ければ確認なしでコピーすること、欄と通知の文言を足した。`app/tools/selfcheck.py` に、同梱が発行の1経路を通り既定で行わないこと、コピーの中で作らないこと、提出用PDFの確認の後で足すこと、4条件の部品、経路の `includeChangeReports`、確認画面の部品の静的検査を足した。共有フォルダーがネットワーク上のときの実際のコピーは Windows の実機の確認項目。
- 見開きの `buildSpreadLayout` と頁・左右をサーバー値で決める契約には手を入れていない。three.js／WebGL は使っていない。PowerShell 5.1 で使えない構文は使っていない。
- RuntimeVersion `2026.10.30.26`、`app.js` `v20261030_v214`、`style.css` `v20261030_v130` へ更新した。

## 提出用PDF一式の変更点: 変更点を確認用のPDF（変更点PDF）にできるようにした（2026-11-02）

- 目的: 出力先ごとの変更点（前回共有用フォルダーへコピーした版 → 今の提出用PDF）を、パソコンに慣れていない人にも紙やPDFで渡せるよう、確認用のPDFとして出力する。中身は表紙と変更一覧で、ページごとの画像はまだ載せていない。共有用フォルダーへの同梱もまだ入れていない（`report.publishable` は常に false）。組み込み一式は版を保存していないので対象外のまま。
- 新規 `POST /api/v2/outputs/changes/report`（`Start-PackChangeReportJob`）: 画面に出ている2つの版（`fromBuildId`・`toBuildId` の両方が必須）で作成ジョブ（`jobType='change-report'`）を始める。作成済みなら作り直さず、同じ組み合わせの作成中のジョブがあれば起動ロックの中でそれに合流する。子プロセスは `Start-HiddenPowerShellChild` で `server.ps1 -ChangeReportJobPath`（新しい起動引数。`Invoke-PackChangeReportJobFromFile`）を動かし、状態は `GET /api/v2/outputs/changes/report/status`（既存の `Read-RenderJobStatus`）で読む。作成は組み合わせごとの生成ロックで1本にまとめる。この回は画像を使わないので、原稿の版の lease（`New-DiffJobLeases`）は取っていない（アーカイブは掃除されない）。`launch.ps1` の古い UI サーバーの掃除の対象から `-ChangeReportJobPath` の子を外した。
- 新規 `New-PackChangeReportHtml`（副作用なし）: 表紙（一式名・出力先名、比べた2つの版の出力日時・ページ数・共有用フォルダーにコピーした日時と発行フォルダー名・出力ファイル名、まとめの数字、「このPDFは確認用です。提出物ではありません。」）と変更一覧（今回 p.／左右・前回 p.／左右・原稿名 / シート名・変わったこと・見た目の変化）。全ページの上に「確認用」、下に「変更点 n / N」。1ページの行数を固定（`$Script:PackChangeReportRowsPerPage`=12。1行は3行分の高さ）して総ページ数をサーバーで決める。変わっていないページは載せず、前のページの増減でずれただけのページは `Get-PackChangeReportEntries` で「p.15〜p.34 は前のページが増えたため2ページ後ろにずれました」の1行にまとめる（ずれて左右が入れ替わったページはまとめない）。変更が無ければ「変わったページはありません」の表紙1枚。原稿名・シート名・一式名は `ConvertTo-PackChangeHtmlText`（`WebUtility.HtmlEncode`）でエスケープする。頁・左右は `pages[]` の値だけで書き（`Get-PackChangeReportPageLabel`）、左右の記録が無い版では頁番号だけにし、左右の入れ替わりの数も書かない。
- 新規 `Invoke-EdgePrintToPdf`／`Get-EdgePrintToPdfArguments`: 既存の `Get-EdgeExecutablePath` で Edge を探し、`Invoke-NativeCapture` で `--headless --disable-gpu --no-first-run --user-data-dir=<TEMP の専用フォルダー> --no-pdf-header-footer --print-to-pdf=…` を実行する（専用プロファイルは毎回作って消す）。HTML は TEMP の短い作業フォルダー（`rb-chg-<guid>`）で印刷する。待ち時間の上限は件数に比例（`Get-PackChangeReportTimeoutSeconds`: 60秒＋1件0.5秒、最大 `$Script:EdgePrintMaxTimeoutSeconds`=600秒）。`timedOut` を読んで「時間内に終わりませんでした」（`code=timeout`）と返し、Edge が正常終了しても PDF が無い・先頭が `%PDF-` でなければ「この PC では変更点PDFを作れませんでした。…『Edge のヘッドレス印刷』が使えるか確認してください。」（`code=no-pdf`）、Edge が無ければ `code=edge-missing`。Edge の出力はジョブの `errors[].edgeLog` に残す。`selfcheck.py` の「`Invoke-NativeCapture` には名前の付いた上限を渡す」の一覧に `$Script:EdgePrintMaxTimeoutSeconds` を足した。
- 保存先は既存の `Get-PackChangeReportDir`（`exports\change-reports\<packId>\<targetId>\<from>__<to>\`）で、`report.pdf`・`report.html`・`meta.json` を置く。`report.pdf` は一時名で書いてから名前を変え、`meta.json` を最後に書く。ローカルの出力フォルダーにはコピーしない。新規 `Get-PackChangeReportState`: `meta.json` の両方の `outputPdfSha256`・`reportSha256`（`report.pdf` の実際のハッシュ）・`reportVersion` が合うときだけ作成済み。見た目のハッシュがそろう前に作ったものは、そろった後は `outdated`。`GET /api/v2/outputs/changes` の `report` を `{ exists, reportId, fileName（<提出用PDFの名前>_変更点.pdf）, createdAt, publishable:false, reason }` で返すようにした。
- 新規 `POST /api/v2/outputs/changes/report/file`（`Resolve-PackChangeReportFile`）: `action=open` で PDF を返し、`action=reveal` で保存先フォルダーを開く。`exports\change-reports` の外と、記録と中身の合わない PDF は開かない。
- 画面: 変更点の画面（`#pack-change-modal`）に「変更点をPDFにする」・進み具合・「開く」「フォルダーを開く」を足した（`packChangeReportBody`・`packChangeReportView`・`renderPackChangeReport`・`createPackChangeReport`・`openPackChangeReport`・`revealPackChangeReport`）。作るのは画面に出ている組み合わせで、既定の組み合わせでも buildId を両方送る。作成中に組み合わせを切り替えたり閉じたりしたら、そのジョブの状態では画面を書き換えない（`packChangeOpenSerial` と要求パスの照合。`loadPackChanges` で作成中の表示を捨てる）。PDF は提出用PDFとは別のタブ（`reportbinder-change-report`）で開く。Edge で作れなかったときはサーバーの説明をそのまま出し、画面の一覧はそのまま使える。
- テスト: `app/tools/pack-change-selfcheck.ps1` に、HTML のエスケープ（`<script>` を含む原稿名・一式名）、ずれただけのページを1行にまとめ変わっていないページを載せないこと、ずれて左右が入れ替わったページを残すこと、左右の記録が無い行に左右を書かないこと、全ページの「確認用」と「変更点 n / N」、行数が多いときのページ割り、変更なしの1枚、左右の記録が無い版で左右の数を書かないこと、Edge の引数（専用プロファイル必須）、待ち時間の比例と上限、偽の Edge での成功・時間切れ・PDF を書かない終了（古い PDF が残らないこと、毎回別のプロファイルを使い後で消すこと）、作成ジョブの本体（保存先・出力フォルダーへコピーしないこと・比例した上限）、作成済みなら作り直さないこと、版の省略と組み込み一式を拒むこと、ハッシュのそろわないうちに作ったもの・別の提出用PDFについてのもの・すり替えた PDF を作成済みにしない・開かないこと、作り直し、Edge の失敗でジョブが失敗し作成済みの記録を残さないことを足した。`tests/pack-change-view-regression.mjs` に、作成要求が画面の2つの版を送ること、作成中に2本目を始めないこと、組み合わせを切り替えた後・閉じた後のジョブの状態で描かず前の組み合わせのPDFを新しい組み合わせで出さないこと、失敗の説明、欄の出し分けを足した。`app/tools/selfcheck.py` に、経路の存在、作成を要求の中でしないこと、Edge に専用プロファイルを渡し `timedOut` と PDF そのものを確かめること、HTML が純粋な関数で左右を決めないこと、`meta.json` を最後に書くこと、作成済みの判定の条件、画面の部品と古いジョブの照合の静的検査を足した。Edge の実際の印刷（起動中の Edge がある・管理ポリシー・日本語と空白の入ったパス・2000ページ）は Windows の実機の確認項目。
- 見開きの `buildSpreadLayout` と頁・左右をサーバー値で決める契約には手を入れていない。three.js／WebGL は使っていない。PowerShell 5.1 で使えない構文は使っていない。
- RuntimeVersion `2026.10.30.25`、`app.js` `v20261030_v213`、`style.css` `v20261030_v129` へ更新した。

## 提出用PDF一式の変更点: 出力先ごとの変更点を画面で見られるようにした（2026-11-02）

- 目的: 前の回で足した `GET /api/v2/outputs/changes` を使い、出力先ごとに「前回共有用フォルダーへコピーした版」と「今の提出用PDF」の違いを、ページ番号と左右つきで画面に出す。この回は画面だけで、サーバー・API は変えていない。変更点PDFの作成・共有コピーへの同梱はまだ入れていない（「変更点をPDFにする」ボタンも出していない）。
- 出力先カード（`renderFinalOverview`・`renderVolumeLinks`）に「前回コピーしたときからの変更点を見る」（`data-final-changes`）を足した。出し分けは `packChangeEntryState`: その出力先の保存済み出力が2つ以上あるときだけ出し、1つだけなら「はじめての出力なので、比べるものがありません。」と小さく出す。まだ共有用フォルダーにコピーしていない出力先では文言を「前回の出力からの変更点を見る」にする。組み込み一式（版を保存していない）・保存済み出力の一覧がまだ届いていない・別の一式の一覧のときは何も出さない。
- 新しいモーダル `#pack-change-modal`（`openPackChanges`・`loadPackChanges`・`renderPackChanges`・`closePackChanges`）: 上に前回／今回の版の帯（コピーした日時・出力日時・ページ数・発行フォルダー名。今の提出用PDFが最新でなければ「最後に出力した版」）、サーバーの `notes` の案内文、まとめの数字（差分詳細の `.diff-summary` と同じ見た目の丸ボタンで、押すとその分類だけに絞り込む）、今回のページ番号順の一覧（「今回 p.12（右）← 前回 p.10（右）」・原稿名 / シート名・変わったこと・行の説明）。変わっていないページと、前のページの増減でずれただけのページ（`shiftOnly`）は最初は折りたたみ、件数を出して「変わっていないページ・ずれただけのページも表示」で出す。ずれた結果左右が入れ替わったページは隠さない。左右の丸ボタンは、両方の版に左右の記録があるとき（`hasSides`）だけ出す。
- 頁番号・左右はアーカイブに記録されたサーバーの値（`toPage`／`toSide`／`fromPage`／`fromSide`）をそのまま出し、左右の記録が無い古い形式の版では頁番号だけを出す（`packChangePageLabel`。頁番号の奇数・偶数から左右を推定しない）。原稿名・シート名はエスケープする。
- 「ほかの版と比べる」: 同じ出力先の保存済み出力から「比べる元」「比べる先」を選んで比べ直す（`comparePackChangeVersions`）。同じ版どうしは要求しない。逆向きに選んだときの入れ替えはサーバーの `notes` で知らせる。既定でない組み合わせのときは「前回コピーした版と比べる」で戻せる。
- 提出用PDF画面の「保存済み出力」（`loadFinalArchives`）の各行に「今の提出用PDF」「前回コピーした版」「共有にコピー済み」の印と「今の版と比べる」（`fromBuildId` だけを指定。今の版そのものの行には出さない。相手の決め方は `packChangeDefaultToBuildId` でサーバーの既定と同じ）を足した。一覧は `finalArchivesState` に覚え、読み込み中に一式を切り替えたら前の一式の一覧で上書きしない。
- 「くわしく見る」（`openPackChangeDetail`）: `detailAvailable` の行だけに出し、既存の原稿単位の比較画面を `openDiffDetail(sourceId, ボタン, { fromSnapshotId, toSnapshotId })` で開く。差分詳細（z-index 110）は変更点の画面の上に開き、Escape・Tab の閉じ込めは差分詳細を先に扱う（`isAnyModalOpen` にも足した）。
- 比べる組み合わせを切り替えたとき、前の組み合わせの応答（成功・失敗とも）や閉じた後に届いた応答で画面を上書きしない。`openDiffDetail` と同じく通し番号（`packChangeOpenSerial`）と要求パスが開いたときと同じ場合だけ描く。
- 新しい `tests/pack-change-view-regression.mjs`（app.js の実物の関数を取り出して動かす）: 新しい比較の後に届いた古い成功・失敗応答と閉じた後の応答で描かないこと、同じ版どうしを要求しないこと、「くわしく見る」が `sourceId`・前回の版・今回の版の順で `openDiffDetail` を呼び `detailAvailable` でない行では呼ばないこと、左右の記録が無いページで左右を出さないこと、名前のエスケープ、折りたたみと絞り込み、左右の丸ボタンの出し分け、出力先カードの入口の出し分け、「今の版と比べる」の相手を確かめる。`app/tools/selfcheck.py` から実行し、モーダルの部品・入口・古い応答の照合・Escape の順の静的検査を足した。
- 見開きの `buildSpreadLayout` と頁・左右をサーバー値で決める契約には手を入れていない。three.js／WebGL は使っていない。PowerShell 5.1 で使えない構文は使っていない（PowerShell は変えていない）。
- RuntimeVersion `2026.10.30.24`、`app.js` `v20261030_v212`、`style.css` `v20261030_v128` へ更新した。

## 提出用PDF一式の変更点: 前回コピーした版と今の版のページごとの違いを計算する API を足した（2026-11-02）

- 目的: 出力先ごとに「前回共有用フォルダーへコピーした提出用PDF」と「今の提出用PDF」の違いを、ページ番号と左右つきで返す（変更点表示・変更点PDFの計算部分）。この回はサーバーと API だけで、画面は変えていない。変更点PDFの作成・共有コピーへの同梱はまだ入れていない（応答の `report` は常に作成なし）。
- 新規 `GET /api/v2/outputs/changes?packId=&targetId=[&fromBuildId=&toBuildId=]`（本体 `Get-PackChangeSummary`）。マニフェストと見た目のハッシュを読むだけで、画像は作らない。結果は `exports\change-reports\<packId>\<targetId>\<from>__<to>\summary.json` に覚え、見た目のハッシュがそろった結果（`complete`）で、両方の `outputPdfSha256` と計算の版が同じときだけ使い回す（解析が後から済むと結果が変わるため）。組み込み一式は出力の版を保存しないので `status=unsupported` を返す。
- 新規 `Compare-PackArchivePageMaps`（副作用なし。ファイルを読まない）: アーカイブの `physicalPages` を項目（`itemId`、無ければ `pageId`）ごとに束ね、`pagePartIndex` の小さい方から順に対応させる。余りは増えた／なくなったにし、「この原稿のページ数が変わりました（前回 3 → 今回 4）」と添える。原稿の版（`metadata.sourceWorkbooks` の `snapshotId`・`versionId`）とページの位置が同じなら内容は同じとみなし、違えば `visual-hashes.json` の `pageHashes`（`sourceKey` のシート名・`sourcePdfPageNumber` で引く）で「内容が変わった」「原稿は更新されたが見た目は同じ」「内容が変わった可能性あり」に分ける。版の記録が消えていればその行だけ「比べられません」。出力ページ番号の違いは「場所が変わった」、そのうち前のページの増減でずれただけのものを `shiftOnly`／`counts.shifted` で分ける。記録された `side` の違いを「左右が入れ替わった」として別に数える。
- 新規 `Get-PackArchivePageMap`: `physicalPages` の無い古い版は `pages[]` の `sourcePageStart`〜`sourcePageEnd` から出力ページ番号だけを数え、左右・台紙は空のまま（推定しない）にする。このときは左右の入れ替わりを判定せず、`notes` に `no-page-map` を返す。
- 新規 `Resolve-PackChangePair`: 比べる先は今の提出用PDF（`Get-FinalArchives` の `isCurrent`。無ければ最後に出力した版）、比べる元は `Get-LastPublishedBuildId` の版（最後の発行記録に `buildId` が無ければ、記録の `sha256` と同じハッシュのアーカイブ）。まだコピーしていない・コピーした版が今の版と同じ・コピーした版のアーカイブが無いときは1つ前の出力と比べ、理由を `notes` に返す。設計にあった「共有フォルダー上の PDF を読んでハッシュを照合する」は、PR1 より前の発行記録が存在しない（`Write-HistoryEvent` は何も書かない）ため入れていない。好きな2回は同じ出力先の保存済み出力どうしだけで、新しい→古いの順に選んだら入れ替える。別の出力先の版・無い版・同じ版どうし・不正な識別子は 400（`ArgumentException`）。
- 原稿単位の比較（「くわしく見る」）へ渡す `fromSnapshotId`／`toSnapshotId`／`versionId` と `detailAvailable` を各行に返す。差分詳細の `sheetKey` は比較の種類から作られるため、行の `sheetKey` は単位の `sourceKey`、`sheetName` は原稿単位の比較でのシート名にした。
- 新しい `app/tools/pack-change-selfcheck.ps1`（Java・Office 不要。CI の Fast と Full の両方で実行、配布物からは除外）: 同じ版・同じ位置は「変わっていない」、1ページ増えたとき後ろが「場所が変わった」（ずれ）で内容の変化にならないこと、左右の入れ替わりの数、なくなったページの並び、原稿のページ数 3→4 の余りとハッシュによる分類、版の記録が消えた行、名前の変更、`physicalPages` の無い版で左右を埋めないこと、既定の組み合わせ（未コピー→1つ前、コピー直後→1つ前と案内、コピー後に2回出力→前回コピーした版）、好きな2回の入れ替えと比べる元だけの指定、別の出力先・無い版・同じ版・不正な識別子・無い出力先を拒むこと、記録の消えた版、すり替えたアーカイブを比べないこと、ハッシュのそろわない結果を使い回さずそろった結果は使い回すこと、組み込み一式、JSON にしても配列が崩れないことを確かめる。`app/tools/selfcheck.py` に、経路の存在、対応付けが純粋な関数で左右を自分で決めないこと、古い版で左右を空にすること、項目単位で対応させること、既定の組み合わせが発行記録と今の出力から決まり履歴タイムラインを読まないこと、覚えた結果の条件の静的検査を足した。
- 見開きの `buildSpreadLayout` と頁・左右をサーバー値で決める契約には手を入れていない。three.js／WebGL は使っていない。PowerShell 5.1 で使えない構文は使っていない。
- RuntimeVersion `2026.10.30.23`、`app.js` `v20261030_v211` へ更新した。

## 提出用PDF一式の変更点の下準備: どの版を共有用フォルダーへコピーしたかを残すようにした（2026-11-02）

- 目的: 出力先ごとに「前回共有用フォルダーへコピーした提出用PDF」と「今の提出用PDF」を比べる機能（変更点表示・変更点PDF）の土台を作る。この回はサーバーだけで、画面は変えていない。組み込み一式（ecm/bod/dmm）のアーカイブの再開は将来に回した（今回は入れていない）。
- 設計では `final.published` の履歴イベントに `buildId` を足す想定だったが、`Write-HistoryEvent` は履歴タイムラインの廃止で何も書かないため、イベントに足すだけでは残らない。そこで発行ごと・出力先ごとに発行記録を `exports\publish-records\<packId>\<volume>\<New-RbId>.json` へ1件ずつ書くようにした（`Write-PublishRecord`）。`exports\archive` の下には置かない（出力先フォルダーに混ざり、`Get-FinalArchives` の50件の枠を食うため）。
- `Publish-DocumentPackPdfToSharedLocked`: 出力状態の `buildId` を発行の項目に持たせ、`final.published` の内容と発行記録に `buildId`・`sha256` を足した。応答の `files[]` にも `buildId`・`sha256` を返す。コピーが終わった後に記録だけ書けなかったときは、コピーを失敗にせず `publishRecordError` に理由を返す（次の比較が「1つ前の出力」になるだけのため）。
- 新規 `Get-PublishRecords`（新しい順）・`Get-LastPublishedBuildId`。最後のコピーが `buildId` を持たない（組み込み一式など）ときは '' を返し、古い記録へはさかのぼらない（それは「前回コピーした版」ではない）。
- 新規 `Get-FinalArchiveRecord`: アーカイブ1件を読む。`buildId`・`volume` は `Assert-SafeStorageSegment` で確かめる。`sha256.txt` と `metadata.outputPdfSha256` が食い違うもの、`final.pdf` の中身がそれと違うもの（サイズ・更新日時を揃えたすり替えも見るため、覚えたハッシュは使わず毎回読む）は読まない（`$null`）。保存先の1段目は `Get-FinalArchiveStorageId` で `New-FinalArchive` と同じに決める。
- `Get-FinalArchives`: 各行に `publishedAt`・`folderName`・`isLastPublished`・`isCurrent`・`hasPageMap` を足した。`isCurrent` は出力状態の `buildId` と `outputIntegrity.sha256` がアーカイブと一致し、出力フォルダーのPDFが出力後に変わっていない（`Get-OutputPdfIntegrityProblem` のサイズ・更新日時）ときだけ true。`hasPageMap` は manifest の `physicalPages` の有無を文字列で見て、パスごとに覚える（`Test-FinalArchiveHasPageMap`、大きな manifest を一覧のたびに JSON として読まない）。作りかけの `*.staging` フォルダーは一覧に出さないようにした。
- `app/tools/output-publish-selfcheck.ps1` に、発行したら `buildId`・`sha256`・発行フォルダー名が記録されること、出力し直しただけでは「前回コピーした版」が変わらず次の発行で更新されること、別の出力先の記録と混ざらないこと、`buildId` の無い最後の記録で古い記録へさかのぼらないこと、一覧の `isCurrent`／`isLastPublished`／`publishedAt`／`hasPageMap`、出力PDFを書き換えたら `isCurrent` にならないこと、アーカイブのPDFを（サイズ・更新日時を揃えて）すり替えたり `sha256.txt` を食い違わせたりしたら `Get-FinalArchiveRecord` が読まないこと、パスを抜ける識別子を拒むことを足した。`app/tools/selfcheck.py` に、発行が記録を書くこと、`Get-LastPublishedBuildId` が履歴タイムラインを読まないこと、`Get-FinalArchiveRecord` が毎回ハッシュを読むことなどの静的検査を足した。
- 見開きの `buildSpreadLayout` と頁・左右をサーバー値で決める契約には手を入れていない。three.js／WebGL は使っていない。PowerShell 5.1 で使えない構文は使っていない。
- RuntimeVersion `2026.10.30.22`、`app.js` `v20261030_v210` へ更新した。

## 変更履歴・比較で古い要約・古い応答が残る問題を直した（2026-11-02）

- 目的: 変更履歴・比較ロジックのレビューで挙がった高優先度の指摘（H1〜H3）と M3、CI の構文検査漏れを最小限の修正で直す。
- H1: 登録画面の「見た目変更 N」が前回の比較のまま残り、履歴画面と食い違っていた。要約は比較が complete のときしか書かれず、原稿を変えずにPDFを作り直しただけ（同じ snapshot に新しい version）でも古い要約が出続けた。サーバーは要約の書き込みを `Publish-LatestComparisonSummary` にまとめ、要約に `currentSnapshotId`／`currentVersionId` を持たせた。`Invoke-PostRenderAnalysis` は比較が complete 以外（unavailable など）でも要約を書き直す。書き込みは `Update-StructureLocked` の中で structure の `lastRenderedSnapshotId`／`lastRenderedVersionId` と照合し、一致しなければ書かない（後から別の版が作られた場合に古い比較で上書きしない）。画面は `changeSummaryFor` で要約の ID が今の変換PDFと一致しなければ null 扱いにする（ID の無い旧形式の要約も出さない。次のPDF作成で書き直される）。
- H2: 「この版を保護」しても snapshot にしか pin を作らず、content PDF は保持世代の整理で消えて、保護中の版が比較できなくなっていた。`Set-ManualSnapshotPin` で、content PDF の整理ロックの中でその版の全 render version に `manual` の content PDF pin を作り、解除時は対で消す。整理済みでフォルダーが無い version は作れないが、保護自体は失敗にしない。
- H3: 同じ原稿で比較ペアを切り替えると、前のペアの応答が後から届いて差分画面を上書きし、「確認済みにする」が別ペアの ID を混ぜて送っていた。`openDiffDetail` に通し番号（`diffDetailOpenSerial`）を付け、成功・失敗のどちらでも番号と `diffDetailRequestPath()` が開いたときと同じ場合だけ描く。`toggleDiffSheetReviewed` は開始時の detail と今の detail が同じときだけ確認状態を反映する。
- M3: 差分詳細のクライアントキャッシュが「比較できない」応答も持ち続け、開き直しても同じ失敗が出ていた。`status==='ready'` の応答だけを残し、`refresh()` でもキャッシュを捨てる。
- CI: `ci-selfcheck.ps1` の Fast／Full の両方で `node --check app/web/app.js` と `app/web/diff-worker.js` を見る。
- `tests/history-compare-review-regression.mjs` を追加した（ID 不一致の要約を出さないこと、ペア切り替え後の古い成功・失敗応答で描かないこと、確認済みの応答を別の比較へ書かないこと、unavailable をキャッシュせず取り直すこと、`refresh()` のキャッシュ破棄）。`selfcheck.py` から実行し、サーバー側の静的検査も足した。`history-logic-selfcheck.ps1` に、手動保護で全 render version の content PDF が守られ解除で外れること、complete の後の unavailable で要約が置き換わること、別 version の比較で要約を上書きしないことを足した。
- 見開きの `buildSpreadLayout` と頁・左右をサーバー値で決める契約には手を入れていない。three.js／WebGL は使っていない。PowerShell 5.1 で使えない構文は使っていない。
- RuntimeVersion `2026.10.30.21`、`app.js` `v20261030_v209` へ更新した。

## 提出用PDFの出力前チェックが一瞬「確認が必要」「出力できません」になるのを直した（2026-11-02）

- 目的: 出力前チェックが一瞬だけ「出力前に確認が必要です／1項目」や赤い表示になり、すぐ「準備完了」に戻っていた。届く前の確認中や一時的な確認失敗を、確定した問題と同じに見せない。本当の問題は今までどおり出す。
- 確認中を問題の件数から外した（`renderFinalPreflight`）。readiness が届いていない出力先の行（`pending`）は `problemCount` に入れず、`ready` は確認中が無いときだけ true にする。確認中だけのときは概要を「出力前チェックを確認中」（`checking`）、バッジを「確認中」にし、読み上げも「確認中です」にする。確認中の間は前回の「確認 hh:mm」を出さない。本当の問題が1件でもあれば今までどおり「確認が必要」と、その件数だけを出す。届いた出力先に問題があれば danger を優先する挙動は変えていない。
- state をまるごと差し替えた直後に、readiness が無いまま描かないようにした。`/api/state` の `finalReadiness` は ecm/bod/dmm だけなので、カスタム一式の readiness が消えていた。`replaceStatePayload`（区切り番号を進める→差し替え→未取得なら `loadFinalReadiness({render:false})` を待つ）を足し、`scanUpdatesSilently`（5分ごと・タブ復帰）、`scanAndRefresh`、`performPackReviewAction`（確認済みにする）、一式の削除、`saveSourceMetadata`、原稿フォルダーの選択で使う。古い「最新」は引き継がない（#89 の再発防止）。`refreshFinalPreflight` は readiness を取り直してから原稿一覧を読む順にした。
- `readinessError`（`readiness-failed`）が届いた出力先は、1回だけ自動で取り直し、その間は確認中として描く。取り直しても失敗したとき（取り直しの通信が失敗したときも）だけ、出力先を danger にして件数に入れ、出力も止める。行の文言は「出力先の状態を確認できませんでした（再確認）」で、確定した問題とは分けた。
- 届いた readiness に出力先が欠けていると、既定値（確認中）のまま取り直しも起きずに止まっていた。欠けた出力先は `readinessError` として扱い、上の取り直しに乗せる。取り直し待ちの出力先が残っている間は `finalReadinessLoaded` を false にし、取り直しが捨てられても確認中で止まらないようにした。
- `tests/final-target-readiness-regression.mjs` に、確認中だけ／確認中＋変換PDF未作成／確認できなかった出力先の文言、`scanUpdatesSilently`・`performPackReviewAction` で readiness が届く前に描かないこと、差し替え箇所の順序の静的検査、readiness-failed が1回だけ・2回続く・取り直しが通信失敗、出力先の欠けた応答を加えた。`tests/numeric-sheet-selection-regression.py` の readiness の試験環境に `activeTargetVolumes` を足した。
- サーバー（PowerShell）・見開きの `buildSpreadLayout` と頁・左右をサーバー値で決める契約には手を入れていない。three.js／WebGL は使っていない。
- RuntimeVersion `2026.10.30.20`、`app.js` `v20261030_v208` へ更新した。

## 「PDFイメージを横に表示」を最初から出すようにした（2026-10-30）

- 目的: 横パネルは並べ替えながら並びを確かめるためのものなのに、既定が OFF で、トグルに気づかないと使われなかった。最初から表示し、要らない人だけが閉じられるようにする。
- 初期状態は`readPdfImagePaneEnabled`で決める。sessionStorage（`ReportBinderPdfImagePane`）が`'0'`（利用者が閉じた）のときだけ OFF、未設定・`'1'`・sessionStorage が読めないときは ON。トグルで切り替えたときの保存（`'1'`／`'0'`）は今までどおり。
- 画面幅 1100px 未満では出さない挙動（`pdfImagePaneWideEnough`）、見開き・PDFイメージ表示ではトグルを出さないことは変えていない。`index.html`の`aria-pressed="false"`と`hidden`は、幅を確かめる前に一瞬出ないよう残し、起動時の`syncPdfImagePaneControls`で合わせる。見開きの`buildSpreadLayout`と、頁・左右をサーバー値で決める契約には手を入れていない。three.js／WebGL は使っていない。
- `tests/pdf-image-pane-regression.mjs`に、未設定→ON、`'0'`→OFF、`'1'`→ON、読めない→ON を加えた。`app/tools/selfcheck.py`に、既定 ON と`'0'`のときだけ OFF の静的検査を加えた。
- RuntimeVersion `2026.10.30.19`、`app.js` `v20261030_v207` へ更新した。

## サムネイル・詳細で並べ替えながら、横のパネルで提出用PDFの並びを確かめられるようにした（2026-10-30）

- 目的: PDFイメージ表示は見るだけなので、並べ替えの操作と並びの確認を行き来する必要があった。サムネイル・詳細の盤面の右に、表示中の出力先の物理ページを小さく縦に並べ、操作しながら提出用PDFの並びを見られるようにする。three.js／WebGL は使わず、PDFイメージと同じ PDF.js（canvas 2D）と DOM／CSS で描く。
- ツールバー（`page-command-bar`）にトグル「PDFイメージを横に表示」（`page-pdf-pane-toggle`）を足した。状態は sessionStorage（`ReportBinderPdfImagePane`）に保存する。選択中に隠れる検索欄側ではなく、選択中も出ている側に置いた。見開き・PDFイメージ表示では盤面そのものが並びなので、トグルを出さない。
- パネル（`<aside id="page-pdf-image-pane">`）は`#page-board`の外の兄弟要素で、盤面＋パネルの2列にする（パネル幅 248px）。パネルは盤面とは別にスクロールし、画面上部に留まる。画面幅 1100px 未満では出さず、トグルを無効にして title で「画面が狭いため PDFイメージ表示に切り替えてください」と案内する（幅が戻れば自動で出す）。
- 表示する出力先は、タブで選んでいる出力先。「全体」（と未振り分け）では最後に選択したページの出力先、無ければ前回出した出力先、それも無ければ最初の出力先（`pdfImagePaneTargetVolume`）。見出しは「〇〇（提出用PDF）約 N ページ」。
- 並びは盤面のDOM（`collectBoardVolumes`）から読み、頁数表（`collectPdfImagePageCounts`）と`buildPdfImageLayout`で組む（PDFイメージ表示と同じ作り方）。`schedulePdfImagePaneRefresh`が rAF で1回にまとめ、並びが変わらなければ作り直さない（描いた canvas を捨てない）。呼び出し点は次のとおり。
  - `scheduleBoardSave`の先頭: ドラッグ・キーボードの並べ替えで DOM が変わった直後、保存を待たずに新しい順で出す。
  - `renderPages`の末尾: 一括移動・元に戻す／やり直す・保存失敗や 409 の競合で盤面が状態へ戻ったとき、パネルも戻る。
  - `syncPageSelectionUi`: 盤面で選んでいるページを、パネルの紙の枠で強調する。
  - `renderSpreadBoardIfVisible`: readiness が届いて頁数表が変わったとき（詳細表示でも）。
  - 描画キュー: 変換PDFを開いて頁数が分かったとき。
- 紙は物理ページ1枚ずつ（複数ページのシートは使用ページ範囲の全ページ）。古い変換PDFは古い版を描いて斜線と「変換PDFが古い」、PDF未作成は点線の紙（作成エラーはその旨）、頁数の分からないページは1枚分で「頁数確認中」。頁・左右は出さない。
- パネルの紙をクリックすると、盤面の対応カードへスクロールして選ぶ（Ctrl/Cmd・Shift も盤面と同じ選択処理`handlePageCardSelection`）。絞り込み・折りたたみで盤面に出ていないときは、その旨を案内する。ダブルクリックでそのページをプレビューする。
- パネルの canvas は描画キュー・キャッシュをサムネイルと共用し、パネル専用の IntersectionObserver（root＝パネル）で見る。盤面の`preparePageThumbnails`はパネルの canvas を観測対象から外し、描画待ちを空にしたあとはパネル側で観測し直す。`unobserve`は使わない。
- パネルは data-volume も`.page-row`も持たないので、並びの保存（`collectBoardVolumes`）には混ざらない。見開きの`buildSpreadLayout`と、頁・左右をサーバー値で決める契約には手を入れていない。
- 新規`tests/pdf-image-pane-regression.mjs`（selfcheck から実行）で、表示する出力先の決め方、保存前の DOM の並びへの追従、競合で盤面が戻ったときにパネルも戻ること、rAF でまとめて並びが同じなら作り直さないこと、頁数不明の「約」、古い変換PDF・PDF未作成の扱い、見るだけの表示・狭い画面では組まないこと、呼び出し点を確かめる。`app/tools/selfcheck.py`に、呼び出し点（保存要求より前の`schedulePdfImagePaneRefresh(collectBoardVolumes())`を含む）、パネル専用の Observer、マークアップの位置、トグルの置き場所、2列の CSS の静的検査を加えた。
- RuntimeVersion `2026.10.30.18`、`app.js` `v20261030_v206`、`style.css` `v20261030_v127` へ更新した。

## ページ構成に「PDFイメージ」表示を加え、提出用PDFと同じ並びで1ページずつ見られるようにした（2026-10-30）

- 目的: 今の並び順で提出用PDFを作ったら、どの順にどのページが並ぶかを、実際のPDFに近い見た目で確かめられるようにする。近づけるのは並びだけで、ページ番号の刻印・余白・パンチ穴シフト・しおりは再現しない。three.js／WebGL は使わず、既存の PDF.js（canvas 2D）と DOM／CSS で描く。
- 表示切替を サムネイル｜詳細｜見開き｜**PDFイメージ** の4つにした（`page-view-pdf-btn`、アイコン`i-pdf-pages`）。表示状態は今までどおり sessionStorage に保存し、`pdf`も復元する。
- 出力先ごとに1つのPDFとして、灰色の背景に白い紙を縦に並べる。見出しは「〇〇（提出用PDF）約 N ページ」と出力ファイル名（readiness の`outputFileName`）。「全体」では出力先ごとに「―― ここから 〇〇.pdf ――」で区切る。任意の出力先が0ページなら「このPDFは0ページのため出力されません」とだけ出す。
  - 紙は物理ページ1枚ずつで、複数ページのシートは全ページ、使用ページ範囲どおりのページを描く。並びは頁数表（`collectPdfImagePageCounts`）と今の並びから`buildPdfImageLayout`で組むので、並べ替えた直後でも readiness の読み直しを待たずに新しい順で出る（読み直し中は見出しが「約」になるだけ）。
  - 紙の幅は大きさスライダーを流用する。縦横比は描いた canvas から取り（A4横・A3 も実寸比）、読み込み前は A4縦。描き直しで高さが跳ねないよう比率を覚えておく。紙には`content-visibility:auto`を付けた。描画の解像度・キャッシュはサムネイル・見開きと共用する。
  - 紙のラベル（「出力先名 3番目・シート名（2/5）」）はホバー・フォーカス・選択のときだけ出す。頁・左右は出さず、見出しの「見開きで見る」から見開き表示へ移れるようにした。
- 変換PDFが無い・古いページ:
  - 古い（原稿更新後に未再変換）ページは、古い変換PDFを描いて斜線と帯「原稿が更新されています（変換PDFが古い）」を重ねる。PDFイメージの canvas にだけ`data-thumbnail-allow-stale`を付け、描画キューはこの印があるときだけ古い変換PDFも描く。サムネイル・見開きの挙動は変えていない。
  - 変換PDFの無いページは点線の紙1枚分（「PDF未作成（頁数不明）」、作成エラーなら赤い「作成エラー」）。頁数がまだ分からないページは1枚分の場所を取り「頁数確認中」と出し、描いたときに分かった頁数で描き直す（頁数表が変わったときだけ、次のフレームで1回）。
  - 使用ページ範囲が変換PDFの頁数を超えるページは、存在するページまで並べて最後の紙に注記を出す。変換PDFの作成が必要なページがあれば「このままでは出力できません」と［原稿画面へ］を出す。
- 未振り分けは紙として出さず、「未振り分け N ページ（どのPDFにも入りません）［サムネイルで振り分ける］」の帯だけにした。検索・「変更分のみ」の絞り込み中も紙は消さず、一致しない紙を薄くする。
- 見るだけ: 見開きと同じく、ドラッグと Alt+矢印の並べ替えは案内を出して止める。見るだけの判定を`isReadOnlyBoardView()`（見開き・PDFイメージ）に共通化し、ドラッグ開始・Alt+矢印・一括移動の Undo の before（状態から読む）・readiness 読み直し時の描き直しで使う。案内文は表示名（見開き／PDFイメージ）を出し分ける。
  - クリック・Space で選択（pageId 単位で、同じシートの紙がまとめて選ばれる）、↑↓で前後の紙、Enter・ダブルクリックでプレビュー（`#page=<変換PDFのページ>`を付けて開く）、M で位置を指定した移動。キーボード案内に PDFイメージの操作を足した。
  - 並びの読み取り（`collectBoardVolumes`）は、見開きと同じく hidden の器（未振り分けも含む）から行い、紙からは読まない。
- 見開きの`buildSpreadLayout`と、頁・左右をサーバー値で決める契約には手を入れていない。
- `tests/page-board-lanes-regression.mjs`に、PDFイメージの紙が物理ページ1枚ずつ出力順に並び使用ページを描くこと、data-volume は hidden の器だけで`collectBoardVolumes`が重複せず未振り分けも含めて読めること、未振り分けが紙にならないこと、絞り込みで紙を消さず薄くすること、「全体」のファイル区切り、0ページの任意出力先、readiness が古いままの並べ替えが即時に反映されること、古い変換PDF（allow-stale・斜線）・PDF未作成（点線・作成エラー）・「約」表記、頁・左右を出さないこと、`isReadOnlyBoardView`と見るだけの分岐のケースを加えた。`app/tools/selfcheck.py`に、表示切替が4つあること、見るだけの判定の共通化、PDFイメージでドラッグ・Alt+矢印が止まること、allow-stale の扱い、頁数表のシグネチャ、CSS、three.js／WebGL を使わないことの静的検査を加えた。
- RuntimeVersion `2026.10.30.17`、`app.js` `v20261030_v205`、`style.css` `v20261030_v126` へ更新した。

## 提出用PDFを作成しても「再出力が必要」のまま残り、再起動まで直らなかったのを直した（2026-10-30）

- これまで: 出力完了後の`loadFinalPanels({force:true})`の`force`がどこでも使われておらず、出力完了より前に始まった readiness の要求が進行中ならそれを使い回していた。出力前の応答が完了後の表示になり、カードが「再出力が必要」のまま残った。カスタム一式の readiness は`/api/state`に含まれず`refresh()`で古い値が引き継がれるため、画面を作り直す（再読み込み・再起動）まで直らなかった。また、区切り番号（epoch）が進んで捨てた応答は取り直していなかった。
- `loadFinalPanels`の`force`を実装した。区切り番号を進めて進行中の古い応答を捨て、進行中の読込を使い回さずに readiness・出力履歴・確認状態を取り直す。出力完了時は状態（`/api/state`）を取り直したうえで、この`force`で最新の readiness を取る。
- `loadFinalReadiness`で世代ずれの応答を捨てたとき、1回だけ取り直しを予約するようにした。区切り番号を進めた側が既に取り直していればその要求を使い回し、今の世代の応答が既に届いていれば取り直さない。取り直しの応答も捨てられた場合は繰り返さない。readiness の保存値に、取得した世代（`epoch`）を持たせた。
- サーバー: `Read-StructureUnlocked`が読めない`structure.json`の代わりに`structure.json.last-good`（1つ前の版）を読んだとき、`Get-Structure`がその内容を今のファイルの版としてキャッシュしないようにした（`$Script:StructureReadUsedLastGood`）。キャッシュすると、本体が読めるようになってもファイルの版が変わるまで出力前の状態を返し続け、再起動まで直らなかった。
- `tests/final-target-readiness-regression.mjs`に、出力前に始まった要求を force で使い回さないこと、古い応答が後から届いても上書きしないこと、捨てた応答を1回だけ取り直すことのケースを加えた。`app/tools/selfcheck.py`に、last-good を読んだ結果をキャッシュしないことの静的検査を加えた。
- RuntimeVersion `2026.10.30.16`、`app.js` `v20261030_v204` へ更新した。

## PDFイメージ表示の土台として、物理ページの並びを頁数表から組む関数を加えた（2026-10-30）

- 目的: 今の並び順で提出用PDFを作ったときに、どの順にどのページが並ぶかを、並べ替えた直後でも readiness の再計算を待たずに組めるようにする。物理ページの並びは「ページ項目の並び」と「各項目の使用頁数」だけで決まり、頁数は並べ替えでは変わらないため。画面（PDFイメージ表示）は次の段階で加える。今回は表示を変えていない。
- `collectPdfImagePageCounts`を加えた。ページ項目ごとに、使う最初のページ・枚数・取得元（`server`／`observed`／`unknown`）・変換PDFが古いか（`stale`。`isLatestPdfWorkbook`が false）・範囲外を頭打ちにしたか（`clamped`）の頁数表を作る。
  - 優先順は、readiness の全出力先の`physicalPages`（範囲反映済み）→ 開いた変換PDFの頁数（`pdfImageObservedPageCounts`）と使用ページ範囲 → 不明（1枚分）。
  - `physicalPages`は、範囲の開始が今の設定と違う・範囲より多い（範囲を変えた直後で読み直し前）ものと、出力先の間で食い違うもの（移した直後）には使わず、開いた変換PDFの頁数で数える。
  - 使用ページ範囲の終わりが変換PDFの頁数を超えるときは、頁数が分かっていれば存在する頁までにする。変換PDFの無いページは不明とする。
- `buildPdfImageLayout`を加えた。出力先の並び（未振り分けは渡さない）と頁数表から、紙1枚ずつの並び（ページ項目・並びの位置・何枚目／全何枚・変換PDFのページ番号・不明・古い）と枚数を返す。不明のページは1枚分の場所を取って後ろも並べ、不明・古い変換PDF・readiness 待ちがあれば「約」（`approximate`）とする。
- 使用ページ範囲の終わりを返す`pageLastSourcePage`を加えた。
- 頁・左右は持たない。見開きの`buildSpreadLayout`には手を入れておらず、見開きの頁・左右は今までどおりサーバー値で決める。
- `tests/pdf-image-layout-regression.mjs`を加え、単ページだけの並び、複数ページのシートの展開、使用ページ範囲の反映、server を observed より優先すること、範囲を変えた直後・出力先の食い違いでは observed で数えること、範囲外の頭打ち、不明のページが1枚分の場所を取り「約」になること、古い変換PDFが`stale`付きで並ぶこと、readiness 待ちの「約」、readiness が古いままでも並べ替えが即時に反映されること、未振り分けのページが紙にならないこと、頁・左右に依存しないことを確かめるようにした。`app/tools/selfcheck.py`からこのテストを実行し、頁数表と並びが頁・左右を使わないこと、`buildSpreadLayout`がサーバー値だけを使うことの静的検査を加えた。
- RuntimeVersion `2026.10.30.15`、`app.js` `v20261030_v203` へ更新した。

## ページ構成のサムネイルで、使用ページ範囲の先頭ページを描くようにした（2026-10-30）

- これまで: サムネイルは常に変換PDFの1枚目を描いていた。canvas に`data-thumbnail-page`が無く、描画キューが1ページ目を使っていたため。使用ページ範囲を「3-5」にしたシートでも1枚目が出て、提出用PDFに入るページとずれていた。複数ページのシートも、何枚入るのかがサムネイルから分からなかった。
- サムネイルの canvas に、使用ページ範囲の開始ページ（範囲なしは1。`pageFirstSourcePage`）を`data-thumbnail-page`として付けた。範囲「3-5」なら3枚目、「4」なら4枚目を描く。描画結果と変換PDFの文書のキャッシュは見開きと共用する。
- 複数ページの項目は、紙の右下に「全N枚」の小バッジを出すようにした（読み上げにも「全N枚」を足した）。枚数は readiness の`physicalPages`の`pagePartCount`から取る（`pagePartCountsFromPhysicalPages`）。範囲の開始が今の設定と違う・範囲より多い（範囲を変えた直後で読み直し前）ものと、出力先の間で枚数が食い違うもの（移した直後）は出さない。頁・左右は使わず、見開きの頁・左右は今までどおりサーバー値で決める。
- readiness の読み直しが届いたとき、サムネイル表示でも描き直すようにした（枚数が変わらなければ`renderPages`のシグネチャで止まる。ドラッグ中は描き直さない）。カード単位の並べ替え（1カード＝1ページ項目）は変えていない。
- `tests/page-board-lanes-regression.mjs`に、`pageFirstSourcePage`（範囲なし→1、3-5→3、4→4、文字列の範囲、不正値）と、枚数バッジ（単頁は出さない、範囲どおりの枚数、範囲変更直後・出力先の食い違い・`physicalPages`に無いものは出さない、同じ値を二重に数えない）のケースを加えた。`app/tools/selfcheck.py`に、サムネイルが範囲の先頭ページを描くこと、バッジとその CSS があること、枚数が頁・左右に依存しないことの静的検査を加えた。
- RuntimeVersion `2026.10.30.14`、`app.js` `v20261030_v202`、`style.css` `v20261030_v125` へ更新した。

## ページ構成のサムネイル・見開きで、同じ変換PDFを何度も取得しないようにした（2026-10-30）

- これまで: サムネイル1枚を描くたびに変換PDFを`getDocument`で丸ごと取得し、描き終えると`destroy`していた。描画結果のキャッシュはページ番号ごとなので、見開きで5ページのシートを出すと同じ変換PDFを5回取得していた。描画結果の LRU（64件）から外れたページへスクロールで戻ったときも取り直していた。サーバーは1リクエストずつ処理するため、この重複取得が readiness や並べ替えの保存の応答も待たせていた。
- 変換PDFの文書（PDFDocumentProxy）を、ページ項目と版（`pageId`・`contentPdf`・変換のスナップショット・版）ごとに1つだけ持つようにした（`pageDocumentCache`／`acquirePageDocument`）。サムネイル・見開きの描画は文書を借りて描き、描き終えたら返す。同じ版の変換PDFは何ページ描いても1回だけ取得する。再変換で版が変われば別の文書として取り直す。
- 文書は8件まで持つ。上限を超えたら、使っていない文書を古い順に破棄する（`evictPageDocuments`）。差分画面の文書キャッシュと違い、描画中の文書は追い出さない。取得に失敗した文書はキャッシュに残さない。一式を切り替えたときと画面を閉じるとき（`pagehide`）に全部手放す（`clearPageDocumentCache`。描画中のものは返したときに破棄する）。
- 未着手のまま画面外へ出たサムネイルを描画待ちから外すようにした。速くスクロールしたとき、通り過ぎたページまで描いていた。描画中・描画済みの扱い（描画済みの canvas を解放し、戻ったら描き直す）は今までどおり。
- 開いた変換PDFの頁数を記録するようにした（`pdfImageObservedPageCounts`。今後のPDFイメージ表示で使う）。表示は変えていない。見開きの頁・左右は今までどおりサーバー値で決める。
- `tests/page-document-cache-regression.mjs`を加え、実物の関数を偽の`getDocument`で動かして、5ページ描いても取得が1回であること、描画結果のキャッシュから外れても取り直さないこと、版が変われば別の文書になること、使用中の文書を追い出さず古い未使用の文書から破棄すること、失敗した文書を残さないこと、全部手放すときに描画中の文書は返却時に破棄すること、未着手のサムネイルだけが描画待ちから外れることを確かめるようにした。`app/tools/selfcheck.py`からこのテストを実行し、サムネイルが描くたびに`getDocument`／`destroy`しないこと、未着手の描画待ちを外すこと、一式切替と`pagehide`で文書を手放すことの静的検査を加えた。
- RuntimeVersion `2026.10.30.13`、`app.js` `v20261030_v201` へ更新した。

## 共有用フォルダーの作成後に、作ったフォルダーを開くようにした（2026-10-30）

- これまで: `共有フォルダー用フォルダー作成.cmd`（`package-release.ps1 -SharedFolderOnly`）の完了後、エクスプローラーが作成したフォルダーではない場所（ドキュメント等）を開いていた。
- 原因: `Write-IntegrityManifest`が件数表示を`Write-Output`で出しており、それが`New-SharedFolderRelease`の戻り値へ混ざって「`integrity manifest: N files`」と作成先パスの配列になっていた。これを`explorer.exe`へ手組みのクォート（`'"{0}"' -f`）で渡したため、配列が空白でつながった存在しないパスになり、エクスプローラーが既定の場所を開いていた。
- `Write-IntegrityManifest`の表示を`Write-Host`にした。`New-SharedFolderRelease`・`Publish-SharedFolderStage`・`New-ReleaseZip`の途中の呼び出しを`[void]`で受け、作成したフォルダー（ZIP）のパス1つだけを返すようにした。`Publish-SharedFolderStage`の戻り値が作成先と違えば失敗にする。
- 開く処理は`Test-Path -LiteralPath -PathType Container`で作成したフォルダーがあることを確かめてから`Invoke-Item -LiteralPath`で開く。無い・開けないときは警告と作成先パスを出す。`-NoOpen`は今までどおり。
- `app/tools/selfcheck.py`に、`Write-IntegrityManifest`が`Write-Output`を使わないこと、戻り値がパス1つであること、`explorer.exe`へ手組みで渡さず存在確認後に`Invoke-Item`で開くことの静的検査を加えた。
- RuntimeVersion `2026.10.30.12` へ更新した（`app.js`は変更なし）。

## 提出用PDFの作成中に原稿が変わっても、作成開始時の内容で最後まで作るようにした（2026-10-30）

- これまで失敗していた箇所: 出力中に原稿が変換し直されたりページ構成が変わったりすると、一括出力（`Invoke-FinalBuildTransaction`）は組版後の再確認（手順9）と structure 確定時の再確認（手順12）で、カスタム一式の出力（`Build-DocumentPackPdf`）は確定時の再確認で「PDF作成中にページ構成またはPDF入力が変更されました」と失敗させ、組み上がったPDFを捨てていた。さらに、変換し直しの後の世代整理（履歴を残さない設定では最新以外をすぐ消す）で組版中の変換PDFが消え、組版そのものが失敗することもあった。
- 作成開始時（出力ロック内で入力スナップショットを確定した直後）に、合成する変換PDFを作業用フォルダー（`state\tmp\final-inputs-*`）へ写し、組版にはその写しを指す manifest を渡すようにした（`Copy-FinalBuildInputPdfs`）。写すのはスナップショットに記録したサイズ・更新時刻と同じものだけで、原稿ごとに変換PDFの世代整理のロックを持って写す。保存する manifest（`exports\manifest_*.json`）は今までどおり元の変換PDFを指す。写しは成否にかかわらず消し、強制終了で残ったものは起動時の復旧で1日経ったものから消す。
- 組版後の再確認で止めるのをやめた。確定時に入力が変わっていれば、出力は作成開始時の指紋（`builtFingerprint`）で確定したうえで、出力先を`needs-rebuild`にし、`staleReasons`の先頭に`changed-during-build`（「作成中に原稿や入力が変わりました。出力したPDFは作成開始時点の内容です。再出力してください。」）を足す（`Set-FinalBuildChangedDuringBuild`）。作成中に他の操作が足した理由は残し、前回の出力に対する古い理由は捨てる。readiness は今までどおり今の入力と比べるので、提出用PDFの画面には「再出力が必要」とこの理由が出る。共有用フォルダーへのコピーも最新でないので止まる。
- 出力結果と履歴（`final.built`）に`inputChangedDuringBuild`を、出力ジョブの状態に`changedDuringBuildCount`と「うち N 冊は作成中に原稿が変わったため、再出力が必要です。」を加えた。画面は出力完了後に「作成中に原稿が変わったので再出力が必要です」と案内する（`showChangedDuringBuildWarning`。単体出力・まとめて出力の両方）。
- 失敗にするのは、合成する変換PDFそのものが作成開始時点で消えた・壊れた・差し替わった（記録したサイズ・更新時刻と違う）ときだけ。開始時点で確定する元原稿の確認（`Assert-FinalBuildSourcesUnchanged`）や blocker は今までどおり。
- `Build-DocumentPackPdf`で、控え・pin に使う原稿の版（`sourceWorkbooks`）を、ロックの外で structure を読み直して取っていたのを、スナップショットと同じロック内の structure から取るようにした。
- `app/tools/output-publish-selfcheck.ps1`で、組版と入力スナップショットを差し替えて実物の`Build-DocumentPackPdf`と`Invoke-FinalBuildTransaction`を動かし、組版中に元の変換PDFを消して入力を変えても完走すること、出力が開始時点の内容であること、写しから組んで写しを残さないこと、`needs-rebuild`と`changed-during-build`が readiness に出ること、変わらなければ`built`のままであること、変換PDFが開始時点で消えた・差し替わったときだけ失敗し出力の記録を変えないことを確かめるようにした。`app/tools/selfcheck.py`に、途中失敗のメッセージが残っていないこと、組版前の写し・写しを指す manifest・確定時の needs-rebuild・画面の案内の静的検査を加え、削除した組版後の再確認に依存していた検査を直した。
- RuntimeVersion `2026.10.30.11`、`app.js` `v20261030_v200` のまま（同じ未リリース版に含める）。

## 提出用PDFの出力・変換まわりの重複計算を減らした（2026-10-30）

- `GET /api/v2/outputs/build/status`の応答から`state`（`Get-V2StatePayload`の全体）を外した。出力中は700msごとにポーリングされ、そのたびに structure 全体と全出力先の readiness を組み立て直していた。画面（`runFinalBuildJob`）は`job`しか使っておらず、終了後は今までどおり`/api/state`と readiness を取り直す。
- 提出用PDFの入力スナップショット（`Get-FinalBuildInputSnapshot`）を、HTTP 要求1件・出力ジョブ1件のあいだだけ使い回すようにした（`Get-CachedFinalBuildInputSnapshot`）。キーは structure.json の版（サイズと更新時刻、`Get-StructureWithStamp`）で、その版をそのまま読んだ structure にだけ使う。引くたびに変換PDFのサイズと更新時刻を照合し、structure を保存したらキャッシュを捨てる。これで`/api/v2/state`が同じ出力先の readiness を旧形式・一式進捗・V2 の3回組み立てていたのが1回になり、出力ジョブでも出力前の readiness とロック内の入力確定で同じ計算をしなくなった。出力後の「入力が変わっていないか」の再確認は今までどおり毎回計算し直す。`Build-DocumentPackPdf`が返す readiness は、直前に確認したスナップショットを使う。
- 出力の前処理（既定の頁番号の適用）で何も変わらなければ structure.json を書き直さないようにした（`Update-DefaultNumberingPerVolume`が変更の有無を返し、`__noStructureWrite`で保存を省く）。`Build-DocumentPackPdf`と`Invoke-FinalBuildTransaction`の両方。
- `Get-FinalBuildInputSnapshot`は、記録済みの頁数（`artifact.pageCount`、無ければ`unit.physicalPageCount`）があるときは変換PDFを開いて数えない（`Get-PdfPageCount`を呼ばない）。頁数の決め方は今までと同じ（記録があれば記録を優先）。
- 変換の流れ（更新スキャン → 検知版の保存 → 変換）で同じ原稿・同じ保存済みコピーを何度も SHA-256 で読み直していたのを、パス・サイズ・更新時刻が同じで10分以内なら直前の結果を使うようにした（`Get-Sha256Reusing`／`Get-RecentFileHash`）。構成ロック内での再ハッシュ（`Capture-DetectedSnapshot`の compare-and-set）、コピー・移動直後の検証、「原稿の更新を確認」（`force:true`）の全件読み直しは今までどおり読み直す。
- 描画環境の指紋を原稿×版ごとに持つようにした（`Register-RenderEnvironment`／`Get-RenderEnvironmentFor`）。一括変換では画像解析を全原稿の変換後にまとめて行うため、解析時の`$Script:CurrentRenderEnvFingerprint`は最後に変換した原稿のもので、別の原稿の render-manifest・visual-hashes・比較基準に違う環境の指紋が入っていた。比較用の再変換で今の値が書き換わった後の比較基準の記録も、解析した版の値を使う。
- `app/tools/output-publish-selfcheck.ps1`で、記録済みの頁数があれば`Get-PdfPageCount`を呼ばないこと（無ければ数えること）、同じ版の structure では readiness を何度求めてもスナップショットを1回しか作らないこと、版を渡さない呼び出しは使い回さないこと、返したスナップショットへの書き足しがキャッシュを汚さないこと、変換PDFの差し替えと structure の保存で引き直すこと、既定番号で何も変わらなければ structure.json を書き直さないことを、実物の関数で確かめるようにした。`app/tools/selfcheck.py`に、status 応答に全体の state が無いこと、出力後の再確認がキャッシュを使わないこと、ハッシュの使い回しとロック内の再ハッシュ、原稿×版ごとの描画環境の静的検査を加えた。
- RuntimeVersion `2026.10.30.11`、`app.js` `v20261030_v200` へ更新した。

## 原稿の更新スキャンで structure.json を原稿ごとに書き直さないようにした（2026-10-30）

- `Scan-Updates`が原稿ごとに`Update-StructureLocked`を呼び、変更が無くても毎回`structure.json`を書き直していた（原稿数ぶんのロック取得・保存・保存後の検証）。ファイルの存在確認・更新時刻とサイズの取得・ハッシュ計算（`New-StableHash`）をロックの外で全原稿ぶん先に済ませ、結果の反映は`Update-StructureLocked`1回にまとめた。
- ロックの中では最新の structure に結果を当てる。スキャン中に削除された原稿は飛ばす。値は`Set-NotePropertyIfChanged`で変わるときだけ書き、何も変わらなかったスキャンでは保存しない。更新検知の判定（どの原稿を「更新あり」とするか、ハッシュを取れなかった回に更新時刻・サイズを据え置くこと、出力先の再作成要求）と、戻り値の`changedWorkbookIds`・`scanned`・`hashed`・`metadataOnly`は変えていない。
- `Update-StructureLocked`に、mutation が戻り値の辞書へ`__noStructureWrite=$true`を入れたら保存しない手段を加えた。キーは呼び出し元へ返す前に取り除く。キーを返さない既存の呼び出しは今までどおり毎回保存する。
- 提出用PDF画面の出力前チェック「再確認」は、更新スキャンを`force:false`（保存日時・サイズが変わった原稿だけハッシュ）にした。全件を読み直す`force:true`は「原稿の更新を確認」（`scanAndRefresh`）だけに残した。
- `app/tools/selfcheck.py`に、`Scan-Updates`の`Update-StructureLocked`が1回だけであること、ファイル確認とハッシュがロックの外にあること、ロック内で`Set-NoteProperty`を直接使わないこと、「再確認」が`force:false`で`scanAndRefresh`が`force:true`のままであることの静的検査を加えた。
- RuntimeVersion `2026.10.30.10`、`app.js` `v20261030_v199` へ更新した。

## 出力先チェックが振り分け件数で判定するようにし、誤検知を直した（2026-10-30）

- 提出用PDF画面の出力前チェック「出力先」が、ページを振り分けてある出力先を「○○にページがありません」と判定することがあった。readiness の`pageCount`は manifest に入った物理出力頁数で、変換PDFが未作成だと振り分け済みでも0になるのに、画面がそれで空かどうかを見ていた。振り分け件数（`itemCount`、readiness では`snapshot.itemCount`）で見るようにした。`itemCount`を返さない古い応答だけ`pageCount`で代用する（`targetItemCount`）。サーバーの`pageCount`・`itemCount`の意味は変えていない。
- 出力先カードの「出力ページがありません」、出力ボタンの無効化、「原稿・変換PDFへ →」の表示、「提出用PDFをまとめて出力」の対象、任意の出力先を表示するかどうかも、同じく振り分け件数で見るようにした。
- 「解消が必要な問題」は、振り分けのある出力先だけを数え、`no-pages`に加えて`required-source-`で始まる問題（必須原稿の未登録・未変換など）は数えない。これらは「必須原稿」「変換PDF」の項目で数えているので、出力先の問題として重ねない。
- readiness をまだ受け取っていない出力先（`volumeReadiness`の既定値）に`loaded:false`を付けた。届くまでは「出力先」を赤の問題ではなく「出力先の状態を確認しています」（確認中）として出し、「先に○項目を確認」の数にも入れない。カードも「出力ページがありません」ではなく「出力先の状態を確認中」と出し、出力ボタンは押せない。届いた出力先に本当の問題があるときはそちらを優先する。
- `GET /api/v2/outputs/readiness`で、1つの出力先の確認が例外で止まっても応答全体を失敗させず、その出力先だけ`readinessError`と`readiness-failed`の問題を付けて返すようにした。画面ではその出力先を「出力できません」として出す（「ページがありません」とは言わない）。
- `tests/final-target-readiness-regression.mjs`を新しく作り、実物の`renderFinalPreflight`で、変換PDF未作成で物理頁0の出力先を空と言わないこと、振り分け0件の必須出力先は今までどおり赤になること、任意の出力先、`required-source-`の問題を重ねて数えないこと、未取得のあいだは確認中で止める問題に数えないこと、確認に失敗した出力先の扱いを確かめるようにした。`app/tools/selfcheck.py`から実行し、readiness の出力先ごとの例外処理の静的検査も加えた。
- RuntimeVersion `2026.10.30.9`、`app.js` `v20261030_v198` へ更新した。

## 共有用フォルダーの発行フォルダー名からユーザー名を外した（2026-10-30）

- 共有用フォルダーへコピーするときの発行フォルダー名を`MMdd_HHmmss_一式名_Windowsユーザー名`から`MMdd_HHmmss_一式名`に変えた（例:`1030_155123_FY161-2Q_ECM_E_m242054`→`1030_155123_FY161-2Q_ECM_E`）。
- 誰が発行したかは、応答の`publishedBy`と履歴（`final.published`の`userName`）に今までどおり残す。作業用フォルダー`.publishing-{ユーザー名}-…`と、その残骸の片付け（`Remove-StalePublishingFolders`）も変えていない。
- 同じ名前のフォルダーが既にあるときは、今までどおり`_2`・`_3`…を付けて上書きしない。ユーザー名が無くなったので、同じ秒に別の人が同じ一式を発行したときも連番で分かれる。
- `app/tools/output-publish-selfcheck.ps1`で、発行フォルダー名が「日時_一式名」だけになり、`publishedBy`にユーザー名が残ることを確かめるようにした。`app/tools/selfcheck.py`の静的検査も新しい書式に合わせ、古い3要素の書式が戻らないことを見る。
- RuntimeVersion `2026.10.30.8` へ更新した。

## 見開きの before/after を見てから移動を確定する画面を追加（2026-10-30）

- ページ構成に「位置を指定して移動…」を加えた。入口は移動先のバーのボタン、カード・見開きのマスでの`M`キー、プレビュー画面の「位置を指定…」の3つ。移動先（出力先）と位置（「3番目（○○の前）」／末尾）を選ぶと、`planPageMove`で案を作り、`POST /api/v2/outputs/spread-preview`で試算して、移動前（左）と移動後（右）の見開きを並べる。画面が狭いときは「移動前／移動後」を切り替えて見る。試算が終わるまでは確定できず、移動先や位置を変えると試算し直す（古い試算の応答は捨てる）。
- 差分は`classifySpreadDiff`で物理ページ（`pageId`＋`sourcePdfPageNumber`）ごとに分け、色だけでなく記号と文言を付けた。移動したページは青の太枠「◆ 移動」、左右が反転したページは赤橙の塗り「⇄ 左→右」、頁だけずれたページは黄の塗り「↓ 4→6」、出力先が変わったページは紫の枠「⇢ 補足→本体」、PDF未作成のページより後ろで頁が決まらないページは斜線「？ 頁未確定」、変化なしは薄い灰色。未確定のページは、前にあるページの組が同じなら変化なしとし、数え直した位置で左右の反転を言わない。元の位置へ置き直しただけのページは「移動」にしない。
- 上に要約（例:「左右が反転 3枚（本体3〜5頁）／移動 1枚／最初に影響する頁: 本体3頁」）を出し、反転が1枚でもあれば赤橙で強調する。最初に影響する見開きまで自動で送り、「変化のある見開きだけ表示」（既定でオン）で変わらない見開きを省ける。
- 「この並びで確定」は、試算に使った並びの指紋を`baseLayout`にして既存の`POST /api/v2/items/reorder`へ送り、Undo（元に戻す・やり直す）に積む。「取消」・Esc・外側のクリックでは何も保存せず、保存履歴も増えない。試算の後で並びが変わっていたとき、または他の画面の変更で409になったときは確定せず、「最新の並びで試算し直す」を案内する。
- 見開きの中ではドラッグしない。サムネイル表示・詳細表示のドラッグは今までどおりすぐ保存する。
- `tests/spread-diff-regression.mjs`を新しく作り、差分の種類（1頁のシートを動かすと間にあったページだけ左右が反転し、2頁のシートでは頁がずれるだけになること、補足6→本体3、未振り分けへ戻す、PDF未作成のページ以降の未確定、並びが同じ案）、取消で何も保存しないこと、確定の要求と Undo、楽観ロック（確定の409・試算の409・試算後の並びの変化）、古い試算の応答を捨てること、範囲外の位置の検査を加えた。`app/tools/selfcheck.py`から実行する。
- APIは変えていない（docs/API.md の試算APIの説明を、画面から使うようになったことに合わせた）。
- RuntimeVersion `2026.10.30.7`、`app.js` `v20261030_v197`、`style.css` `v20261030_v124` へ更新した。

## 見開きの before/after を作る試算APIを追加（2026-10-30）

- 並べ替えの案を保存せずに試算する`POST /api/v2/outputs/spread-preview`を加えた。要求は`POST /api/v2/items/reorder`と同じ形（`volumes`または`targets`、`baseLayout`）で、出力先ごとの物理ページ（頁・左右・見開き、`pageCount`、`unknownPageIds`）を before/after で返す。画面からはまだ使っていない。
- 試算は`structure.json`から読み直した写しに案を当て、`Get-FinalBuildInputSnapshot`で物理ページを作る。`structure.json`、ページ構成の保存履歴、「再出力が必要」の印のどれにも書かず、ロックも取らない。共有キャッシュ（`Get-Structure`）の構造も書き換えない。before も同じ写しから作るので、遅れて届く readiness の古い頁・左右と比べてしまうことがない。
- 並べ替えの検証（未知のID・重複・送られたレーンの欠落・不正な出力先）と並びの書き込みを`Assert-PageReorderRequest`・`Set-PageReorderPlacement`に切り出し、確定（`Reorder-Pages`）と試算の両方で使うようにした。`targets`から`volumes`への読み替えも`ConvertTo-PageReorderVolumes`にまとめた。確定の動き（並びが同じレーンは書き換えない、変わるときだけ保存前のスナップショットを作る）は変えていない。
- `baseLayout`が今の並びと違う試算は409 `structure-conflict`で止める。応答の`layoutFingerprint`は確定の`baseLayout`にそのまま使える。
- `unknownPageIds`は、出力先に入っているのに変換PDFが無く頁数がわからないページ。変換PDFのページ数は、既存のパス・サイズ・更新時刻をキーにしたキャッシュから読む。
- `tests/sheet-assignment-regression.ps1`に、試算の前後で`structure.json`と保存履歴とキャッシュの構造が変わらないこと、before が readiness と一致すること、未振り分けから入れるページと PDF未作成のページ（`unknownPageIds`）、左右が反転するページ、`targets`での指定、IDの検証、`baseLayout`の食い違い（確定前の指紋での試算を含む）、試算の after と確定後の物理ページが一致すること、並びが同じ案では before と after が同じになることの検査を加えた。`app/tools/selfcheck.py`に、試算が保存しないことと検証を共有していることの静的検査を加えた。
- docs/API.md に`POST /api/v2/outputs/spread-preview`を記載した。
- RuntimeVersion `2026.10.30.6`へ更新した。

## 位置を指定した移動の純粋関数 planPageMove を追加（2026-10-30）

- 見開きの before/after（段階2）の準備として、出力先ごとの並びから「指定した出力先の何番目へ動かす」並びを作る純粋関数`planPageMove(volumes, pageIds, target, position)`を`app.js`に加えた。位置は1から数え、動かすページを抜いた後の並びで数える（例: 補足6→本体3）。省略・`null`・`'end'`は末尾。範囲外の位置（0、負、小数、末尾の次より後ろ、数字以外）と移動先の無い指定は`ok:false`で拒否し、並びを変えない。入力の並びは書き換えない。
- 「移動先」ボタン（`movePageIdsToVolume`）とプレビューからの移動（`moveCurrentPreviewPageToVolume`）は、末尾に手で足していた処理をやめ、`planPageMove`で末尾へ入れるようにした。画面の位置指定はまだ無く、移動先は今までどおり末尾になる。複数のページを動かすときは、選んだ順ではなくボードの並び順のまま1かたまりで入れる。
- `tests/page-board-save-queue-regression.mjs`に、補足6→本体3、範囲の移動で順番を保つこと、同じ出力先の中での移動、末尾、範囲外の位置の拒否、入力を書き換えないこと、2つの移動の入口が`planPageMove`を通ることの検査を加えた。
- APIは変えていない。
- RuntimeVersion `2026.10.30.5`、`app.js` `v20261030_v196` へ更新した。

## ページ構成に見開き表示を追加（2026-10-30）

- ページ構成の表示切替（サムネイル／詳細）に「見開き」を加えた。出力先ごとに、提出用PDFの見開き（左｜右）を台紙として並べ、中央に綴じ目を引く。1頁は右だけで、左は「（空き）」になる。出力先ごとに1頁から数えるので、補足も右から始まる。画面が狭くても左右は分けない。マスの幅は「大きさ」のスライダーで変えられる。表示の選択はほかの表示と同じくタブを閉じるまで保つ。
- 頁と左右は、#75 で readiness の`snapshot.physicalPages`に加えた`side`・`spreadIndex`・`pagePartIndex`／`pagePartCount`をそのまま使い、画面では数え直さない。マスには「4 左」のような頁と左右、出力先内の位置（例: 本体4）、ページ名と何枚目か（例: 1/2）を出し、名札（ファイル › シート名）はマウスを載せたときと選択中だけ出す。複数ページのシートは下端の帯でつなぎ、台紙をまたぐときは「→ 次の見開きへ続く」と出す。出力前に確認が必要な原稿のマスには「要確認」を付ける。
- 複数ページのシートの2枚目以降も、変換PDFのそのページを描く（サムネイルのキャッシュをページ番号ごとに分け、上限を64へ上げた）。画面外へ出たマスの canvas は、サムネイル表示と同じく解放する。
- `physicalPages`に出てこないページ（PDF未作成など）は斜線の「頁数未確定」のマスにし、それより後ろの頁・左右は未確定と注記する。並べ替えや移動の後、readiness を読み直すまでは「頁・左右を更新中…」とし、古い頁・左右を確定値として見せない。読み直しが届くと描き直し、「頁・左右は HH:MM 時点」と出す。
- 見開きは見るだけにした。見開きの中ではドラッグせず（未振り分けの格子も含む）、Alt+矢印の並べ替えは止めて、サムネイル表示か詳細表示で並べ替えるよう案内する。マスをクリックするとそのシートのマスがまとめて選ばれ、Ctrl/Cmd・Shiftでの追加・範囲選択、「移動先」ボタンでの移動はほかの表示と同じく使える。←→でマス、↑↓で台紙を移り、Enter・ダブルクリックでプレビューする。未振り分けは提出用PDFに入らないため、見開きにせずサムネイルの格子のまま出す。
- 並びの読み取り（`collectBoardVolumes`）は変えていない。見開きの台紙・マスには`data-volume`を付けず、出力先ごとに隠した並びの器だけを置くので、1シートが複数マスになっても並びが重複しない。見開きからの「移動先」の Undo の基準は、画面ではなく状態から読む。
- `tests/page-board-lanes-regression.mjs`に、台紙の組み方（1・2・3ページのシートの混在、PDF未作成のページ以降の未確定、読み直し前の食い違い・外したページ・更新中）、見開きの DOM があっても`collectBoardVolumes`の結果が変わらないこと、ページ番号ごとのサムネイルのキャッシュ、ドラッグと Alt+矢印を止めること、Undo の基準の検査を加えた。`tests/numeric-sheet-selection-regression.py`の readiness の検査を、新しい補助関数に合わせた。
- APIは変えていない。
- RuntimeVersion `2026.10.30.4`、`app.js` `v20261030_v195`、`style.css` `v20261030_v123` へ更新した。

## 物理ページに頁の左右と見開きの番号を追加（2026-10-30）

- 見開き表示の準備として、提出用PDFの物理ページ（readinessの`snapshot.physicalPages`）に、左右（`side`）、見開きの番号（`spreadIndex`）、同じページの中で何枚目か（`pagePartIndex`／`pagePartCount`）を加えた。左右は出力先ごとの物理ページ番号の奇偶で決め（奇数＝右）、製本のパンチ穴シフト（`ReportPdfComposer.java`）と同じ規則にした。使用ページ範囲も反映する。画面はまだこの項目を使わない。
- 入力の指紋には含めないため、この版へ更新しても「再出力が必要」にはならない。
- `tests/sheet-assignment-regression.ps1`に、1・2・3ページのシートが混ざったときの左右、使用ページ範囲の反映、出力先ごとに1頁から数え直すこと、指紋が変わらないことの検査を加えた。
- RuntimeVersion `2026.10.30.3` へ更新した。

## 外したシート・改名したシートが未振り分けに残る問題の修正（2026-10-30）

- 「半角数字だけの表示シート」でPDF化していた数字シートを、改名（例: 3→参考）や非表示で外すと、そのページが未振り分けに残り続け、ホームの未振り分け件数と出力前の「未振り分けを除外しますか」に出続ける問題を修正した。対象外になったシートのページは、復元ポイントを残してページ構成から外す。一度もPDF化していない半角数字以外のシートがページにならないのと同じ扱いになる。シート名を半角数字に戻すか再表示してPDFを作成すると、ページとして戻る。
- 改名の引き継ぎ（位置による対応付け）を、PDF化の対象になる新しい名前に限った。対象外の名前へ引き継いでいたため、旧名のページが改名後の名前で残っていた。「表示中の全シート」での改名・非表示の引き継ぎは従来どおり。
- 以前の版が未振り分けに残したページ（対象外として移され、その後PDF化も振り分けもされていないもの）は、起動時の読み込みで一式ごとに復元ポイントを残して整理する。出力先へ移したページや変換PDFのあるページには触れない。
- 変換PDFの書き戻し先をシート名だけで探すようにした。旧形式のページID（例: `<原稿>-3`）でも探していたため、「3」から改名したページが、後から作った新しい「3」のPDFを受け取ることがあった。
- 改名を引き継いだページは旧名から作ったページIDを持ち続けるため、後から同じ名前のシートが現れると同じIDになり、管理データの保存が拒否されていた。新しいページのIDは重ならないように付ける。
- 回帰テスト`tests/sheet-assignment-regression.ps1`を追加し、CIの速い門と全体の両方で実行する。BOMが無くWindows PowerShell 5.1で日本語が化けて構文エラーになっていたため、UTF-8 BOM付きにした。`selfcheck.py`のBOM検査の対象に`tests/`の`.ps1`も加えた。
- 隠し属性の付いた出力PDFが、Windowsで「出力したPDFが見つかりません」になり、最新と表示されず共有用フォルダーにもコピーできなかった。出力PDFの照合（M-2）で使う`Get-Item`に`-Force`が無く、隠しファイルを返さなかった（`Test-Path`は見つけるため、ファイルはあるのに照合だけ失敗していた）。照合の`Get-Item`に`-Force`を付け、`output-publish-selfcheck.ps1`に隠したPDFの照合の検査を追加した（Windows以外では「.」で始まる名前で隠す）。
- `tests/sheet-assignment-regression.ps1`がWindows PowerShell 5.1だけで失敗していた（アプリの不具合ではない）。`return @(...)`の結果もパイプラインで展開されて1件なら単独のオブジェクトになり、5.1では単独の`PSCustomObject`に`.Count`が無い（`$null`。6.1で追加）ため、`(Get-TestPages ...).Count -eq 1`が外れていた。コマンドの結果を`@()`で包んだ。`output-publish-selfcheck.ps1`の同じ書き方（0件との比較で偶然通っていた）も直し、`selfcheck.py`に、コマンドの結果へ`@()`なしで`.Count`・`[n]`を使う書き方を拒否する静的検査を加えた。
- RuntimeVersion `2026.10.30.2` へ更新した。

## ページ構成のボタンのはみ出し・共有コピーが見えない問題の修正（2026-10-30）

- ページ構成のカードの「プレビュー」「設定」がカードの外へはみ出していた。2つのボタンをサムネイルの右の狭い列（2列表示では80px前後）に置き、縮まない指定にしていたため、合わせて約160pxが収まらなかった。操作の行をカードの全幅に置き、それでも足りない幅では折り返す。
- 760px以下でレーンを縦に積む指定が、#68 で入れた3列の指定より弱く効いていなかった。幅600pxでも未振り分け・本体・補足が横に並んでカードが潰れていた。800px以下は1列にする。
- 共有用フォルダーにコピーした発行フォルダーが見えなかった。M-7 で作業用フォルダー（`.publishing-*`）に付けた隠し属性が、発行フォルダー名へ改名した後もそのまま残っていた。改名の後に発行フォルダーと中のPDFから隠し属性を外して確かめ、外せなければ発行フォルダーを消して失敗にする。作業用フォルダーはコピー中だけ隠す。出力したPDF自体が隠されていた場合に`Copy-Item`で写る属性も、改名の前に外す。`app/tools/output-publish-selfcheck.ps1`に回帰検査を追加した。
- RuntimeVersion `2026.10.30.1`、`app.js` `v20261030_v194`、`style.css` `v20261030_v122` へ更新した。

## 提出用PDFの出力と共有コピーの安全性（2026-10-29）

- 出力ファイル名の型に`{targetName}`を必須にした。出力先どうし・他の一式の出力PDFとパスが重なる場合は出力しない（H-1）。
- 並べ替えの保存に1回失敗した後、保存が終わっていても元に戻す・やり直し・シート順の並べ替え・一式の切り替えが無言で効かなくなる問題を修正した。保存の待ち行列は保存中のときだけ待つ。回帰テスト`tests/page-board-save-queue-regression.mjs`を追加した（H-4）。
- ページ構成の保存APIが、空のレーンや一部だけのレーン、この一式に無いID、重複したIDを受け入れて成功を返し、並びを不定にしていた。送ったレーンに今あるページが欠けなく1回ずつ含まれていなければ400を返し、何も保存しない。`targets`形式で`none`と`unassigned`のように同じレーンになる指定も拒否する（H-2）。
- 提出用PDFの出力と共有用フォルダーへのコピーの前に、並べ替えだけでなく「移動先」・元に戻す・やり直し・シート順の並べ替え・プレビューからの移動・ページ名や範囲の保存の完了も待つ。直後に出力すると変更前の構成でPDFができていた（M-14）。
- 出力を確定したときに提出用PDFのサイズ・更新日時・SHA-256を記録する。サイズか更新日時が違えば「再出力が必要」と表示し、共有用フォルダーへのコピーでは発行前と共有側へのコピー後にハッシュを照合する。出力後に書き換えられたPDFや、同じパスへ別の出力先が書いたPDFを「最新」として共有へ出さない。この版より前に出力したPDFは照合の記録が無いため、共有用フォルダーへコピーする前にもう一度出力が必要になる（M-2、L-2）。
- 共有用フォルダーへのコピーを提出用PDFの出力と排他にした。出力ジョブの実行中は断り、出力と同じロックを持ったまま最新かどうかの確認からコピーまでを行う。画面でも出力中は各出力先の「共有用フォルダーにコピー」を押せなくし、ジョブの開始と終了で表示を更新する（M-3）。
- 共有用フォルダーへのコピーで使う作業用フォルダー（`.publishing-*`）に隠し属性を付ける。名前に利用者名を入れ、強制終了などで残ったものは次のコピーの前に消す（自分が作って1時間以上たったもの、以前の形式で1日以上たったものだけ）（M-7）。
- ファイルの有無の確認・取得・削除をすべて`-LiteralPath`にそろえた。一式名や出力ファイル名、アプリの置き場所に`[`・`]`が入ると、ファイルがあるのに「見つかりません」となったり出力が失敗したりしていた。selfcheckで位置引数の形を拒否する（M-8）。
- 出力ファイル名の型の`{yyyyMMdd}`が提出用PDFの入力の指紋に入っていたため、日付が変わるだけで出力済みのPDFがすべて「再出力が必要」になり、共有用フォルダーへコピーできず、日をまたいだ出力は「ページ構成またはPDF入力が変更されました」で失敗していた。指紋には日付を展開しない名前を使う。ファイル名は従来どおり出力した日の日付になる。この版へ更新した直後は、指紋の形が変わるため一度だけ「再出力が必要」と表示される（M-1）。
- RuntimeVersion `2026.10.29.2`、`app.js` `v20261029_v193` へ更新した。

## ページ構成の保存漏れ修正・共有用フォルダーへのまとめてコピー（2026-10-29）

- ページ構成で本体・補足の中を並べ替えたり、本体から補足へドラッグしたりしても保存されず、そのまま出力すると変更前の構成で提出用PDFが作られる問題を修正した。#55 で提出用PDF画面の「保存先フォルダーを開く」「前回出力を開く」に`data-volume`を付けたため、画面の並びを文書全体の`[data-volume]`から読み取る処理がそれも拾い、本体・補足の並びを空で上書きしていた。並べ替え前後が同じに見えて保存要求が送られず、未振り分けからの移動やAlt+矢印も誤った並びで送られていた。レーンの検索をページ構成の盤面内に限り、提出用PDF画面の要素から`data-volume`を外した。
- 並べ替えの保存中に提出用PDFの出力を押した場合は、保存の完了を待ってから出力する。保存できなかったときは出力しない。
- 実物の関数を偽のDOMで動かす回帰テスト`tests/page-board-lanes-regression.mjs`を追加し、selfcheckから実行する。
- 提出用PDF画面に「提出用PDFをまとめて共有用フォルダーにコピー」を追加した。ページの入っている出力先（本体・補足など）の提出用PDFを1つの発行フォルダーへ入れてコピーする。1冊でも最新でなければ何もコピーしない。出力ファイル名が重なる場合は後の方に出力先名を添える。各カードの「共有用フォルダーにコピー」はそのまま残した。API`/api/v2/outputs/publish-all`を追加した。
- RuntimeVersion `2026.10.29.1`、`app.js` `v20261029_v192` へ更新した。

## UXレビュー残課題の解消（2026-08-22）

- style.cssに残っていた13px未満の文字（チェックラベル・自動処理の行・警告帯）を14px以上へ揃えた。あわせて自動処理の待ち行列が狭い画面で横にはみ出す問題を、760px以下で縦積みに切り替えることで防いだ。
- 動作環境診断でPDF処理に必要なソフトが不足していたとき、「管理者による修復が必要です」で止めず、次の手順を出すようにした。配布形態は配布物の根にあるrelease-manifest.jsonで判別し、オンライン導入版ではapp\tools\install-thirdparty.cmdの実行とフォルダーを開く操作を案内し、オフライン版では配布元からの取り直しを案内する。
- 共有フォルダー版で新しい版が公開されても開き続けた画面には分からなかったため、サーバーがバックグラウンドで配布元の版を確認し、メニューの中に控えめな通知を出すようにした。共有フォルダーの読み取りは独立したランスペースで行い、応答しなくても画面とサーバーは止まらない。開発ツリーや直接起動では何も表示しない。
- RuntimeVersion `2026.08.22.1`、`app.js` `v20260822_v191`、`style.css` `v20260822_v121` へ更新した。

## ページ構成・ホーム・提出用PDFの状態同期（2026-08-17）

- ページの移動・並べ替え・数字順整列・設定変更・Undo/Redoの保存応答から、ページ配列だけでなくホームの未振り分け件数と提出用PDFの入力指紋も同時に反映するようにした。ページ構成では未振り分け0件なのにホームが振り分けを要求する矛盾を解消した。
- ページ変更前に開始した提出用PDF状態の確認が遅れて到着しても、変更後の「再出力が必要」を「最新」で上書きしないよう世代管理を追加した。状態取得は一式ごとに分離し、一式を切り替えた際に別の一式の取得中リクエストを再利用しない。
- カスタム一式の状態をページ変更APIへ含め、競合回復と保存履歴からの復元でも最新のページ構成・ホーム進捗・提出用PDF状態を同じ時点へ揃える。旧ページAPI経路も同じ状態応答へ統一した。
- RuntimeVersion `2026.08.17.9`、`app.js` `v20260817_v190` へ更新した。

## ページ構成レーンの横幅修正（2026-08-17）

- 全幅の警告帯によってCSS Gridの空列が残り、未振り分け・本体・補足が画面左半分へ圧縮される問題を修正した。デスクトップでは3レーンで横幅を均等に使い、1100px以下では2列、800px以下では1列へ切り替える。
- 本体・補足内の2カード列は、十分な横幅を確保した状態で維持する。横幅不足によるタイトル・原稿名・操作ボタンの欠けを防ぐ回帰検査を追加した。
- RuntimeVersion `2026.08.17.8`、`style.css` `v20260817_v120` へ更新した。

## ページ構成の2列安定化・ホーム状態整理・一式削除（2026-08-17）

- 広い画面では本体・補足のカードを常に2列、未振り分けを1列で表示し、振り分け中のページ件数や僅かな幅変化で1列へ戻らないようにした。
- サムネイルカードの「変更あり」タグと、ホームの個人用「未確認」タグを外した。変更分フィルターの根拠になる詳細表の状態表示は維持した。「変換待ち」は「変換PDFの更新が必要」へ改め、変換PDFの最新判定を原稿画面・提出用PDF画面と同じ関数へ統一した。
- アーカイブ済みの一式を削除できるようにした。削除前に影響範囲を確認し、ReportBinder内の登録・ページ構成・出力状態だけを削除して元原稿と提出フォルダーのPDFは保持する。
- RuntimeVersion `2026.08.17.7`、`app.js` `v20260817_v189`、`style.css` `v20260817_v119` へ更新した。

## ページ構成カード寸法とShift範囲選択の安定化（2026-08-17）

- レーンが12ページを跨ぐたびにカードの列数・寸法を切り替える処理を廃止し、未振り分け・本体・補足の利用可能幅だけで自動配置するようにした。最初の1ページから20ページ規模まで同じカード寸法規則を使う。
- Explorer/Finder型のShift範囲選択中はカード内のブラウザー文字選択を抑止し、入力欄・編集欄では従来どおり文字を選択できるようにした。
- RuntimeVersion `2026.08.17.6`、`app.js` `v20260817_v188`、`style.css` `v20260817_v118` へ更新した。

## ページ構成ドラッグ操作と手動順状態の改善（2026-08-17）

- マウス・ペンではカードの編集部以外を直接ドラッグでき、クリック選択（Ctrl/Cmd追加・Shift範囲）とダブルクリック/Enterプレビューをファイル移動型に統一した。タッチはドラッグを開始せず、縦スクロールを優先する。
- ドラッグ完了後に古い選択を残さず、次の単独ドラッグへ前回の選択が巻き込まれないようにした。明示的に複数選択した場合だけまとめて移動する。
- ページ構成の表示順バッジは保存済みレーン状態を基準にし、手動順では「手動順」と表示して再整理ボタンを有効化する。保存待ちのポインター/キーボード操作だけは明示した並びを即時表示する。
- サムネイルカードのドラッグ affordance、20ページ超のレーン密度、ポインタ種別ごとのタッチ操作を回帰対象に追加した。
- RuntimeVersion `2026.08.17.5`、`app.js` `v20260817_v187`、`style.css` `v20260817_v117` へ更新した。

## Excelの半角数字シート既定化とページ構成UX改善（2026-08-17）

- 新規Excel原稿は、シート名がstrictな半角数字だけ（`^[0-9]+$`）の表示シートをPDF化する`numeric-only`を既定として明示保存する。既存の明示`all-visible`/`numeric-only`設定と、旧データで選択項目が欠けている場合の互換動作は上書きしない。設定は自動処理・旧API・バックグラウンドジョブにも引き継ぎ、ジョブ開始時の対象指定を固定する。
- 数字のみモードでは非該当・非表示シートをPDF化せず、既存のページID・ページ名・番号・使用範囲・その他の設定を保持したまま、古いcontent PDFを外し、`not-rendered`・未振り分けとして明示する。数字シートが0件の場合は空PDFやページ構成を保存せず、シート名の修正を促す。
- ページ構成画面に「半角数字シートをまとめる」を追加した。指定出力先のExcelスロットへ安全な数字順で配置し、スロットのない場合は末尾へ追加する。Excel以外のページはアンカーとして配置と順番を保持し、非該当Excelは未振り分けへ移す。既存のreorder APIの競合検出・履歴・Undoを利用し、変更がない場合はリクエストを送らない。
- RuntimeVersion `2026.08.17.3` へ更新した。

- ページ構成の初期表示と新規ページ生成を、各レーンの半角数字シート数値順（桁数→文字列順）へ変更した。既存の手動順はPDF再作成で上書きせず、明示的な「半角数字順に並べ直す」で未振り分け・本体・補足を再整理できる。Excel以外と非対象Excelはアンカーとして保持し、収集操作とは別の機能として扱う。
- ページ構成ボードを画面全幅に広げ、ブラウザー全体の縦スクロールを基本に変更した。未振り分け・本体・補足レーン内の固定高さ・縦スクロールをなくし、カード幅と空間を再配分した。

## ページ構成を全体俯瞰できる整理画面へ改修（2026-08-17）

- ページ構成の既定表示を、1つの置き場所だけを切り替えるタブ表示から、未振り分けと各出力先を同時に見渡せるボードへ変更した。大量ページでは「全体／未振り分け／各出力先」タブで1か所へ絞り込める。
- 「表示中をすべて選ぶ」がCSSで非表示の別出力先まで選ぶ不具合を修正した。タブを切り替えても選択は保持し、現在位置ではなく実際の選択ページの置き場所を見て移動先ボタンを無効化する。
- サムネイル操作を、左上のチェック＝選択、右上のハンドル＝移動、画像＝プレビューに分離した。カード全体の5pxドラッグを廃止し、タッチ操作でも縦スクロールと並べ替えが衝突しないようにした。
- 検索と「変更分のみ」を固定操作バーへ移し、検索結果が0件のときは同じ場所から1クリックで解除できるようにした。PDF未作成・ページ0件の状態にも次の操作へのボタンを追加した。
- 並べ替えの「保存中／保存済み／保存できません」を操作バーに常設した。V2並べ替え経路が `baseLayout` を捨てて競合検出を無効にしていた問題も修正し、古いタブから新しいページ構成を上書きできないようにした。
- 盤面の再描画判定へ出力先名、原稿名、警告、変更情報、変換PDFの版を含めた。配置変更だけで同じ出力先の全サムネイルキャッシュが失効する問題も解消した。
- 3列CSSの古い文字列が残っているだけで合格していた回帰検査を、最後に有効な宣言を判定する検査へ変更した。後段に `display:block` を足すと実際に落ちる否定テストも通している。
- RuntimeVersion `2026.08.17.1` へ更新した。

## 版番号の据え置きで配布物が届かなくなる欠陥を塞ぐ（2026-08-15）

- 版番号が `2026.08.10.4` のまま2つの変更（#59 #60）が入り、**共有フォルダー用フォルダーを作り直しても、既にその版を持つPCへは届かない**状態になっていた。`launch.ps1` のローカル版が最新かの判定は `installed.json` / `server.ps1` / `web\app.js` の**存在**だけを見ており、内容も日付も比べない。実機で確認したところ、配布物の `web\app.js` が 437,984B、同じ版番号のローカルキャッシュが 433,811B と食い違っていた。
- 上げ忘れを止めるはずだった `selfcheck.py` の検査は `if runtime_version != '2026.08.10.4'` という**リテラル固定**で、版番号を上げたときだけ落ちる。上げ忘れは素通りするため、#59 と #60 を実際に通していた。`app/` の配布対象ファイルが変わったのに版番号が据え置きなら落ちる検査に置き換えた。除外の判断は `package-release.ps1` の除外一覧をその場で読んで行い、一覧を二重に持たない。
- fast-gate は `actions/checkout` の既定（`fetch-depth: 1`）で履歴が無く、基準との比較ができなかった。fast-gate だけ全履歴を取得するようにした。
- 門は「版番号が変わっていれば通す」ではなく「基準より真に新しく、かつ基準時点の CHANGELOG に未出であること」を要求する。等値だけを見ると、同じ日に開いた2つのPRが同じ連番を選んだ場合も、過去の版へ巻き戻した場合も素通りし、いずれも #59 #60 と同じ結末（後から入った変更が永久に届かない）になる。
- 差分は三点（`base...HEAD`）と二点（`base HEAD`）の積で取る。squash マージ運用では、先行PRがマージされた時点で後続PRの merge-base が分岐元まで戻り、三点だけだと後続PRが自分の触っていないファイルで落ちる。
- `pack-lifecycle-selfcheck.ps1`、`custom-pack-workflow-selfcheck.ps1`、`tests\diff-regression.mjs` が除外一覧から漏れて配布物へ混入していた。開発専用なので除外し、ZIP側の検査にも足した。門から見ると配布対象と判定されるため、利用者の挙動が変わらない変更にまで版番号の更新を強いていた。`tests` は1本ずつ並べる書き方をやめてディレクトリごと除外した。1本ずつだと追加のたびに書き足す必要があり、実際に `diff-regression.mjs` が漏れていた。
- RuntimeVersion `2026.08.15.1` へ更新した。

## 未着手だった3件の対応（2026-08-10）

- 一式の「複製」は設定だけをコピーし、登録した原稿もページの並びも引き継がない（仕様）。しかしボタンは「複製」としか書かず、成功の通知も触れていなかったため、先月と同じ体裁で今月分を作ろうとした人が、登録40件とページ180件の振り分けをやり直すことになっていた。ボタンを「設定だけ複製」に改め、押す前に何が引き継がれないかを示し、毎月同じ資料をまとめるなら同じ一式を使い続け、名前の変わった原稿は付け替えるという正しい進め方へ導く。
- 原稿の付け替えが1件ずつしかできず、ファイル名が毎月変わる運用では30件で90〜120クリックになっていた。見つからない原稿が2件以上あるときに、対応表をまとめて表示して1回のボタンで確定できるようにした。中身が同じファイルは初期選択の根拠にするが、自動では確定しない。誤った対応付けは提出物の中身そのものを誤らせるため、必ず目で見てから決める形にしている。
- 「ひな形管理」が一式の「新規作成」の隣に同じ大きさで置かれ、押すと必要原稿リストや出力条件のフォームが開き、確定ボタンは「作成」だった。何が作られるのか分からないまま押させていたので、アプリメニュー側へ移し、名前も用途が分かるものにした。確定ボタンも「ひな形を作成」「このひな形を保存」に分けた。
- RuntimeVersion `2026.08.10.4` へ更新した。


## 不利なペルソナを前提にしたUI/UX修正（2026-08-10）

「62歳・部長職・ITに不慣れ・老眼・非常に多忙・月1〜2回しか触らない」を、この人が使えなければ失敗とみなす前提として4観点で調査し、14件に対応した。

- 起動のたびに**最も古い一式**が選ばれていた。選択が `sessionStorage` にしか無く、`.cmd` からの起動は毎回新しいタブなので空になり、既定が作成順の先頭だったため。1か月ぶりに開いた人が先月以前の一式に今月の原稿を登録し、提出用PDFを開くまで気づかない。`localStorage` に最後に使った一式を保存し、復帰先を最終更新の新しいものにした。一覧も新しい順にし、各行に最終更新日を出す。
- 原稿の登録解除が、ページの振り分け・並び順・ページ名を消すのに、ダイアログは「作成済みの変換PDFと元の原稿ファイルは削除されません」としか言わず、逆の安心を与えていた。しかも破壊的操作で唯一 `Save-LayoutSnapshot` を呼んでおらず、戻す手段が一つも無かった。復元点を取り、失われるページ数を文言とボタンに出し、名前を変えただけなら付け替えを使うよう案内する。
- 差分モーダルが画面より高く、1366x768@125%で上下各47px（150%では98px）が画面外に出ていた。`place-items:center` のためスクロールでも取り戻せず、閉じるボタンと「次のページ」が押せなかった。
- 新しいページは既定で全部「未振り分け」に入るのに、「表示分をすべて選択」が閉じた折りたたみの中にしかなく、サムネイル表示には全選択チェックも無かった。180ページを1枚ずつクリックさせていた。移動先バーに「表示中の◯ページをすべて選ぶ」を常時出す。
- 失敗したときの出口が無かった。ほぼ全操作の失敗が落ちる `runBusy` の catch にボタンが1つも無く、変換エラーの通知にも無かった（提出用PDF側にはあった）。「もう一度試す」と「動作環境を診断」を出す。起動失敗の文言も、正しい案内が既にあるのに使われていなかった。
- 文字サイズ13px以下が41宣言残っていた。`style.css` 自身が「13pxの日本語は対象利用者には小さすぎる、14pxが下限」と書いているのに守れていなかった。すべて14px以上にし、以後13px以下を書けないよう検査する。
- `opacity:.55` により「移動先」ラベルが2.17:1、無効ボタンが1.96:1まで沈んでいた。`::placeholder` の定義が無くブラウザ既定の3.73:1で、絞り込み欄はラベルが `sr-only` のためそれが唯一の手がかりだった。透明度をやめ、無効状態の既定スタイルに委ねる。
- 24x24px未満のクリック領域が6件（全選択チェックボックス、折りたたみ見出し2件、スライダー2件）。見た目を変えずに当たり判定だけ広げた。
- 色だけで意味を伝えていた3件。提出用PDFナビの警告が6x6の琥珀の丸だけで3状態を表しラベルも無かった。出力先チップは3つの警告状態で文字が変わらなかった。差分領域が13個以上だと修正のタグが消え、琥珀と青の枠色だけの判別になっていた（加齢による青と黄の識別低下と正面衝突する）。
- 起動時の着地が毎回ステップ1で、再訪者向けの「次にやること」に一度もたどり着けなかった。新しいタブは「ホーム」に着地させる。完了済みの一式でも「次に、使うページと順番を確認します。」が出続けていたのも直した。
- 待ち時間が伝わらなかった。`document.title` を一度も更新しておらず、会議中にタブを見ても進捗が分からない。残り時間も出ない（`startedAt` を画面が読んでいなかった）。数十秒かかる「更新確認」の案内が4秒で消えていた。`.indeterminate` をJSが6回付けるのにCSS定義が0件で、「3%で止まったバー」に見えていた。
- 5分ごとの自動更新で、入力途中の出力ファイル名が警告なく元の値に戻っていた。触っている最中と未保存の変更があるときは上書きせず、保存前であることを画面に出す。赤いエラーパネルは閉じても自動更新のたびに復活し、入力中でもフォーカスとスクロールを奪っていた。同じ内容は開き直さず、移動は新しく開いたときだけにする。
- 拡大表示で崩れる3件。`.source-settings` はビューポート幅で折り返しを判定していたが実際の制約は列幅で、1920@125%では694pxが390pxの列を304pxはみ出していた。`.pack-progress-row` は1366@150%で `overflow:hidden` によりボタンが消えていた。履歴のファイル名列は90pxしかなかった。いずれもコンテナ相対にした。
- 同じものが「今回まとめる一式」「資料パック」「一式」と3通りに呼ばれていた。74箇所を「一式」に統一し、監査履歴・静止待ち・判定不能・PDF処理エンジンなどの内部用語も平易な日本語にした。
- RuntimeVersion `2026.08.10.3` へ更新した。

## Excel監視の欠陥修正と、原稿の付け替え（2026-08-10）

直前のコミット（`bd13b2a`）を敵対的にレビューさせ、そこで見つかった欠陥を先に潰してから、残っていた利用者側の課題に着手した。上位2件は正常動作を壊すもので、実機テストが踏んでいなかった。

- Excelの監視が、進捗ではなくExcelの起動時刻からの経過を測っていた。心拍を打つのは `Export-WorksheetToPdfSafe` だけで、2シート以上で既定になる `Export-WorkbookSheetsToPdfBatch` には無く、Excelはジョブ全体で1つを使い回すため、5分を超える正常な変換で健全なExcelが強制終了されていた。一括書き出しは1回の同期COM呼び出しでその内側では心拍を打てないので、心拍に「次までに許す時間」を持たせ、シート数ぶん猶予を伸ばしてから入る。進捗コールバックでも心拍を打つ。
- 組み込みパックの組版（利用者が最も通る経路）が `timedOut` を見ておらず、時間切れが「PDFBox組版に失敗しました。exit=-1」になっていた。件数で数える守りが、到達しない `Build-FinalPdfLegacy` を数に入れていたため抜けを検出できなかった。守りを呼び出しごとの検査に変え、死にコード40行を削除した。この削除により、死にコードを検査していた箇所が4件あることも判明したので現行経路へ向け直した（実質空振りだった）。
- 固まりやすい `Quit()` が監視の外に出ていたので、閉じ終えてから監視を止める順序にした。時間切れの説明を中央の `ConvertTo-UserRenderError` で行い、開く・閉じる・一括書き出しのどこで踏んでも同じ案内が出るようにした。
- 監視の枠は1組しかないのに無条件でリセットしていたため、2つ目のExcelを作ると現役のExcelが殺されうる状態だった。二重起動を例外にした。監視プロセスの作業ファイルが `%TEMP%` に無期限に溜まる問題も直した。
- 上限を900秒にした分、固まったときに中止が最大15分効かなくなっていた。外部コマンドの待ちを1秒ずつに刻み、実行中のジョブの中止要求を見るようにした。
- ローカルサーバーが終了した後、画面には英語の "Failed to fetch" しか出ず、復帰手段（`資料をPDFにまとめる.cmd` の再実行）がどこにも無かった。30分の無操作やノートPCのスリープで日常的に起きる。`api()` と PDF取得の両方で日本語の案内に変換し、ハートビートが3回続けて失敗したら画面でも知らせる。
- 原稿ファイルの名前を変える・移動すると、画面は「原稿更新あり／PDFを再作成してください」と表示するのに、その指示どおり押しても何も起きず、同時に「すべての変換PDFは最新です。」と出ていた。直す手段は登録解除→再登録しかなく、それはページの並び順と出力先の振り分けを全部消す。`missing` を「ファイルなし」として正しく出し、`workbookId` を据え置いたまま参照先だけ差し替える付け替えを追加した（`/api/v2/sources/relink`）。`workbookId` は `content-pdf\` `input-history\` `locks\` のディレクトリ名そのものなので変えない。中身が同じ（名前だけ変えた）場合は変換PDFの作り直しも不要になる。
- 「未登録の原稿はありません。」が、全部登録済み・対応形式が無い・資料パックが受け付けない形式、の3つの状況で同じ文言だった。どれも作業完了と読めるため言い分けた。未登録原稿の絞り込みは実装済みなのに入力欄がHTMLに無く到達不能だったので、入力欄を足した。
- `docs/API.md` が、現行UIが一度も呼んでいない6件のV2経路を正式仕様として区別なく列挙していた。実態を注記し、`PATCH /api/v2/items/{itemId}` が `baseLayout` を受け取らず競合検出を素通りすることを明記した。
- RuntimeVersion `2026.08.10.2` へ更新した。

## 多観点調査にもとづく欠陥修正（2026-08-10）

4観点（利用者体験・信頼性・保守性・棚卸し）の調査結果を突き合わせ、影響の大きい順に対応した。

- 外部コマンドの上限が全8箇所で既定の120秒のままだった。120秒は Word/PowerPoint の COM 変換に合わせた値で、java の実計算に流用できるものではない。分割はコード自身が2000ページのPDFを許容し、組版の出力先は共有フォルダーにもなる。さらに返り値の `timedOut` をどの呼び出し側も見ていなかったため、健全な大きいPDFに「破損していないか確認してください」と表示していた。用途別の上限（分割・組版15分、解析5分、java -version 30秒）を明示して渡し、時間切れは時間切れとして伝える。あわせて `java -version` の終了コードを見るようにした。起動できない java でもテキストが返れば「使える」と診断しており、共有フォルダー配布の初回展開という、診断画面が最も頼られる場面で誤報していた。
- `schema-v3-selfcheck.ps1` を変更ごとの門に戻した。外部依存ゼロの1.7秒で、`structure.json` のスキーマ移行という利用者データを不可逆に壊しうる唯一の種類を守る検査であり、手動実行に寄せるべきではなかった。あわせて重い受け入れスイートに週1の定期実行を足した。手動実行だけにした結果、`release.yml` も `workflow_dispatch` のみのため、自動で走る経路が一つも無くなっていた。
- 出力した提出用PDFの実体に到達する手段が無かった。別タブで開けるのは表示だけで、メールに添付する・共有フォルダーへ置くには実体が要る。出力先カードに保存先の全体を表示し、「保存先フォルダーを開く」でエクスプローラーに選択状態で開くようにした（`/api/v2/outputs/reveal`。出力フォルダーの外は開かない）。出力完了の通知もファイル名だけでなく保存先を出す。
- サーバー側に旧呼称「最終PDF」が23件残っていた。画面側は統一済みだったが、サーバーの日本語 `throw` は加工されずに画面へ出るため、提出用PDFを開いたまま再出力するといった日常の経路で、画面に無い言葉が利用者に見えていた。
- 書かれているのに一度も実行されていない回帰テストが3本あった（Word/PDFの原稿アダプタ、履歴の汎用化）。いずれも存在必須リストに名前があるだけだった。PDF と履歴は受け入れスイートに載せ、Word は実際の Word 変換を要するため Office のある機械でだけ実行し、無い場合は飛ばしたことを出力に残す。
- Excel の変換だけ時間制限が無く、固まると「PDF作成を中止」も効かなかった（Word/PowerPoint には120秒の制限と強制終了がある）。Excel は同一プロセス内の同期COM呼び出しで、PowerShell のタイマーやイベントでは救えない（COM呼び出しでパイプラインが塞がっている間ハンドラが実行されない）。外部の監視プロセスに見張らせ、1シートごとの心拍が5分止まったら、こちらが起動した Excel だけを終了させる。利用者が自分で開いている Excel を巻き添えにしないよう、ウィンドウハンドルから所有プロセスを特定する。
- 提出用PDFの控え（アーカイブ）の作成に失敗したことが握りつぶされ、画面にも記録にも残っていなかった。控えを作る経路には、出力の元になった原稿の版を後日の掃除から守る pin の作成が含まれており、pin の無い版は保持期間の猶予なしに削除の対象になる。pin の作成を控えから切り離し、控えに失敗しても保護だけは作るようにしたうえで、失敗を履歴と画面の両方に出す。
- RuntimeVersion `2026.08.10.1` へ更新した。

## UI/UX多観点レビューと実機確認による修正（2026-08-09）

情報設計・アクセシビリティ・ビジュアル・文言・インタラクションの5観点でレビューし、そのあと実際にアプリを起動して描画を見ながら再レビューした結果をまとめて反映した。

- ホーム画面が `VIEW_NAMES` にもナビにも無く、一度も表示されていなかった。「次にやること」の分岐、資料パック横断の進捗、最近の状況の実装がすべて到達不能だったため、サイドナビに「ホーム」を追加して復活させた。
- step-bar が資料パック作成と同時に `display:none` になり、1→2→3 の順序と進捗を示す唯一の要素が作業中だけ消えていた。常時表示にし、クリックで遷移できるようにしたうえで、`renderStepBar()` を `setActiveView()` からも呼んで現在地が追従するようにした。
- 進捗パネルが原稿画面の内側にあり、提出用PDFの出力中は進捗も中止ボタンも出ず、変換中に画面を切り替えると中止手段が消えていた。`<main>` 直下へ移した。
- 「移動先」と「選択した原稿を登録」が選択前は `display:none` で、画面の案内どおりに操作しようとしても押すべきものが存在しなかった。淡色・無効の状態で常時表示にした。
- 詳細表示のページ行はクリック処理が `.page-thumb-card` 限定で、案内どおりクリックしても選択できず、最も広いページ名入力を押すと編集に入っていた。行全体で選択できるようにした。
- 出力先パネルは表示中の1つ以外が `display:none` のため、ドラッグで他の置き場所へ移すことが原理的に不可能だった。出力先タブをドロップ先にし、ドラッグ中はタブ列を固定して重ねたタブを塗りつぶしで示す。移動はボタンと同じ経路を通るので取り消しも同じ。
- サムネイルの大きさスライダーが無効だった。`.thumbnail-board` のグリッドが幅をハードコードして CSS 変数を上書きしていた。
- `pattern` 属性が `v` フラグ下で不正（`-` の未エスケープ）で、HTML仕様により出力先IDの検証が丸ごと無視されていた。
- エラーが `display:none` のライブリージョンへ書き込まれ、支援技術に一切通知されていなかった。表示してから書き込み、`role="alert"` とフォーカス移動を追加した。詳細表示のページ行のフォーム部品には名前が無かった。
- コントラストを実測して是正した。アクセント文字 4.22→6.21、無効ボタン 2.0→4.0、差分の変更タグ 2.96→5.21、`--text-tertiary`、版カードの役割ボタン。
- 出力中の背景スキャンによる二重起動、処理中の資料パック切り替え、バルク移動中の他ボタン押下を防いだ。検索1文字での選択全消去、ドラッグ中の Esc が選択だけ解除して移動は確定していた問題も修正した。
- 成果物の呼称を「提出用PDF」に統一した（最終PDF／1つのPDF／提出できるPDF が混在していた）。フォルダー、アーカイブ、名前を変更、単位と日付書式も揃えた。エラー文から `install-thirdparty.cmd`、HTTPコード、ジョブ、content PDF、画像ハッシュ、JSON といった内部用語を除いた。
- `font-size:15px!important` が27件の指定を無効化していたため `:where()` にした。コントロール高の一律44pxを36pxへ戻し（`pointer:coarse` では44pxを維持）、1366x768 での横スクロールを解消した。
- 提出用PDFの出力後、`refresh()` と `loadFinalReadiness()` が続けて全体を描き直し、その間も進捗パネルが残ってから消えるため画面が点滅していた。状態の取得と描画を分け、1回だけ描くようにした。
- 出力完了の通知にあった「出力したPDFを確認」は `view:'final'` だけで、出力した本人はすでにその画面にいるため何も起きなかった。出力したPDFを直接開くようにし、出力先カード側の導線も「出力したPDFを開く」として枠付きのボタンに変えた。
- 資料をPDFにまとめる.cmd は `-LocalRuntime` なしで起動するため `%LOCALAPPDATA%` のコピーを再利用する。`runtime-version.json` を据え置くとこの入口からは古い画面が出続けるため、ランタイム版の日付と `app.js` のキャッシュバスターの日付が一致することを selfcheck で検査するようにした。
- 提出用PDF画面は、開くたびに readiness・出力履歴・レビューの3つを個別に読み込み、それぞれ完了時に別々へ描き直していた。`renderAll()` が `setActiveView()` を呼ぶため再描画のたびに再発火し、描いた数百ms後に画面が組み替わっていた。3つをまとめて読み終えてから1回だけ描くようにし、実際に画面へ入ったときだけ読み込むようにした。
- 出力先カードの3つのボタンが同じ重みで横並びで、出力後に何をすればよいか分からなかった。PDFができている間は「出力したPDFを開く」を主ボタンとして先頭に置き、再出力は右端の弱いボタンへ下げた。
- レビュー・承認をやめ、「確認の記録」に作り替えた。記録は %LOCALAPPDATA% 配下の利用者ごとのデータへ $env:USERNAME を承認者として書くだけで、他の利用者からは参照できない。提出・承認・差し戻しという相手のいる語をやめ、「確認済みにする」「確認を取り消す」の2操作にし、ローカルにしか残らないことを画面に明記した。保存はサーバー側の review API のまま。
- 確認の記録と作業の進み具合の連動を外した。原稿・変換PDF・ページ構成・出力がすべて済んでいても、確認していない限りホーム画面で「完了」にならず、要対応に数えられていた。この機能は最終画面の閉じた折りたたみの中にあるため、存在に気づかない利用者の完了件数は永久に0のままだった。完了は作業の進み具合だけで判定し、確認状態は資料パック行に別のバッジとして出す。
- ホーム画面などを開いた直後、ヘッダーが出力済みの資料パックを「提出用PDF 未出力」と誤表示していた。ヘッダー・ナビ・次にやることが参照する readiness を、提出用PDF画面に入ったときしか取得していなかった。どの画面からでも一度は取得する。
- スクロール中の点滅を解消した。固定ヘッダーとページ構成のコマンドバーに backdrop-filter が付いており、背景がほぼ不透明でブラーは見えないのに、スクロールのたびに背景の再ラスタライズが走っていた。DOMの変化は0件で、描画側だけの問題だった。ブラーはスクロールしないモーダルの暗幕にのみ残す。
- 起動直後の点滅を解消した。readiness を取得する前に最初の描画を行い、その直後にレイアウトを表示していたため、ヘッダーが「未出力」、提出用PDF画面が0ページの状態で一度見えてから正しい値に描き直されていた。最初の描画の前に取得する。
- 外部コマンドの起動に上限が無く、固まると呼び出し元ごと止まる欠陥を直した。`Invoke-NativeCapture` は `& $exe @args 2>&1 | ...` で待っており、待ち時間の上限が無かった。呼び出し先は9箇所すべて java で、そのうち PDF をラスタライズする `PdfPageAnalyzer` は Windows では `-Djava.awt.headless=true` を付けても AWT のツールキット(`sun.awt.windows.WToolkit`)を生成する。その初期化はウィンドウステーションが使えないと上限なしで待ち続けるため、CIのように対話デスクトップが不安定な環境では java が永久に返らず、PDF作成の操作ごと固まり得た。`ProcessStartInfo` で直接起動し、上限を過ぎたらプロセスツリーごと終了して `NATIVE_TIMEOUT` を返す。解析は元からクリティカルパス外なので、失敗として扱われても PDF 作成は成功のまま進む。
- 出力したPDFを別タブで開いたあと、アプリへの戻り方が分からなくなる懸念に対応した。開いた直後にアプリ側へ案内を残し(自動では消さない。利用者は別タブにいるため、戻ってきたときに読めないと意味がない)、開き先を名前付きタブにして使い回すようにした。従来は押すたびにタブが増え、どれが今見ているPDFなのか分からなくなっていた。
- CIの所要を詰めた。実測で重いのは Diff regression 204秒と PDF corpus 139秒で、どちらもピクセル差分の実計算だった(プロファイルで choosePixelRowMapping と pixelDifference が四割)。テストを削るとビジュアル差分の回帰網が薄くなるため、この2本を並列実行に変えた。あわせて、CIランナーのウイルス対策からワークスペースを除外する。同梱JREは毎回展開されるため、スイートで最初に起動するJVMが走査の費用を全部被っており、実測で1本目が約65秒、2本目以降が約1.6秒だった。
- 自動実行の配分を変えた。変更ごとに回すのは `fast-gate`（PowerShell構文、版番号とCHANGELOGの整合、`selfcheck.py --static-only`、JS構文）だけにし、約1分に収めた。重い受け入れスイートは `full-suite` ジョブへ分け、`workflow_dispatch` での手動実行と、`release.yml` が梱包前に必ず走らせる検証に寄せた。判断の根拠は、重いスイートがOfficeの入っていないランナーで動くため、利用者が毎日通るExcel / Wordの変換経路をそもそも実行できない（`source-adapter-selfcheck.ps1` が変換を差し替えている）こと。速い門が同梱JREを必要としないよう `selfcheck.py` に `--static-only` を追加し、飛ばした範囲は出力に明記する。配分が黙って崩れないよう、速い門への重い検査や依存導入の混入、`release.yml` が速い門で済ませる変更を selfcheck で検査する。あわせて、配布物スモークが変更ごとには走らなくなった分を梱包前が引き受けるよう、`release.yml` の `-SkipPackageSmoke` を外した。
- RuntimeVersion `2026.08.09.18` へ更新した。

## 多観点レビュー指摘への対応（2026-08-09）

多観点レビューで残っていた指摘を、深刻度順に対応した。

- 配布物に完全性検証を追加した。共有フォルダーの配布ツリーは各利用者のPCへコピーされてから実行されるのに照合が一切なく、判定材料は `runtime-version.json` の version 文字列だけだった。`app` 配下の全ファイルのSHA-256とサイズを `app\integrity-manifest.json` へ記録し、`%LOCALAPPDATA%` へ確定する前に照合する。不一致では共有コピーへフォールバックせず起動を中止する。共有全体に書き込める相手は検証自体を書き換えられるため回避できる点と、配布用共有を発行者以外読み取り専用にする前提をREADMEに明記した。
- シート名の変更と非表示でページ設定が失われないようにした。従来はシート名の一致だけで突合してページを削除し、削除時にスナップショットも取らず、`pageId` もシート名から導出されるため復元経路が存在しなかった。非表示シートは保持し、リネームは位置またはA1見出しの一致で `pageId` ごと引き継ぐ。真に削除する場合は確定前に復元ポイントを取る。
- ページ構成の保存に楽観ロックを入れた。並べ替えAPIは画面全体の並びを絶対値で送るのに版の検証が無く、タブを2枚開くと片方の変更が無言で巻き戻っていた。判定は配置そのものの指紋で行い、配置を変えない書き込み（更新スキャン等）では衝突させない。
- 原稿フォルダの変更に確認と復帰導線を入れた。確認なしでワークスペースごと切り替わり、旧パスがどこにも残らなかった。
- 提出用PDFの出力に進捗表示と中止を入れた。HTTPサーバーはリクエストを直列処理するため、出力を要求の中で完結させると進捗も中止も受け付けられない。変換PDFと同じく子プロセスへ出した。組み込みパックの一括出力は準トランザクションAPIを維持している。
- ページ構成画面をイベント委譲、検索のデバウンス、絞り込み時のDOM削減、ドラッグのrAF集約、画面外canvasの解放で軽くした。保存する並び順をDOMから読み取る設計のため、ビューポート単位のウィンドウイングは採用していない。
- RuntimeVersion `2026.08.08.36` へ更新した。

## 多観点レビューによる欠陥修正（2026-08-09）

セキュリティ・アクセシビリティ・信頼性・UX・性能の5観点で独立レビューを行い、実際に到達可能な破綻シナリオを示せた指摘を修正した。

- 更新検知でハッシュを取得できなかった回に、更新時刻とサイズだけを保存していた。次回スキャンが「メタデータ一致」で再ハッシュを省略するため、更新済みの原稿が「最新」に戻り、古い内容のまま提出用PDFが作られていた。ハッシュが取れない回はメタデータも据え置くようにした。
- ローカルAPIに Host / Origin の検証を追加した。ループバックのcookieはポートで分離されないため、127.0.0.1の別ポートで動くページがトークンを読んでAPIを実行できていた。
- 起動URLに含まれるトークンを、保存後にアドレスバーから取り除くようにした。ブラウザ履歴に資格情報が残らない。
- 変換PDFのページ数をパスと更新時刻でメモ化した。画面操作のたびに全変換PDFを読み直していた処理がなくなる。
- 差分テキストの重複除去を、正規化文字列のバケットによるO(n)判定へ変更し、行構造比較に項目数の上限を設けた。巻全体の比較でタブが停止していた。
- 日本語のOSエラーに対処ヒントが付かなかった。「別のプロセスが使用中」「アクセスが拒否」などの分岐が、日本語判定による早期returnで到達不能になっていた。
- 資料パック未作成のまま原稿を登録すると、内部識別子を含む例外がそのまま表示されていた。手前で「名前を付ける」導線を出すようにした。
- 「更新」で元原稿の更新検知が失敗しても成功と報告していた。確認できなかったことを伝えるようにした。
- ページ並べ替えの保存に失敗した際、画面が未保存の並びを表示し続け、次の操作で一緒に確定されていた。失敗時はサーバの状態へ戻す。
- 差分詳細の取得失敗が、閉じた後や別原稿へ切り替えた後の画面を上書きしていた。成功側と同じ古さガードを掛けた。
- 進捗パネル全体がライブ領域で、0.85秒ごとの更新が読み上げを埋め尽くしていた。節目のみを通知する領域へ分離し、進捗バーに progressbar ロールを付けた。
- サムネイルの選択状態が1pxの枠線色だけだった（背景の差は1.12:1）。太い枠と✓バッジで色以外の手掛かりを追加した。
- RuntimeVersion `2026.08.08.32` へ更新した。

## エラー表示の対処導線と手動クローズ（2026-08-09）

- `showMessage('danger', ...)` がエラーパネルへ分岐する際にアクション配列を破棄していた不具合を修正した。自動PDF作成の失敗通知に指定されていた「原稿を確認」ボタンが表示されるようになった。
- エラーパネルに閉じるボタンを追加した。これまでは成功メッセージの表示かPDF作成の開始まで消えず、読み終えた後も全画面の先頭に残り続けていた。
- アクション実行後はエラーパネルを閉じる。ただし操作の結果として新しいエラーが表示された場合は、その内容を残す。
- RuntimeVersion `2026.08.08.31` へ更新した。

## 作業中心のUI再設計と起動体験の統合（2026-08-08）

- 原稿フォルダ専用ページを廃止し、選択・変更を「原稿を登録・PDF化」へ統合した。左ナビは初回から3工程を同じ位置に表示し、現在地が動かない構成にした。
- 起動ランチャーとアプリのデータ読込待ちを、同じ「ReportBinderを準備しています」画面へ統合した。管理データの読込完了前に空の画面を描画しない。
- 元ファイルの更新警告を最優先にし、PDF作成済みの見た目差分は控えめな要約へ変更した。詳細比較は「変更履歴・比較」に集約し、任意の2世代を選べる役割を明確にした。
- ページ構成を幅広いサムネイル中心の作業面へ整理し、選択後だけ移動操作を表示するようにした。最終PDF画面は未振り分け・変換失敗などの解消タスクを出力操作より先に表示する。
- 英数字はSegoe UI、日本語はBIZ UDPゴシックを基準にし、操作文字・補足文字・クリック領域・キーボードフォーカスを拡大した。
- 完全新規環境を使った独立UX再評価で、初回設定、登録、更新検出、2世代比較、ページ構成、最終出力、終了までを完遂した。
- RuntimeVersion `2026.08.08.30` へ更新した。

## 初めて使う人向けの開始導線と初回設定修正（2026-08-08）

- 高齢でPC操作に不慣れな多忙な管理職と、引き継ぎのない新入社員を想定した独立実機評価を行い、両者が初回設定で離脱する問題を再現した。
- 単一ワークスペースを日本語・英語として連続初期化していた不整合を修正し、選択した原稿フォルダに対するローカル管理領域を一度だけ作成・保存後検証するようにした。
- 初回画面に「複数の原稿を必要な順番で1つのPDFにまとめる」という目的と、原稿を集める・順番を整える・PDFにする流れを表示した。
- 初回の主操作を「はじめる」1つに絞り、原稿フォルダ選択後は一式の命名、作成後は原稿登録へ自動的に進む一本道にした。
- 資料パックを「今回まとめる一式」と平易に表現し、保存先などの技術情報を折りたたみ、重複するエラー表示を除いた。
- PDF作成前に履歴画面を開いていても、画像ハッシュ作成後は要約を必ず再集計し、任意の2世代を直ちに比較できるようにした。
- 登録済み原稿の「作成が必要な分を選択」を廃止し、未選択なら必要分、手動選択中なら選択分を主ボタン1回でPDF化するようにした。
- 担当部署・必須・追加ページ配置を通常画面から「原稿の扱いを変更」へ折りたたみ、各設定が影響する結果を平易に説明した。
- 英数字はSegoe UI、日本語はBIZ UDPゴシックを使う基準に統一し、本文16px、操作部15px、補足13〜14pxへ拡大した。ボタン・入力欄・表の行高も合わせて広げた。
- 起動待ち画面から「準備ができたら画面を開く」を削除し、「操作は不要で、自動的に本画面へ切り替わる」とだけ伝える簡潔な表示にした。
- 左ナビの「ページの順番」を画面タイトルと同じ「ページ構成」に統一した。ページ構成画面は「ページを選ぶ→移動先を押す」だけを主導線にし、表示切替・検索・整列・履歴・キーボード操作を折りたたんだ。
- 未選択時は移動先ボタンを隠し、選択後だけ必要な操作を表示することで初期の情報密度を下げた。
- RuntimeVersion `2026.08.08.13`へ更新した。

## PDF差分の残余リスク検証と安全性・性能強化（2026-08-08）

- 完全重複ページ、異なるスキャンノイズ、全面テンプレート変更とページ増減の併発、220ページ文書の正逆・同一版を実PDFで追加検証した。
- 全面テンプレート変更の共通差をページ距離の基準値から除き、単純な途中挿入後も論理ページを正しく対応付けるようにした。全面書き換えと削除＋追加を画像だけで区別できない場合は、誤って断定せず「対応不確実」として表示する。
- 同一内容のページが複数ある場合は追加・削除件数を保持しつつ、複製位置を特定不能として明示するようにした。
- 64×64画像シグネチャ間の距離計算をPowerShellからC#へ移し、220ページの正逆・同一版662対応を約219秒から約27秒へ短縮した。
- スキャンノイズだけの比較は差分0、ノイズを含む実チェック記入は差分1を維持し、これらを実PDF回帰へ追加した。
- RuntimeVersion `2026.08.08.6`、差分詳細アルゴリズム版 `23` へ更新した。

## 複数ページPDFのページ対応精度強化（2026-08-08）

- 途中ページの追加・削除時に同じ物理ページ番号同士を比較していた処理を、外周を除いた64×64画像シグネチャと文書順序を保つ動的計画法によるページ対応へ変更した。
- 比較元・比較先の物理ページ番号を別々に保持し、「比較元2ページ ↔ 比較先3ページ」のような対応と、文書途中の追加・削除ページを差分画面へ正しく表示するようにした。
- 4系統×4世代・16 PDF・49ページの独立難例評価で、局所差分20/20、構造対応6/6、正逆対応8/8、同一版誤検出0を確認した。
- 実PDF回帰へ、自動フッター番号が変わる途中ページ挿入の正方向・逆方向テストを追加した。
- RuntimeVersion `2026.08.08.5`、差分詳細アルゴリズム版 `22` へ更新した。

## 資料パックへの管理単位統合（2026-08-08）

- 独立した実機UX評価を実施し、初回は既定パック0件から「資料パックを作成」で始める導線へ変更した。ECM/BOD/DMMは内部互換用途に限定し、画面・ひな形一覧・横断進捗へ表示しない。
- 必須にした原稿は、ひな形の旧設定にかかわらず未作成・更新あり・変換失敗・ファイルなしの間は最終PDFを出力できないようにした。原稿一覧と出力前チェックの必須件数も同じ状態を参照する。
- ページ構成は「カードを選択して移動先を指定」を主導線として案内し、選択時の表示を件数だけに簡潔化した。ヘッダーは未作成時の作成操作と提出用PDF状態の役割を明確にした。
- 利用されていなかった資料タイトル・サブタイトル設定を画面から外し、仕上げ設定を出力ファイル名に集約した。
- 日本語管理・英語管理という別ワークスペースを廃止し、すべての資料パックを単一のローカルワークスペースで管理するようにした。
- 起動入口を用途が分かる `資料をPDFにまとめる.cmd` の1本に統合し、旧言語別CMD・VBSと開発用言語別ショートカットを削除した。
- 右上メニューから言語表示と別アプリ起動案内を除き、資料パック切り替えとアプリ終了に役割を整理した。
- 新しい保存先を `data\workspace` とし、旧 `data\ja` / `data\en` は移行せず読み込まない。出力名の初期値は `{packName}_{targetName}_{yyyyMMdd}.pdf` に統一した。
- 表紙・目次・原稿間の区切りページの自動生成を廃止した。これらも通常の原稿として登録し、ページ構成で配置する。
- RuntimeVersion `2026.08.08.4`へ更新した。

## 複数世代のPDF差分・レビュー承認ワークフロー（2026-08-08）

- 任意の過去2版を比較する差分キャッシュを、比較範囲、前後の検知版、前後の描画版、差分アルゴリズム版で厳密に分離した。直前より古い世代でも別世代の結果を誤再利用しない。
- 6世代・全15組の累積変更、行列の追加削除、逆方向比較を画像差分回帰へ追加し、文字主体、履歴書形式、複雑な表、横長ダッシュボードの実PDFコーパスで変更再現率100%、適合率60%以上を継続検証する。
- 差分画面へページ単位の確認済み状態、未確認だけの絞り込み、キーボード操作、CSVへの確認状態出力を追加した。確認状態は比較対象の厳密な版にだけ紐づく。
- 資料パックへレビュー提出、承認、理由必須の差し戻し、再提出、再編集を追加し、操作者・日時・コメント・提出時指紋を監査履歴として保存する。提出後に原稿やページ構成が変わると自動的に更新ありとして扱う。
- ダッシュボードでレビュー未提出、レビュー中、差し戻し、承認対象更新、承認済みを資料パック横断で確認できるようにした。
- ページ構成カードのサムネイル上から選択チェックとドラッグハンドルを外し、右上メニューから安全にアプリを終了できるようにした。
- RuntimeVersion `2026.08.08.2`へ更新した。

## 履歴管理ロジックの整合性強化（2026-08-07）

- 削除済みの検知版、画像ハッシュ、シート別PDFをメモリキャッシュが有効扱いし続けないよう、実体確認と削除時のキャッシュ無効化を追加した。
- 保持原稿を再利用・描画する前にSHA-256を照合し、破損時は同一ハッシュの提出原稿から安全に復旧するようにした。
- 未完成の検知版を履歴一覧と保持世代数から除外し、存在しない検知版・シート別PDFへpin/lease用の空フォルダを作らないようにした。
- 手動pin操作を履歴整理ロック内で処理し、整理との競合で保護対象が消える可能性を防いだ。
- ページ構成履歴の復元を単一の構造ロック内で行い、復元直前のundo版を必須化した。廃止済み出力先は未振り分けへ正規化し、不正値・重複ページID・別言語の履歴を拒否する。
- 履歴専用の実ファイル回帰テストと、任意資料パックの廃止済み出力先・破損履歴テストをCIへ追加した。
- RuntimeVersion `2026.08.07.64`へ更新した。

## 最終出力の出力前チェック（2026-08-07）

- 提出用PDF画面に、必須原稿、変換PDF、未振り分けページ、必須出力先、仕上げ設定をまとめて確認できる出力前チェックを追加した。
- 問題がある項目から原稿・ページ構成へ直接戻れるようにし、最新状態の再確認では原稿更新検出と出力可否判定を一度に更新する。
- 出力を一律に禁止せず、未振り分けなど利用者の判断が必要な注意点を明示したうえで、既存のサーバー側ブロッカーを最終的な安全判定として維持する。
- 出力対象外のページもページ構成画面と同じく未振り分けとして数え、画面間で件数が食い違わないようにした。
- RuntimeVersion `2026.08.07.62`へ更新した。

## 差分レポートCSV（2026-08-07）

- 自動比較と任意2版比較の差分詳細から、原稿、比較日時、前後項目、判定、対応確信度、対応方法、ページ数、説明をCSV出力できるようにした。
- 日本語版Excelでそのまま開けるUTF-8 BOM付きCSVとし、引用符や改行を含む原稿名・説明も安全にエスケープする。
- 出力直後にボタンへ完了表示を出し、ダウンロード操作が受け付けられたことを分かるようにした。
- RuntimeVersion `2026.08.07.61`へ更新した。

## 部署横断の提出期限アラート（2026-08-07）

- 未提出の必須原稿について、期限超過と7日以内の期限を資料パック横断で集計するようにした。
- 期限超過の資料パックを最優先で表示し、状態、件数、次の期限から対象の原稿画面へ直接移動できるようにした。
- 原稿を登録して必要原稿へ割り当てると、期限超過・期限間近の集計から自動的に外れる。
- 原稿登録直後など、プログラムから複数選択した場合にも一括PDF作成アクションが確実に表示されるよう修正した。
- RuntimeVersion `2026.08.07.59`へ更新した。

## Office変換ジョブの安全な中止（2026-08-07）

- 手動のPDF作成中に、進捗欄からジョブの中止を要求できるようにした。
- 現在処理中の原稿は安全に完了し、次の原稿へ進む境界で停止する。完了済みの変換PDF、ページ構成、差分履歴は保持する。
- 中止要求をジョブ状態と独立したマーカーへ保存し、進捗ポーリングでは`cancelRequested`、終了時は`cancelled`を返す。
- 中止API、ジョブ状態、危険なジョブIDの拒否、開始前中止を回帰テストへ追加した。
- RuntimeVersion `2026.08.07.58`へ更新した。

## PowerPoint原稿対応（2026-08-07）

- `.pptx`をExcel・Word・PDFと同じ原稿一覧、登録、更新検出、履歴、物理ページ構成、最終組版へ接続した。
- PPTX内部構造とスライド数をOffice起動前に検査し、暗号化・破損・マクロ混入・空原稿を安全側で拒否する。
- PowerPointを専用の非表示COMワーカーで読み取り専用に開き、Automation Securityを強制してマクロを無効化した。120秒timeout時も、ワーカーが所有するPowerPointプロセスだけを終了する。
- PowerPoint出力を1スライド1PDFへ分割し、スライド挿入・削除を含む自動比較と任意2版比較、ページ移動、最終PDF追跡へ接続した。
- 分割PDFの保存名を`Slide N`の履歴キーへ正規化し、同一レンダリング世代のPDFを履歴比較で確実に再利用できるようにした。
- ひな形の対象形式・必要原稿条件、動作環境診断、形式バッジ、進捗表示へPowerPointを追加した。
- WordとPowerPointの入力履歴を本来の`.docx`・`.pptx`拡張子で保持し、従来履歴の互換読み込みは維持した。
- Chrome実機E2Eで判明した組み込み資料パックのページ移動V2 API識別子不整合も修正した。
- RuntimeVersion `2026.08.07.56`へ更新した。

## 動的出力先・提出管理・自動化運用強化（2026-08-07）

- ひな形の出力先を固定の本体・補足から、1〜12件の任意ID・表示名・必須設定へ一般化した。ページ構成、移動、プレビュー、readiness、最終PDF、共有発行、履歴を同じ出力先定義から生成する。
- ひな形の複製、JSON書き出し・読み込み、既存資料パックへの新版適用プレビューと明示更新を追加した。削除された出力先のページは未振り分けへ戻し、誤った出力先へ残さない。
- 必須提出資料リストと資料パック横断の進捗ダッシュボードを追加し、未提出、未変換、更新あり、未振り分け、最終出力待ちを優先順に確認できるようにした。
- 自動PDF作成に再試行回数、指数バックオフ、必要空き容量、完了・失敗通知を追加した。再試行上限後も原稿が新しい版へ更新された場合は自動復帰する。
- マクロを実行しない既存のOffice安全設定を維持したまま、Excel原稿の`.xlsm`登録・更新検出・変換・履歴保存に対応した。
- 動的3出力先の実PDFワークフロー、ひな形更新、提出条件、進捗集計、自動処理設定・復帰、`.xlsm`候補判定の回帰テストを追加した。
- Chrome実機E2Eで、原稿登録直後に汎用V2状態を旧UIへ適用して登録済み0件と表示される状態ずれを修正した。
- Excelを含む一括変換でExcel起動に失敗しても、Excel原稿だけをエラーにし、PDF・Word原稿の処理を継続する混在形式の障害分離を追加した。
- 未振り分けの新規ページを`ja-unassigned`等の存在しない出力先へ変換せず、常に`none`として扱うよう修正した。
- 組み込み資料パックのページ移動でもV2 APIへ`packId`を渡すよう統一し、旧クライアントの`category`指定もサーバー側で受理するようにした。
- RuntimeVersion `2026.08.07.55`へ更新した。

## 利用者定義ひな形と必須原稿ルール（2026-08-07）

- 資料パックメニューに「ひな形管理」を追加し、Excel・Word・PDFの対象形式、出力先名、必須出力先、新規ページの既定配置、ファイル名、目次、必須原稿の出力条件を作成・編集できるようにした。
- 利用者定義ひな形を言語別の`dataDir\<language>\templates`へJSON保存し、作成・更新・削除APIと版管理を追加した。使用中のひな形は誤って削除できない。
- パック作成時のひな形をスナップショットとして固定し、後日のひな形編集が既存パックへ遡及しないようにした。出力先名と仕上げ既定値も画面・最終PDFへ反映する。
- 原稿ごとの「新規ページの配置」を追加し、原稿指定を優先しつつ、未指定時はひな形の既定先へ新規ページを配置する。既存ページの手動順序・配置は維持する。
- 必須原稿のファイル欠落、未変換・更新、変換失敗をreadiness blockerとして最終出力前に検出する。組み込みECM / BOD / DMMは従来挙動を維持する。
- 回帰テストと実機ブラウザで、ひな形作成・版更新・パック作成・表示名/目次反映・既存パックへの非遡及を確認した。
- RuntimeVersion `2026.08.07.54`へ更新した。

## 任意資料パックのページ構成履歴・復元（2026-08-07）

- ページ移動、並べ替え、ページ設定変更の直前に、資料パック単位のページ構成を自動保存するようにした。
- ページ構成画面に「保存履歴」を追加し、変更内容と対象ページ数を確認して、過去の構成へ限定復元できるようにした。
- `/api/v2/layout/snapshots`、`/api/v2/layout/restore/preview`、`/api/v2/layout/restore`を追加し、別資料パックの履歴やページを復元できないよう検証を追加した。
- 復元前の構成も自動保存し、復元後に「復元の直前」へ戻せるようにした。ページ範囲設定も履歴・復元対象へ追加した。
- 実PDFの任意資料パックで、履歴の分離、復元プレビュー、復元、復元前スナップショットを検証する回帰テストを追加した。
- RuntimeVersion `2026.08.07.53`へ更新した。

## 任意資料パックの共有発行・出力アーカイブ（2026-08-07）

- 任意資料パックの最新PDFを、コピー検証後に提出フォルダーへ切り替える安全な共有発行へ対応した。
- 任意資料パックの最終出力時にPDF、manifest、SHA-256、原稿版・変換環境を含むアーカイブを作成し、出力履歴画面から確認できるようにした。
- `/api/v2/outputs/publish`と`/api/v2/outputs/archives`を追加し、公開・アーカイブ履歴へ`packId`と`targetId`を記録するようにした。
- 実PDFでローカル出力と共有発行PDFのハッシュ一致、アーカイブの永続化・パック分離を検証する回帰テストを追加した。
- RuntimeVersion `2026.08.07.52`へ更新した。

## 任意資料パックの実ワークフロー（2026-08-07）

- 任意に作成した資料パックへExcel・Word・PDFを登録し、変換PDF作成、ページ構成、本体・補足の最終PDF出力まで進められるようにした。
- schema 3の保存同期で原稿の`packId`を維持し、任意パックのページや出力がECMへ混入しないパック単位の絞り込み・並べ替え・再出力判定を追加した。
- `/api/v2/items/reorder`、`PATCH /api/v2/items/{itemId}`、`GET /api/v2/outputs/readiness`、`POST /api/v2/outputs/build`、`POST /api/v2/outputs/file`を追加した。
- 複数ページの実PDFを使い、任意パック作成、登録、取り込み、ページ移動、表紙付き最終PDF、ECMとの出力分離、永続化を検証する回帰テストを追加した。
- RuntimeVersion `2026.08.07.51`へ更新した。

## 動的資料パックUI（2026-08-07）

- ヘッダーの固定ECM / BOD / DMMボタンを、資料パック名を表示する選択メニューへ置き換えた。既存の組み込みパックは同じ処理へ安全に切り替わる。
- 資料パックメニューから新規作成、設定だけを引き継ぐ複製、名称変更、アーカイブ、アーカイブ済み一覧の展開と復元を操作できるようにした。
- 新規作成・名称変更は専用の非ブロッキングダイアログとし、キーボードフォーカス、Escape、背景クリック、モバイル幅に対応した。
- 任意資料パックの選択・管理UIを先行実装し、この時点では未対応の原稿操作を明示して誤操作を防止した。
- RuntimeVersion `2026.08.07.50`へ更新した。

## 任意資料パックAPI（2026-08-07）

- Excel・Word・PDFを扱う汎用の「部門資料パック」テンプレートを追加した。
- `/api/v2/packs`に資料パックの作成、複製、名称変更、アーカイブ、復元APIを追加した。packIdは作成後に変わらず、複製は原稿や出力履歴を持ち込まず設定だけを引き継ぐ。
- 同名パック、空または長すぎる名称、不明なテンプレートを拒否し、アーカイブ済みパックは通常一覧から除外する。`includeArchived=true`で管理用一覧を取得できる。
- 組み込みECM / BOD / DMMは現行画面との互換性のためアーカイブ不可とし、名称と仕上げ設定の変更、複製には対応した。
- 作成・複製・名称変更・アーカイブ・復元・永続化を検証するCIセルフチェックを追加し、RuntimeVersion `2026.08.07.49`へ更新した。

## 汎用資料パックMVP・リリース品質ゲート（2026-08-07）

- Excel、Word、PDFを同じ資料パックで扱うschema 3、共通原稿アダプター、形式横断の履歴差分、表紙・目次・区切り・ブックマークを含む最終組版を完成した。
- Office診断、schema 1/2移行、障害復旧、共有フォルダー配布、大容量・混在原稿ベンチマークをリリース受け入れ条件へ追加した。
- すべてのpull requestとmainへのpushで、Windows PowerShell 5.1構文、第三者依存物、selfcheck、差分回帰、最終組版、運用復旧、3種類の配布物を検証するGitHub Actionsを追加した。
- 手動のリリースワークフローから、検証済みのオフライン版・オンライン版・共有フォルダー版をGitHub Actions artifactとして作成できるようにした。
- RuntimeVersion `2026.08.07.48`へ更新した。

## ページ構成画面の操作性改善（2026-08-06）

- PDFページを見ながら整理できるサムネイル表示を既定にし、一覧性を優先する詳細表示と切り替えられるようにした。
- 選択数と移動先をまとめた追従操作バーを追加し、複数ページを本体・補足・未振り分けへ少ない操作で移動できるようにした。
- 各出力先を折りたためるようにし、空の出力先もドロップ先として残した。ドラッグ中は挿入位置を表示し、折りたたまれた移動先は自動で展開する。
- ページ構成の直前操作を「元に戻す」ボタンまたは完了通知から復元できるようにし、並べ替え・一括移動・ドラッグ移動の誤操作から戻れるようにした。
- 「変更分のみ」に該当ページがない場合の空状態を追加し、解除方法を画面内で案内するようにした。
- キーボードのAlt＋上下左右キーによるページ移動、選択状態を維持した表示切替、表示時だけPDFを描画する遅延サムネイル生成を追加した。
- ページ名・Excel名・シート名を横断する検索と、サムネイルの小・標準・大の表示サイズ調整を追加した。検索中の件数を各出力先へ表示し、「表示分を選択」は検索結果だけを対象にする。
- Alt＋左右キーで未振り分け・本体・補足をまたいでページを移動できるようにし、Alt＋Shift＋左右キーでは端の出力先へ直接移動できるようにした。
- サムネイルカード内にページ設定エディターを追加し、詳細表示へ切り替えずにページ名とページ番号の表示方法を編集できるようにした。保存前の取消、空のページ名の拒否、保存後8秒間の取り消しに対応した。
- 各設定ボタンには対象ページ名を含む読み上げ名と編集欄との関連を設定し、設定を開いてもカード選択やPDFプレビューが誤作動しないようにした。
- PDFプレビュー内に同じ出力先の前後ページ移動と現在位置を追加し、左右矢印キーでもページを確認できるようにした。
- 表示中のページをプレビューから本体・補足・未振り分けへ直接移動できるようにし、完了通知から元に戻せるようにした。モーダル上でも通知を操作でき、閉じた後は再描画後の対象カードへフォーカスを戻す。
- 14ページ・3出力先の実データ相当環境で、表示切替、検索、一括選択、サイズ保持、キーボード移動、取り消し、折りたたみ／再展開を実ブラウザー検証した。さらにカード内の編集・取消・保存・空欄拒否・保存後の取り消しを検証した。
- 異なる内容の実PDF 4ページで、PDF表示、前後移動、位置表示、矢印キー、出力先変更、通知からの取り消し、フォーカス復帰を実ブラウザー検証し、RuntimeVersionを`2026.08.06.35`へ更新した。
- ページ構成の操作履歴を最大20件保持し、ドラッグ、一括移動、キーボード移動、プレビュー内移動、Excelシート順への整列を複数段階で「元に戻す／やり直す」できるようにした。
- `Ctrl+Z`、`Ctrl+Shift+Z`、`Ctrl+Y`に対応し、新しい変更を加えた場合は古いやり直し分岐を破棄する。カテゴリを切り替えた場合は別カテゴリへ履歴を持ち越さない。
- 実ブラウザーで2回の変更、2回の取り消し、2回のやり直し、ショートカット、履歴分岐を検証した。一括移動後に押した移動先ボタンだけ有効へ戻る状態ずれも修正し、RuntimeVersionを`2026.08.06.36`へ更新した。
- ページカードを矢印キーとHome／Endで移動し、Spaceで選択、`Ctrl+A`で表示中のページを一括選択、Escapeで選択解除できるようにした。検索・表示切替・並べ替え後も対象カードへフォーカスを戻す。
- キーボード操作ガイドと明瞭なフォーカスリングを追加し、Alt＋矢印で並べ替えた直後の表示番号と読み上げ用ページ番号を同期した。サムネイル表示と詳細表示を実ブラウザーで検証し、RuntimeVersionを`2026.08.06.37`へ更新した。

## 実機Word多様文書の差分局所化（2026-08-05）

- 実機Microsoft Word 16.0で、表を含まない2ページ業務文書、日本式履歴書、2段組み職務経歴書をPDF化し、文字置換・段落追加・行間変更・文字色変更・連絡先変更・職歴行追加・罫線変更・箇条書き追加を検証した。
- 複数ページの文字行を文書全体で照合し、追加段落だけを1領域へまとめ、改ページで次ページへ移動した既存文章は変更表示しないようにした。
- 2段組み文書では文字配置から列境界を求め、影響を受けた列だけを照合して追加箇条書きを1領域へ局所化した。
- 同じ文字内容の位置変化量を行ごとに比較し、行間や罫線による後続レイアウト移動を変位の開始箇所1領域へ集約した。
- 文書全体・レイアウト比較では上下5%の反復ヘッダー／フッターを除外し、本文の改ページとページ家具の変更を混同しないようにした。
- 差分詳細アルゴリズム版を`20`、RuntimeVersionを`2026.08.05.31`へ更新した。

## 実機Excel複合帳票の差分局所化（2026-08-05）

- 実機Microsoft Excel 16.0で、複数表・説明文・KPI・レビュー表・点線／破線／太線／二重線を含むA4横帳票をPDF化し、ブラウザPDF.js経路で回帰検証した。
- 左右に表が並ぶページでも、画像側が確認した表帯へPDF文字行LCSを限定し、行追加・逆向き削除を対象行1領域へ集約するようにした。
- 行高変更による印刷倍率変化で表上端の罫線を失わないよう、横罫線探索を表の公称行高に合わせて拡張した。
- 複数表が連結して見える帯を単一表の列追加と誤認しないよう、列構造モデルの罫線数を制限した。
- 離れた濃色タイトルを表ヘッダーとして採用せず、列幅変更の強調を対象表・対象列だけに限定した。
- 差分詳細アルゴリズム版を`19`、RuntimeVersionを`2026.08.05.30`へ更新した。

## 比較画像生成の一括・並列化（2026-07-30）

- 変更シートごとに新旧PDF用のJavaプロセスを2回起動する処理を廃止し、対象シート全部を1つのJVMで一括画像化するようにした。
- 独立したPDFの画像化を最大4並列で実行し、複数シート比較の待ち時間を短縮した。
- 変更マスク・枠線・M/A/Dタグを4枚のPNGとして保存する処理を廃止し、領域JSONからブラウザ上で描画するようにした。比較ページごとの保存画像は新旧2枚だけになった。
- 差分キャッシュのアルゴリズム版を8へ更新し、旧方式の未完了キャッシュを再利用しないようにした。

## 比較速度・誤検知・変更表示の改善（2026-07-30）

- 比較用ラスタライズを150dpiから120dpiへ下げ、元のPNGを再圧縮せずキャッシュへ再利用することで、比較画像の作成時間と一時メモリを削減した。
- 全画素SHA-256の完全一致だけでなく、抽出文字ハッシュと32x32知覚ハッシュを組み合わせる判定を追加し、アンチエイリアス等の人の目に見えない差を「変更」から除外した。
- 新旧画像の最大4pxの位置ずれを自動補正してから差分を取り、ページ全体が変更扱いになる誤検知を抑制した。
- 近接する変更領域を統合し、Mタグは1ページ12領域までに限定した。密集時は枠線だけを表示する。
- 広範囲かつ低密度の差分は全ページを囲まず、判定不能として左右比較を案内するようにした。

## UI導線・カテゴリ別出力名の修正（2026-07-30）

- 任意2時点の視覚比較を「最終PDF」画面下部から独立した「履歴・比較」メニューへ移し、主要機能として先頭に表示した。
- 未登録Excelの「表示分を選択」「選択解除」「選択したExcelを登録」を一覧下部から一覧上部の操作バーへ移した。
- BOD/DMMの最終PDF名が元Excel名のECM表記を引き継ぐ問題を修正し、選択中カテゴリをファイル名へ必ず反映するようにした。
- UI配置とカテゴリ別ファイル名の回帰検査をselfcheckへ追加した。

## レビュー修正（2026-07-30・第6回）

- PDFページ画像解析を`-Djava.awt.headless=true`付きで起動するようにした。タスク実行・リモートセッション・画面のない検証環境でもAWTがデスクトップ接続を要求せず、画像ハッシュ生成が安定する。
- 差分画像生成の実行失敗を、比較結果としての「判定不能」と分離した。従来はPDF不足・画像化失敗・書込み失敗なども`unknown`へ変換され、差分詳細全体が`ready`になって再試行できなかった。生成失敗は`failed`として保持し、全体再試行または対象シートの再選択で再生成できるようにした。
- 変更なしシートの遅延生成が失敗した場合も、全体の再試行対象へ含めるようにした。全体再試行時にも既存の差分詳細を識別子検証付きで読み戻し、`failed`状態を失わない。従来の全体処理は既存詳細を捨てたうえで変更なしシートを常に除外するため、一度失敗すると復旧経路がなかった。
- 別シートの生成ジョブへ相乗りした後、対象シートが`failed`または`deferred`のままなら再要求するようにした。自分で起動したジョブが失敗した場合は無駄な連続再実行をせず、その場で失敗表示へ確定する。絞り込みで失敗シートが選択された場合も再試行できる。
- 差分詳細の再試行ボタンが`MouseEvent`オブジェクトを`sheetKey`としてAPIへ送っていた不具合を修正した。クリック時は引数なしで全体再試行を呼ぶ。
- 失敗後に再試行が成功しても古いエラーメッセージが画面へ残る問題を修正した。描画のたびに状態欄を初期化し、現在のシート／ページ状態だけを表示する。
- 保存済み差分詳細を再利用する際、アルゴリズム版だけでなくworkbook・scope・比較元／比較先のsnapshotId・versionIdをすべて検証するようにした。短縮キャッシュキーの偶発衝突や不整合ファイルを別比較として表示しない。
- 差分PNGを返すAPIでも同じ完全一致検証を行い、詳細JSONが別比較・旧形式・破損状態なら画像を配信しないようにした。
- 差分キャッシュキーを32bit相当（8桁）から64bit相当（16桁）へ拡張した。短縮後の実パス長はMAX_PATH内に収まりつつ、任意2版比較を繰り返した際の衝突余地を大幅に下げた。
- キャッシュ形式変更に伴い差分詳細アルゴリズム版を`6`へ更新した。
- 差分ジョブが終端状態なのに`diff-detail.json`が欠けている場合、`generating`を返し続けるのではなく再試行可能な`failed`を返すようにした。
- 単一シートの遅延生成が外側の例外で中断した場合も、詳細全体と対象シートを`failed`へ確定し、「生成中」のまま残さないようにした。

## レビュー修正（2026-07-30・第5回）

- 遅延生成した1シートが差分詳細全体を「作成済み」にしていた問題を修正した。
  全シート生成が途中で失敗したあとに「変更なし」シートを1件開くと、`diff-detail.json` の
  `status` が `ready` へ上書きされ、`pending` のまま残ったシートを二度と生成できなく
  なっていた（`Start-DiffDetailJob` が「差分詳細は作成済みです」を返し、画面にも
  再試行ボタンが出ない）。完了時の状態は未生成シートの残件数から決めるようにした。
- 変更領域を「文字1つごと」ではなく「まとまり」で切り出すようにした。従来は連結領域の
  抽出後に余白を足していたため、数値1つの書き換えで桁ごとに5個の枠が重なって表示され、
  行がずれたページでは1ページあたり数千個の枠になっていた（実測3,772個）。
  変更画素を余白幅で膨張させてから連結判定するよう変更し、同じ検証で22個になった。
- 1ページあたりの強調領域を400個で上限とし、超えた場合は枠を描かずに
  「変更領域が多すぎるため、領域の強調を停止しました」と表示するようにした。
- ページ正規化の `DrawImageUnscaled` を明示的な転送先矩形付き `DrawImage` に置き換えた。
  `DrawImageUnscaled` は名前に反して元画像のDPIメタデータで拡縮するため、
  PDFBoxがPNGの解像度情報を書かない構成では、ページが拡大されて右下が欠けた画像が
  保存されるおそれがあった。
- 差分画像のファイル名を短縮した（`page-0001-before-overlay.png` → `0001-bo.png`）。
  実ワークスペースでのキャッシュパスは253文字で MAX_PATH まで7文字しか余裕が
  なかったため、236文字（余裕24文字）にした。
- キャッシュのレイアウトと領域抽出が変わるため、差分詳細アルゴリズム版を `5` へ更新した。
  適用後の初回表示では差分画像を作り直す。
- 上記すべてを `selfcheck.py` の回帰検査へ追加した。あわせて `DiffImageEngine.cs` が
  C# 5 互換のまま（`=>` / `$"` / `?.` / `out var` を使わない）であることも検査する。
  Windows PowerShell 5.1 の `Add-Type` は C# 5 の CodeDom でコンパイルするため。


## 履歴視覚比較の整合性・同時実行修正（2026-07-30）

- 画像ハッシュの世代と画面表示用content PDFの世代を厳密一致させ、別versionへの
  暗黙フォールバックを廃止した。比較可否はmanifestの古い保持フラグではなく、
  画像ハッシュと同一versionの実PDFが全シート分存在するかで判定する。
- 履歴一覧へ視覚比較可否・推奨version・利用不可理由を返し、比較資産が不足する版は
  選択できないようにした。
- 自動比較・履歴比較の保存結果をscope、比較元／比較先のsnapshotId・versionIdの
  完全一致で検索し、比較メタデータと画像キャッシュの両方を分離した。
- GETの差分詳細取得では比較結果を保存せず、POSTの準備処理でのみ保存するよう変更した。
  保存後の再読込・識別子検証に成功してから履歴イベントを記録する。
- 比較組合せ単位の共有ロック、snapshot/content PDFのleaseとheartbeat、終了時finally解放を追加した。
  履歴整理・content PDF整理とも同じ保守ロックを使い、lease作成との競合を防止する。
- 次回の自動比較基準に加え、直近の変更バッジが参照する比較元・比較先のsnapshotと
  同一versionのcontent PDFを専用pinで保護し、保持世代数を超えても判定対象と表示対象が残るようにした。
  旧基準の同一世代PDFが欠けている場合は、保存済みExcelからハッシュとPDFを一組で再生成し、
  今回版・前回版の両方を実ファイルで検証してから比較結果を保存する。
- 自動比較結果も保存後に再読込し、scopeと比較元／比較先のsnapshotId・versionIdを検証してから
  完了イベントを記録する。保存不整合がある比較を変更バッジへ載せない。
- 変更なしシートは初回の一括画像化から除外し、選択時だけ生成するようにした。
  別シートの生成ジョブが実行中だった場合は完了後に対象シートを再要求する。
- 差分詳細アルゴリズム版を`4`へ更新し、上記の整合性・排他・遅延生成をselfcheckへ追加した。

## 任意の過去2版の視覚比較（2026-07-30）

- 履歴画面で比較元と比較先を選び、保存済みの任意2版を既存の差分詳細ダイアログで
  左右比較・重ね合わせ・領域移動できるようにした。比較結果が無い組合せも、
  保存済みの画像ハッシュとcontent PDFからオンデマンド生成する。
- 履歴比較は短い専用キャッシュ名へ保存し、自動比較の
  `comparison-baseline.json`や最新PDFの変更バッジを変更しない。
- 自動比較と履歴比較で同じ2版を選んでも生成済み詳細が混線しないよう、
  キャッシュキーへ比較scopeを含め、差分詳細アルゴリズム版を`3`へ更新した。
- MAX_PATH対策後の短縮比較ファイル名をJSON内の`baselineSnapshotId`で検索するよう修正し、
  旧ファイル名形式を前提にした履歴差分検索の不整合を解消した。
- 履歴画面に選択中の比較元／比較先日時と入れ替え操作を追加し、日英それぞれで
  同じ期間の変更を担当者が素早く見比べられるようにした。

## セキュリティ強化（2026-07-30）

- `server.ps1`をランチャーを介さず単独起動した場合も、32バイトの
  `RandomNumberGenerator`からURL安全なトークンを生成するようにした。
- クエリ、ヘッダー、Cookieから受け取るトークンは、UTF-8文字列のSHA-256値を
  全バイト走査する固定時間比較で照合するようにした。PowerShellの既定の
  大文字小文字を区別しない`-eq`には依存しない。
- 上記2点を`selfcheck.py`の回帰検査へ追加した。
- 初回PDF作成直後など、まだ比較基準または比較結果が無い状態で差分詳細APIを開いた場合に、
  空の版IDを履歴パスへ渡してHTTP 400になる問題を修正した。正常な`unavailable`状態を返す。
- PDFジョブ完了後の画像解析と、直後に開始された次版PDF作成が重なった場合でも、
  現在版manifestの`previousSnapshotId`と保存済み画像ハッシュから比較基準を回復し、
  比較結果が欠落しないようにした。
- 各レンダー版へ`comparison-analysis.json`を保存し、比較できなかった場合も
  `unavailable`の理由を後から診断できるようにした。
- 深い提出フォルダでは比較JSONのパスが260文字を超え、判定は完了しているのに
  保存だけ失敗する問題を修正した。比較ファイル名、差分キャッシュキー、
  シートキー、画像格納フォルダをハッシュ短縮し、PowerShell 5.1でも扱える長さにした。
  キャッシュレイアウト変更に伴い差分詳細アルゴリズム版を`2`へ更新した。
- JSONの原子的保存で使用するGUID付き一時パスがMAX_PATHを超えた場合も、
  例外を捕捉して短い最終パスへの共有直接書き込みへ縮退するようにした。
- PDFBoxが生成するラスタ作業画像を深い履歴キャッシュ内ではなく、
  短いWindows TEMP配下へ作成し、完成PNGだけを履歴へ保存するようにした。

## 差分詳細・視覚比較（2026-07-29）

- 登録済みExcelの変更バッジをボタン化し、前回版と現在版を同じ画面で確認できる
  差分詳細ダイアログを追加した。
- シート単位の変更・追加・削除・判定不能・変更なしを一覧化し、件数バッジで絞り込めるようにした。
- content PDFを150 DPI・RGBで画像化し、RGB最大差18、微小ノイズ除去、16px以上の
  連結領域、6px余白の条件で変更領域を生成する機能を追加した。
- 変更は琥珀色＋実線＋M、追加は青色＋実線＋A、削除は赤色＋破線＋D、
  判定不能は灰色＋点線＋?で表示する。強調のON/OFFと0%／25%／50%の濃度に対応した。
- 左右のスクロールと倍率を同期し、左右比較／重ね合わせ、全体表示／幅合わせ、
  ページ移動、前後の変更領域への移動に対応した。
- 差分画像はバックグラウンドジョブで作成し、現在版・比較基準版・アルゴリズム版に紐づけて
  履歴内へキャッシュする。シート単位で進捗を保存するため、ダイアログを閉じても処理は継続する。
- `GET /api/history/diff-detail`、`POST /api/history/diff/prepare`、
  `GET /api/history/diff-page`を追加した。画像取得は履歴インデックスとmanifestを照合し、
  任意パスを受け付けない。
- 1100px以下では前回版／現在版をタブ切替にし、Esc、フォーカストラップ、起点への
  フォーカス復帰、色以外の記号・枠線・凡例を実装した。

## Codexレビュー修正（2026-07-29）

- 履歴・差分・自動処理APIから受け取る `workbookId` / `snapshotId` / `versionId` を、
  保存先の単一パス要素として検証するようにした。区切り文字、ドライブ指定、`..`、
  制御不能な長さを拒否し、管理フォルダ外の参照・書き込みを防止する。
- 履歴の保護情報を書き込めなかった場合に、成功応答を返さずエラーとして通知するようにした。
- ローカルHTTPサーバーのリクエスト本文を1 MiBに制限し、不正な `Content-Length`、
  本文が途中で切れたリクエスト、過大なリクエストを HTTP 400 で拒否するようにした。
- 画面側のAPI共通処理で、`FormData` / `Blob` をJSON文字列化して空の本文にしてしまう
  不整合を修正した。
- 「Excel登録・PDF作成」の変更列で、追加シートが表示されず「変更分のみ表示」からも
  漏れていた問題を修正した。ブック単位では `追加 Nシート`、ページ単位では `追加` と表示する。
- 1440px前後の画面では未登録Excelを約1/3、登録済みExcelを約2/3の横配置にし、
  情報量の多い登録済み表へ広く割り当てた。1320px以下では縦配置に戻し、変更列は230px確保する。
- Excel一覧ではファイル名を主情報として省略せず折り返し表示し、更新日時／PDF作成日時は
  ファイル名の下へ補助情報として配置した。横幅を日時列に奪われず、ファイルを識別しやすくした。
- 登録済みExcelの「変更」と「状態」を「PDF状況」へ統合した。PDF作成前は
  「差分は作成後に確認」、作成後だけ「前回PDFとの差分」を表示し、古い差分結果と現在の
  PDF作成要否が矛盾して見える問題を解消した。
- 上記の保存パス検証とHTTP本文制限を自己診断の回帰チェックへ追加した。

## 実運用での発見 その4（2026-07-29・P0）

**日本語サーバーを起動すると、稼働中の英語サーバーが強制終了される**（逆も同様）。
E側で作業中にJ側を立ち上げると画面が「Failed to fetch」になり、PDF作成中なら結果も失われる。

`launch.ps1` の `Stop-StaleUiServerProcesses` は、起動前に古いUIサーバーを掃除する。
その判定が「コマンドラインに server.ps1 を含むか」だけで `-Mode` を見ていなかったため、
別言語の稼働中サーバーまで `Stop-Process -Force` の対象になっていた。
`-AutoSchedulerPath` の子プロセスも除外されておらず、巻き添えで落ちていた。

- 停止対象を「同じ `-Mode` のUIサーバー」に限定
- `-RenderJobPath`（PDF作成の子）に加えて `-AutoSchedulerPath`（自動処理の子）も除外
- 自己診断に回帰チェックを追加

なお `app\tools\stop-reportbinder.cmd` は「ReportBinderを止める」ための道具なので、
従来どおり両言語をまとめて停止する（仕様どおり）。

## 実運用での発見 その3（2026-07-29・P0）

日本語ワークスペースで全17件のPDF作成が「引数の型が一致しません」で失敗する。
英語側は正常。違いは **J側は pages が0件で、ページを新規追加する経路を通る** こと。

`pages` は JSON 由来の `PSCustomObject` で構成されるのに、
新規ページだけ `[ordered]@{}`（`OrderedDictionary`）で作っていたため、
コレクション内に2種類の型が混在していた。
Windows PowerShell 5.1 はこの混在を `Sort-Object` などの型比較で
`ArgumentException`（Argument types do not match）として弾くことがある。
PowerShell 7 では再現しないため、AST解析でも pwsh 実行でも検出できなかった。

- 新規ページを `[pscustomobject][ordered]@{}` に変更し、`pages` の要素型を統一
- `Renumber-VolumeOrder` / `Apply-DefaultNumberingPerVolume` のソートキーを型安全化
  （`[double](Get-DataProperty $_ 'order' 0)` と `[string](Resolve-PageId $_)` に統一。
  後者は `$_.order` を直接参照しており、プロパティ欠損時に型が揺れていた）
- `Get-ErrorDetail` を強化。従来は `Exception.ToString()` が取れないと
  メッセージ1行だけになり原因追跡が不可能だった。
  例外の型・HResult・.NETスタック・内部例外（5段まで）・発生行・errorId を、
  取得できたものから必ず積むようにした

## 実運用での発見 その2（2026-07-29・P0）

`renders` フォルダは作られるのに `visual-hashes.json` が一切書かれない、という状態が残っていた。
手動で `PdfPageAnalyzer` を実行すると exit=0 でハッシュも正常に出るのに、
アプリ経由では必ず失敗扱いになる。

原因は **Windows PowerShell 5.1 の `2>&1` と `$ErrorActionPreference = 'Stop'` の組み合わせ**。
PS5.1 ではネイティブコマンドの stderr を `2>&1` で取り込むと ErrorRecord としてパイプラインに流れ、
`Stop` 設定下では NativeCommandError の終了エラーになる。
PDFBox は日本語フォントを含むPDFで
`Format 14 cmap table is not supported and will be ignored` を stderr に出すため、
解析が成功して `result.json` を書いていても、その手前で例外になり `catch` へ落ちていた。
結果、`render-manifest.json` だけが書かれ `visual-hashes.json` は書かれない。

- `Invoke-NativeCapture` を追加。呼び出しの間だけ `ErrorActionPreference` を `Continue` にし、
  終了コードと出力を文字列として回収する
- Java を呼ぶ5箇所すべてを置き換え
  （`PdfPageAnalyzer` / `BatchPdfSplitter` / `ReportPdfComposer` 2経路 / `java -version`）
- 自己診断に、`Invoke-NativeCapture` 以外の生の `2>&1` を禁止する回帰チェックを追加

Linux の検証環境では PowerShell を経由しないため再現しなかった。
PS7 はこの挙動を廃止しているため、AST解析や pwsh での実行でも検出できない。

## 実運用での発見（2026-07-29・P0）

有効化後の実機確認で、**画像ハッシュの解析が一度も実行されていない**ことが判明した。
`structure.json` の `lastRenderedSnapshotId` は正しく入るのに
`input-history\<workbookId>\<snapshotId>\renders` が作られず、
「変更」列が永久に空欄のままになる。エラーは出ない（解析失敗はPDF作成を止めない設計のため）。

原因は `Render-Workbook` 末尾の `$Script:PendingAnalysis` の扱い。
共有Excelを使う一括ジョブ（`KeepExcelOpen = $true`）では、
`Invoke-RenderJobFromFile` が `$deferredAnalyses` へ回収してから
Excelとロックを解放したあとに解析する設計だが、
`Render-Workbook` が `KeepExcelOpen` に関係なく `$Script:PendingAnalysis = $null` を
先に実行していたため、呼出元が回収する時点では常に `$null` だった。
画面からのPDF作成は必ずこの一括ジョブ経路を通るため、解析が一切走っていなかった。

- `KeepExcelOpen` のときは `$Script:PendingAnalysis` を消さずに呼出元へ渡すよう修正
- 未使用のまま残っていた `Invoke-DeferredAnalysis`（どこからも呼ばれていない死んだ関数）を削除
- 自己診断に、クリアが `KeepExcelOpen` ガードより後にあることの回帰チェックを追加

**適用後、各Excelを1回ずつPDF作成し直して比較基準を作り直す必要がある。**
それまでに作られた検知版には `renders` が無いため比較できない。

## 承認反映（2026-07-29）

Phase 0（入力履歴の業務承認）が確定したため、配布物の既定値と手順書を更新した。コードの変更はなし。

- `app\default-config.json` の `inputHistory.retainSourceVersions` を 2 → **5** に変更。
  正式版に使っていない検知版を最新5世代まで残す。
  正式版に使った版は pin により世代枠の対象外で、`sourceRetentionDaysAfterBuild` は `null`
  （期間では消さない）のままとし、不要になった時点で手動整理する。
- `docs\INPUT_HISTORY_POLICY.md` を追加。承認事項4件、`policy.json` の作り方、
  保持の仕組み（世代数と pin の違い）、設定値の配り方、手動整理の手順、段階的な有効化をまとめた。
- 設定値は共有側ではなく `%LOCALAPPDATA%\ReportBinder\config.json` を参照する。
  既に起動したことのあるPCでは既存キーが上書きされないため、
  `default-config.json` の変更は未起動のPCにだけ反映される点を明記した。

## レビュー修正 第4回（2026-07-29）

第3回修正版の再レビュー。第3回の修正内容はいずれも妥当で、
PowerShell 7.4.6 での構文解析（全7本エラー0）も通過した。以下2点のみ修正した。

- **配布ZIPの日本語ファイル名が文字化けする問題を修正（最優先・配布不能レベル）**。
  第3回のZIPはエントリ名をUTF-8バイトで書きながら
  「言語エンコーディングフラグ（汎用目的ビット11）」を立てていなかったため、
  日本語Windowsのエクスプローラーが名前をCP932と誤解し、
  `日本語管理.vbs` / `英語管理.vbs` / `docs\ReportBinder_UIUX改修指示書_V4.md`
  の3件が文字化けした状態で展開される。起動用VBSが読めなくなる。
  展開後の `selfcheck.py` もこの3件を「missing」として検出する。
  `app\tools\package-release.ps1` の `New-Utf8Zip`（V5-P0(#1)で導入済みの正規パッケージャー）
  と同じ方式で再パッケージした。
  自己診断に、パッケージャーが `New-Utf8Zip` を使い続けているかの回帰チェックを追加。
- 自動スケジューラーの停止確認間隔を 100ms → 500ms に変更。
  `ControlPath` は共有ドライブ上にあるため、100ms間隔だと利用者1人あたり毎秒10回の
  SMB `Test-Path` が常時発生する。親側は `WaitForExit(2500)` で待つため、
  500msでも正常終了と `finally` の後片付けは間に合う。

### 検証（第4回）

- PowerShell 7.4.6 で全7本の `.ps1` を構文解析：**エラー0**（第3回版・第4回版とも）
- `selfcheck.py`：合格。**ZIP再展開後も合格**（第3回のZIPは文字化けにより不合格）
- `app.js` 構文確認：合格 ／ 全 `.ps1` の UTF-8 BOM：確認済み
- ZIPエントリの UTF-8 フラグ（bit11）が非ASCII名で立っていることを確認
- **Windows上のExcel COM・VBSを含むE2E試験は未実施**

## レビュー修正 第3回（2026-07-29）

第2回修正の再レビューで見つかった後処理・キャッシュ境界の不具合を修正。データ形式の変更はなし。

- 履歴容量の60秒キャッシュを `language + input-historyルート` 単位に変更し、dataDir切替直後に旧ワークスペースの容量を表示する問題を修正
- `Reset-ConfigCaches` から履歴容量キャッシュも無効化
- TCP listenerの生成・開始失敗時でも自動スケジューラーを必ず停止するよう、サーバー初期化全体を `try/finally` 内へ移動
- スケジューラー子プロセスの10秒Sleepを100ms単位の停止確認へ変更。正常終了を待ってから最終手段としてKillするため、ロック解放・状態復旧の `finally` が通常は実行される
- スケジューラーの制御JSONと `.stop` ファイルを終了時・起動失敗時に削除し、`schedulerRunning` を実プロセスの生存確認で返すよう修正
- 巻き戻し済みトランザクションの `state\final-backups\<transactionId>` が無期限に残る問題を修正。巻き戻し完了時に削除し、30日ジャーナル掃除時にも安全側で削除
- PDF.jsの説明を `README.md`、`THIRD_PARTY_NOTICES.md`、`docs/THIRD_PARTY_SETUP.md`、`docs/API.md` まで統一
- 自己診断へ上記の回帰チェックを追加

## レビュー修正 第2回（2026-07-29）

ホットパスのディスクI/Oを中心とした性能不具合の修正。機能・データ形式の変更はなし。

- `Get-AppConfig` が呼ばれるたびに `config.json` を書き戻していた問題を修正。
  `Get-Paths` → `Get-WorkspacePath` 経由でほぼ全関数から呼ばれるため、
  検知版を1件参照するごとにローカル設定ファイルへの書き込みが発生していた。
  既定値を実際に補完したときだけ書き、結果は2秒キャッシュする（`Reset-ConfigCaches` で無効化）
- `Get-Paths` が共有ドライブ上の `common\paths.json` を毎回読み直していた問題を修正（同キャッシュ）
- `Get-WorkspacePolicy`（`Test-InputHistoryEnabled` / `Test-SourceRetentionEnabled`）を5秒キャッシュ。
  `Write-HistoryEvent` などのホットパスから多数回呼ばれていた
- `Get-InputHistorySizeMb` が `input-history` 配下を全再帰列挙していた問題を修正。
  `/api/state` のポーリングごとに実行されていたため60秒キャッシュとし、掃除後に強制再計測する
- `Get-LatestComparison` がブック1件ごとに `structure.json` を丸ごと読み直していた問題を修正。
  読込済みのブックを受け取れるようにし、`/api/state` の90回の再読込を1回にした
- `Stop-AutoSchedulerProcess` が定義のみで一度も呼ばれていなかった問題を修正。
  サーバー終了時に呼び出す（従来は親PID監視のみで、子プロセスが最大10秒残り `auto-owner` ロックを保持していた）
- 完了済み・巻き戻し済みの出力トランザクションのジャーナルが無期限に溜まる問題を修正（30日で削除。
  `manual-recovery-required` は担当者が確認するまで残す）
- `app/web/pdfjs/README.md` の記述を実装に合わせて訂正。
  V5時点のプレビューは blob URL + iframe（ブラウザ内蔵ビューア）であり、PDF.js は使用していない。
  同梱ファイルは今後の視覚差分表示に向けた先行配置である旨を明記した
- 自己診断に上記の回帰チェックを追加

### 検証（第2回）

- PowerShell 7.4.6 で `server.ps1` ほか全 `.ps1` の構文解析：**エラー0**
- ロック用スクリプトブロックの動的スコープ衝突をAST走査で検査：実害のある取り違えなし
- 設定・パス・ポリシーのキャッシュを実行して動作確認（初回作成／定常読取で書き込みなし／
  キー欠落時の補完と書き戻し／`Save-AppConfig` での無効化／承認フラグの反映）
- `PdfPageAnalyzer` を実PDFで実行し、同一PDF＝同一ハッシュ・1行変更で別ハッシュを確認
- **Windows上でのExcel COM / VBS起動を含むE2E試験は未実施**

## レビュー修正（2026-07-29）

- カスタムTCPサーバーのクエリ文字列が PowerShell により配列へ展開され、正しいトークンでも API が HTTP 403 になる問題を修正
- レンダリングロックのラッパーが PowerShell の動的スコープで自身を再帰実行し、ブックロックへ自己衝突する問題を修正
- Windows PowerShell 5.1 で `List[object]` を `@()` 変換するとページ追加時に「引数の型が一致しません」になる問題を修正
- レンダリング失敗ログへ例外型・PowerShellスタック・発生行を記録し、原因を追跡できるように改善
- `ReportPdfComposer.jar` を再ビルドし、欠落していた `PdfPageAnalyzer.class` を同梱
- 再ビルド用の一時 `classes` フォルダーを配布物へ残さないように修正
- リリースZIP名を `ReportBinder_V5_*` に修正
- 自己診断に、クエリ文字列コレクション・解析クラス同梱・一時クラスフォルダーの回帰チェックを追加

## Stage 1 — 基盤

Phase 1A 以降が依存する土台のみ。**この時点では動作は V4.1 と同じ**で、履歴・差分・自動化の機能はまだ入っていない。

### 決定事項

- Excel COM は**言語ごとに1ジョブ**に制限する（`locks\render-engine.lock`）。

### server.ps1

| 区分 | 内容 |
|---|---|
| ハッシュ表現 | `Normalize-FileHash` を追加。`New-Sha256`（64文字・大文字・prefixなし）と `Get-Sha256Text`（`sha256:`+小文字）の混同を防ぐ |
| ID規則 | `New-RbId` / `New-RbVersionId` / `New-UniqueDirectory` を追加。`versionId` を秒単位からミリ秒+GUID8へ変更（同一秒の2回処理で世代フォルダが混ざる問題） |
| ロック | `Try-AcquireLockHandle` / `Release-LockHandle` を追加（`Invoke-WithLock` は body 終了でハンドルを閉じるため、tick をまたいだ保持ができない）。`Invoke-WithRenderLock` を追加し、取得順序を `render-engine` → `render_<workbookId>` に統一。旧 `workbook_<id>.lock` は廃止 |
| フィールド所有権 | `Render-Workbook` から `currentExcel*` の書き込みを削除。コミット時のコピー対象からも除外。これらは `Scan-Updates` の専有 |
| レンダリング成功時 | ロック内で最新の `currentExcelHash` と突き合わせ、一致すれば `rendered-unchecked`、不一致なら `excel-updated`（ページは `stale`）。content-pdf は保存する |
| レンダリング失敗時 | `Set-WorkbookRenderError` に `AttemptedSnapshotId` / `AttemptedHash` を追加。試行した版が現在版でなければ `render-error` にせず `excel-updated` のままにし、ページの status も上書きしない。失敗情報は `lastRenderErrorSnapshotId` / `lastRenderErrorHash` に残す。3つの catch 経路すべてに `Get-LastRenderAttemptFor` 経由で試行版を渡す |
| 環境指紋 | `Get-RenderEnvironmentFingerprint` を追加（`excelVersion` / `osVersion` / `activePrinter` / フォント / 印刷プロファイル版。`pcName` は診断情報として主判定から除外）。`Reset-RenderEnvironmentForJob` をレンダリングジョブの開始点2箇所に挿入し、サーバー稼働中1回だけだった取得を毎ジョブに変更 |
| 承認ポリシー | `Get-WorkspacePolicy` / `Test-InputHistoryEnabled` / `Test-SourceRetentionEnabled` を追加。`<dataDir>\common\policy.json` を参照する。`sourceRetentionApproved` は `dataDir` が提出フォルダ配下にあることも確認する |
| 設定マージ | `Merge-ConfigDefaults` を追加し、`Get-AppConfig` がローカル config と `default-config.json` をキー単位で再帰マージするよう変更。既存利用者に新キーが届くようにする |
| 矛盾設定 | `Get-AutoRenderSettings` が `autoRender.enabled=true` かつ履歴未承認のとき自動処理を無効化して警告する |
| スケジューラー | `param` に `-AutoSchedulerPath` / `-ParentProcessId` を追加（Stage 3 で使用） |

### その他

- `app/default-config.json` に `inputHistory` / `autoRender` を追加（`autoRender.enabled` は `false`）
- `docs/POLICY_SAMPLE.json` を追加
- `app/tools/selfcheck.py` に V5 の回帰チェックを追加（フィールド所有権、3つの catch 経路、ハッシュ形式、ID粒度、ロック順序、承認ポリシー、設定マージ、環境の毎ジョブ取得）

## Stage 2 — Phase 1A: 検知版スナップショット

- `input-history\<workbookId>\<snapshotId>\` に manifest / source.xlsx / renders / pins / leases を配置
- `Ensure-SnapshotMetadata`（重複排除）と `Capture-RenderInput`（入力の確保）を分離。同じ内容が再登場して現物が削除済みでも、レンダリング入力を必ず確保する
- 保存手順はハッシュ検証つき（コピー後・移動後の2回）。`manifest.json` を最後に書き、その存在を完成マーカーにする
- コミットは compare-and-set。**PC の時刻ではなく提出ファイルの ticks / size / hash で新旧を判定する**
- pins（`final-pdf_<buildId>` / `comparison-baseline` / `manual`）と leases（期限つき）をファイルの作成・削除で管理
- 掃除は2段階。段階1は `source.xlsx` のみ削除（`sourceRetentionDaysAfterBuild` を適用）、段階2は pin が無いときだけフォルダごと削除
- 常時保護：`currentSnapshotId` / `pendingSnapshotId` / `lastRenderedSnapshotId` / baseline
- `Remove-WorkbookContentPdfs` を保持世代数＋pins/leases 対応に変更。レンダリング中の個別削除は廃止
- 登録解除では履歴を消さない（`Remove-WorkbookContentPdfsAll` は履歴無効時のみ）
- 縮退モード（現物保存が未承認）：`state\jobs\<captureId>\` に一時コピーし、ジョブ完了時と `ephemeralCopyMaxAgeMinutes` 超過で必ず削除

## Stage 3 — Phase 2A: 検知パイプライン

- `server.ps1 -AutoSchedulerPath -ParentProcessId` でスケジューラーモードを起動（独立スクリプトにしない。既存関数を共用するため）
- **親PID監視**で子プロセスを終了。tick は10秒でスリープせず、ブックごとに直列180秒待たない
- ブック単位の所有権 `locks\auto-owner_<workbookId>.lock` を `Try-AcquireLockHandle` で tick をまたいで保持
- 対話型Excelの判定は `MainWindowHandle != 0` と `~$<ファイル名>.xlsx` の存在（単純なプロセス有無では止まりすぎる）
- レンダリングは既存の子ジョブ方式（`Start-RenderJob`）に委譲
- 起動時リカバリー：`rendering` / `ready` を `waiting` へ戻し、消えた `pendingSnapshotId` を破棄

## Stage 4 — Phase 2B: 画像ハッシュと比較

- `PdfPageAnalyzer.java` を追加。**RGB / 150dpi**、ピクセル入力形式を `[幅4][高さ4][RGB行優先]`（alpha 除外）に固定。PNG は保存しない
- 環境指紋は `excelVersion` / `osVersion` / `activePrinter` / フォント / 印刷プロファイルから算出（`pcName` は診断情報で主判定に含めない）
- 比較は3経路：環境一致なら保存済みハッシュ、不一致なら前回 `source.xlsx` を現在環境で再レンダリング、現物が無ければ打ち切って今回版を基準にする
- `Render-SnapshotForComparison` は structure / content-pdf / volumes / 出力履歴を一切変更しない。PDF だけ捨て、`visual-hashes.json` は残す
- baseline は可変ポインタ（`input-history\<workbookId>\comparison-baseline.json`）＋pin。**解析に成功したときだけ**更新する
- 解析は PDF 作成のクリティカルパスの外。失敗しても PDF 作成は成功扱い（判定は `unknown`）

## Stage 5 — Phase 1B / 2C: アーカイブ・レイアウト履歴・出力トランザクション

- 最終PDFアーカイブ（`final.pdf` / `manifest.json` / `metadata.json` / `sha256.txt`）。一時フォルダで完成させてから `buildId` フォルダへ移動する冪等方式
- `metadata.json` の `renderEnvironments` は fingerprint をキーにした辞書（1つの最終PDFが複数PCの出力を含みうるため）。組版したPCは `composerEnvironment`
- レイアウト投影スナップショットと限定復元。適用するのは `title` / `volume` / `enabled` / `order` / `orderManual` / `numberingMode` / `numberingManual` のみ
- 復元前プレビューと `pre-restore` スナップショット（復元の取り消し用）
- `Invoke-FinalBuildTransaction`：**単体出力もまとめて出力も同じ経路**。8段階のジャーナルを副作用の前に書き、対象は `pageCount > 0` の volume のみ
- 復旧は `oldPdfHash` / `newPdfHash` と実ファイルの照合を正とする。どれとも一致しなければ自動で上書きせず `manual-recovery-required`
- 起動時復旧も `final-build_<category>.lock` を取得する

## UI

- 登録済みExcelに「変更」列（`変更 Nシート` / `変更なし` / `判定不能` / `比較不能`）
- ページ構成に変更バッジと「変更分のみ表示」トグル
- Excel画面に自動処理の状態（静止待ち・保留理由・今すぐ実行）と容量警告
- 最終PDF画面に変更履歴タイムライン
- 「本体・補足をまとめて出力」を `/api/final/build-all` の1回呼び出しへ変更（本体だけ成功する状態を作らない）

## 追加API

```
GET  /api/history/timeline      GET  /api/history/snapshots    GET  /api/history/diff
GET  /api/history/content-pdf   POST /api/history/pin          POST /api/history/unpin
GET  /api/layout/snapshots      POST /api/layout/restore/preview  POST /api/layout/restore
GET  /api/final/archives        POST /api/final/build-all
GET  /api/auto/state            POST /api/auto/run-now
```

## 承認と機能ゲート

`<dataDir>\common\policy.json` が未作成、または `inputHistoryApproved` が `false` の間は、
履歴・差分・自動処理はすべて動作せず、V4.1 と同じ挙動になります（サンプル: `docs/POLICY_SAMPLE.json`）。

```
inputHistoryApproved    : 検知版の記録と差分機能
sourceRetentionApproved : 提出Excel現物の保存（false なら一時コピーのみ）
```

`sourceRetentionApproved` は、`dataDir` が提出フォルダ配下にあることも起動時に確認します。
**なお policy.json は技術的なアクセス制御ではなく運用フラグです。**共有 `dataDir` に書き込める利用者は編集できます。

## 検証状況

- `app/tools/selfcheck.py`：**通過**（`PdfPageAnalyzer.class` 未同梱の警告あり）
- 括弧バランス：ベースラインとの差分 0
- **PowerShell の実行・構文チェックは未実施**（Linux 検証環境に `pwsh` が無いため）。Windows での起動確認が必要
- Excel COM / PDF レンダリング / VBS 起動を含むエンドツーエンド試験は未実施
