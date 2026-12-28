# PDF 実行環境の準備と修復

配布版には Windows x64 用の Python と PDF.js が入っています。開発用の取得直後や破損時は、ネットワークに接続した環境で `app\tools\install-thirdparty.cmd` を実行します。修復後は PowerShell から `.\app\tools\verify-thirdparty.ps1` を実行してください。

## PDF の構造検査・分割・結合

[CPython 3.13.14](https://www.python.org/downloads/release/python-31314/) の `python-3.13.14-embed-amd64.zip` を取得します。
SHA-256 が `90b4e5b9898b72d744650524bff92377c367f44bd5fbd09e3148656c080ad907` と一致したときだけ `app/lib/python/` へ展開します。検証時には各ファイルの SHA-256 と一覧も確認します。
同梱の `python.exe -B` で `app/tools/pdf_engine.py` を起動し、標準ライブラリだけを使います。`python313._pth` の `import site` は無効のままにしてください。

## 描画とプレビュー

Windows.Data.Pdf と Windows.Graphics.Imaging が必要です。C# のコンパイル結果は通常 `%LOCALAPPDATA%\ReportBinder\assembly-cache` に置きます。
画面はブラウザ内蔵ビューアと PDF.js 5.7.284 を使用します。導入スクリプトは npm レジストリの `dist.integrity` で tarball の SHA-512 を照合し、Windows の tar.exe で本体、worker、LICENSE、cmaps、standard_fonts を展開します。ライセンスは `THIRD_PARTY_NOTICES.md` を参照してください。

暗号化、破損、未対応形式の原稿は登録できません。保護を解除するか、Edge で「PDF として印刷」してから登録してください。印刷し直すとリンクなどが失われる場合があります。
