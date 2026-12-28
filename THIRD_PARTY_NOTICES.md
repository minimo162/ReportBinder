# Third-party notices

ReportBinderは次の第三者コンポーネントを利用します。

## CPython 3.13.14

Windows embeddable package (64-bit) を `app/lib/python/` に同梱し、PDF の構造検査・分割・結合に使用します。
Python Software Foundation License Version 2（PSF License v2）および各同梱コンポーネントの条件は `app/lib/python/LICENSE.txt` を参照してください。
公式配布元は https://www.python.org/downloads/release/python-31314/ です。

## PDF.js

- 用途: PDF のプレビューと差分表示。ブラウザ内蔵ビューアも使用します。
- 配置: `app/web/pdfjs/`
- 既定バージョン: pdfjs-dist 5.7.284
- ライセンス: Apache License 2.0
- 同梱ライセンス: `app/web/pdfjs/LICENSE`
- バージョン・検証情報: `app/web/pdfjs/PDFJS_VERSION.txt`

`install-thirdparty.ps1`はnpmレジストリが返す`dist.integrity`（SHA-512 SRI）でパッケージtarballを検証し、
検証済みパッケージから`pdf.min.mjs`、`pdf.worker.min.mjs`、`LICENSE`を取り出します。
