---
name: verify-report-binder
description: 実配布フォルダーの起動、Office 原稿の PDF 化、提出用 PDF とワークスペース排他を Fast で検証する。
---

Windows PowerShell 5.1 で `scripts/Invoke-Verify.ps1 -Tier Fast` を実行する。Edge、Excel/Word/PowerPoint、検証済みポータブル依存物（app/tools/install-thirdparty.ps1）、Python と openpyxl、python-docx、python-pptx、pypdf、websocket-client が必要。Office アプリを閉じてから実行する。

配布ビルドはこの検証と共通の Test-VerifyEvidence.ps1 を通過後に成果物を確定する。内部の再帰防止に -SkipEvidenceGate を用いる。証跡は .verify-evidence に記録する。