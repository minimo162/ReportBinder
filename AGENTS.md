# ReportBinder
- 完成フォルダーのファイルを確定してから integrity-manifest.json を作り、起動時の除外規則と一致させる。
- selfcheck.py はクリーンなソースツリーで実行し、生成物はリポジトリ外または .verify-evidence に置く。
- Office COM の参照を finally で解放し、この処理が所有するプロセスだけを回収する。
- 実物検証の完了には verify-report-binder Fast 全項目と Test-VerifyEvidence.ps1 の終了コード 0 が必要。
- Claude の接続は PowerShell で New-Item -ItemType Directory -Force .claude\skills を実行後、New-Item -ItemType Junction -Path .claude\skills\verify-report-binder -Target (Resolve-Path .agents\skills\verify-report-binder) で再作成する。