from pathlib import Path
import json, os, re, shutil, subprocess, sys, tempfile, time, zipfile

# --static-only は PowerShell の下位セルフチェックを飛ばす。あれだけが同梱JREを
# 必要とし、変更ごとの門はJREの導入(約93秒)ごと省きたいため。文字列の固定や
# サーバー実装への assertion といった実際に鳴る検査は、すべて静的側にある。
STATIC_ONLY = '--static-only' in sys.argv

root = Path(__file__).resolve().parents[2]
required = [
    '資料をPDFにまとめる.cmd','共有フォルダー用フォルダー作成.cmd','README.md','THIRD_PARTY_NOTICES.md','app/server.ps1','app/default-config.json','app/runtime-version.json','app/launch.ps1',
    'app/web/index.html','app/web/style.css','app/web/app.js','app/web/diff-worker.js','app/lib/pdfbox/ReportPdfComposer.jar',
    'app/lib/pdfbox/src/ReportPdfComposer.java','app/lib/pdfbox/src/BatchPdfSplitter.java','app/lib/pdfbox/src/PdfBatchRasterizer.java','app/lib/pdfbox/build.ps1',
    'app/tools/install-thirdparty.ps1','app/tools/install-thirdparty.cmd','app/tools/verify-thirdparty.ps1','app/tools/select-folder.ps1','app/tools/package-release.ps1',
    'app/tools/diff-image-pages.ps1','app/tools/diff-image-batch.ps1','app/tools/DiffImageEngine.cs',
    'app/tools/fixtures/structure-v1-ja.json','app/tools/fixtures/structure-mixed-order.json',
    'app/tools/fixtures/structure-v2-generalized-ja.json','app/tools/fixtures/structure-v3-migration-expected.json','app/tools/schema-v3-selfcheck.ps1','app/tools/output-publish-selfcheck.ps1','app/tools/pack-change-selfcheck.ps1','app/tools/source-adapter-selfcheck.ps1',
    'app/tools/pdf-source-adapter-selfcheck.ps1','app/tools/word-source-adapter-selfcheck.ps1','app/tools/word-render-worker.ps1','app/tools/powerpoint-render-worker.ps1','app/tools/create-word-adapter-fixtures.py','app/tools/history-generalization-selfcheck.ps1','app/tools/final-composition-selfcheck.py','app/tools/operational-readiness-selfcheck.ps1',
    'app/tools/create-scale-benchmark-fixtures.py','app/tools/create-scale-benchmark-workbooks.mjs','app/tools/scale-benchmark.ps1','app/tools/ci-selfcheck.ps1','app/tools/history-logic-selfcheck.ps1','app/tools/create-pdf-diff-corpus.py','app/tools/pdf-diff-corpus-selfcheck.ps1','tests/pdf-diff-corpus.mjs','docs/PDF_DIFF_CORPUS.md','app/tools/ci-requirements.txt',
    '.github/workflows/thirdparty-check.yml','.github/workflows/release.yml',
    'tests/diff-regression.mjs','tests/numeric-sheet-selection-regression.py','tests/page-board-lanes-regression.mjs','tests/page-board-save-queue-regression.mjs','tests/spread-diff-regression.mjs','tests/final-target-readiness-regression.mjs','tests/history-compare-review-regression.mjs','tests/pack-change-view-regression.mjs','tests/unregistered-file-sort-regression.mjs','tests/pdf-image-layout-regression.mjs','tests/pdf-image-pane-regression.mjs','tests/sheet-assignment-regression.ps1','tests/speed-regression.ps1','tests/quick-intake-and-diagnostics.py','docs/API.md','docs/THIRD_PARTY_SETUP.md','docs/ReportBinder_UIUX改修指示書_V4.md','docs/GENERALIZED_DOCUMENT_PACK_DESIGN.md','docs/OPERATIONS_GUIDE.md','docs/SCALE_BENCHMARK.md','docs/benchmarks/scale-benchmark-windows-20260807.json'
]
missing=[x for x in required if not (root/x).exists()]
if missing: raise SystemExit('missing: '+', '.join(missing))
if (root/'app/config.json').exists(): raise SystemExit('runtime app/config.json must not be distributed')
json.loads((root/'app/default-config.json').read_text(encoding='utf-8'))

scale_benchmark=(root/'app/tools/scale-benchmark.ps1').read_text(encoding='utf-8')
for needed in ['Interactive Office session is required', "'/api/scan-updates'", "onlyUpdated=$true",
               "'/api/final/build-all'", 'ConvertTo-ReadinessSummary', 'acceptanceThresholds',
               'exactlyThreeSourcesDetected', 'Remove-BenchmarkWorkspace']:
    if needed not in scale_benchmark: raise SystemExit(f'scale benchmark acceptance coverage missing: {needed}')
scale_fixture=(root/'app/tools/create-scale-benchmark-fixtures.py').read_text(encoding='utf-8')
for needed in ['--update-only', 'create_pdf', 'create_word', 'WD_BREAK.PAGE', 'document.add_table']:
    if needed not in scale_fixture: raise SystemExit(f'scale PDF/Word fixture coverage missing: {needed}')
scale_workbooks=(root/'app/tools/create-scale-benchmark-workbooks.mjs').read_text(encoding='utf-8')
for needed in ['@oai/artifact-tool', '--update-only', 'workbook.inspect', 'Dept04', 'large-excel-01-v2-preview.png']:
    if needed not in scale_workbooks: raise SystemExit(f'scale workbook fixture coverage missing: {needed}')
scale_report=json.loads((root/'docs/benchmarks/scale-benchmark-windows-20260807.json').read_text(encoding='utf-8'))
if scale_report.get('schemaVersion') != 2 or not scale_report.get('acceptance', {}).get('passed'):
    raise SystemExit('large mixed-source benchmark acceptance report is missing or failed')
if scale_report.get('workload', {}).get('updatedSourceCount') != 3:
    raise SystemExit('large benchmark must detect exactly one updated PDF, Word, and Excel source')
ci_selfcheck=(root/'app/tools/ci-selfcheck.ps1').read_text(encoding='utf-8')
for needed in ['Assert-PowerShellSyntax', 'Assert-VersionDocumented', 'Diff regression',
               'Final composition regression', 'Operational readiness regression',
               'History logic regression', 'ZIP release smoke test', 'Assert-PackageContents']:
    if needed not in ci_selfcheck: raise SystemExit(f'CI acceptance coverage missing: {needed}')
# 書かれているのに一度も呼ばれていない回帰テストを作らない。存在必須リストに載せた
# PowerShell セルフチェックは、実行経路のどこかから必ず呼ぶ。
# このファイル自身の必須リストにも名前が並ぶので、そこは数えない。実際の呼び出し
# (ci-selfcheck.ps1 の起動と run_powershell_selfcheck) だけを実行経路とみなす。
_runs = ci_selfcheck + '\n'.join(re.findall(r"run_powershell_selfcheck\('([^']+)'",
                                            (root/'app/tools/selfcheck.py').read_text(encoding='utf-8')))
for script in sorted(x for x in required if x.startswith('app/tools/') and x.endswith('-selfcheck.ps1')):
    if Path(script).name not in _runs:
        raise SystemExit(f'this regression suite is never executed by anything: {script}')
for needed in ["Scope -eq 'Fast'", '--static-only', 'were not run']:
    if needed not in ci_selfcheck: raise SystemExit(f'CI fast-gate wiring missing: {needed}')
# 速い門は同梱JREを要らないことが値打ちなので、重い検査が紛れ込んでいないか見る。
_fast = ci_selfcheck.split("if ($Scope -eq 'Fast') {", 1)[1].split(chr(10)+'    }', 1)[0]
if '--static-only' not in _fast:
    raise SystemExit('the fast gate must run selfcheck.py with --static-only')
# 利用者データを不可逆に壊しうる種類は、外部依存ゼロで確かめられる限り毎回見る。
if 'schema-v3-selfcheck.ps1' not in _fast:
    raise SystemExit('the fast gate must keep the schema migration regression')
for forbidden in ['verify-thirdparty.ps1', 'Invoke-CheckedInParallel', 'final-composition-selfcheck.py',
                  'operational-readiness-selfcheck.ps1', 'pdf-diff-corpus-selfcheck.ps1', 'package-release.ps1']:
    if forbidden in _fast: raise SystemExit(f'the fast gate must not depend on bundled Java or packaging: {forbidden}')

ci_workflow=(root/'.github/workflows/thirdparty-check.yml').read_text(encoding='utf-8')
for needed in ['pull_request:', 'branches:', '- main', 'install-thirdparty.ps1 -Force',
               'ci-requirements.txt', 'build.ps1', 'ci-selfcheck.ps1',
               'fast-gate:', 'ci-selfcheck.ps1 -Scope Fast', 'full-suite:',
               "github.event_name == 'workflow_dispatch'"]:
    if needed not in ci_workflow: raise SystemExit(f'GitHub CI workflow coverage missing: {needed}')
# 重いスイートが手動だけになると、誰も起動しない限り一生走らない。定期実行を必須にする。
# Scheduled runs are disabled by repository policy. Validate dispatch when present.
if 'schedule:' in ci_workflow and (
    'cron:' not in ci_workflow or "github.event_name == 'schedule'" not in ci_workflow
):
    raise SystemExit('the configured schedule must reach the full-suite job')
# 変更ごとの門に依存導入が戻ると、狙いだった所要が元に戻る。
_fast_job = ci_workflow.split('fast-gate:', 1)[1].split(chr(10)+'  full-suite:', 1)[0]
for forbidden in ['install-thirdparty.ps1', 'build.ps1']:
    if forbidden in _fast_job: raise SystemExit(f'the fast-gate job must not install bundled dependencies: {forbidden}')

release_workflow=(root/'.github/workflows/release.yml').read_text(encoding='utf-8')
for needed in ['workflow_dispatch:', 'package-release.ps1', '-SharedFolderOnly', 'actions/upload-artifact@v6']:
    if needed not in release_workflow: raise SystemExit(f'GitHub release workflow coverage missing: {needed}')
# 変更ごとの検査を薄くした分、梱包前は受け入れスイート全部を通す必要がある。
if '-Scope Fast' in release_workflow or '--static-only' in release_workflow:
    raise SystemExit('the release workflow must run the complete acceptance suite, not the fast gate')
if 'ci-selfcheck.ps1' not in release_workflow:
    raise SystemExit('the release workflow must revalidate before packaging')
# 配布物スモークは変更ごとには走らなくなったので、梱包前に飛ばしてはいけない。
if '-SkipPackageSmoke' in release_workflow:
    raise SystemExit('the release workflow must not skip the package smoke tests')
for ps1 in ['app/server.ps1','app/launch.ps1','app/lib/pdfbox/build.ps1','app/tools/install-thirdparty.ps1','app/tools/verify-thirdparty.ps1','app/tools/select-folder.ps1','app/tools/package-release.ps1','app/tools/diff-image-pages.ps1','app/tools/diff-image-batch.ps1']:
    if not (root/ps1).read_bytes().startswith(b'\xef\xbb\xbf'): raise SystemExit(f'PowerShell must be UTF-8 BOM: {ps1}')
# -Path（位置引数）はワイルドカードとして解釈されるため、「[最終]」のような角括弧を含む
# 一式名・出力ファイル名・アプリの置き場所で、ファイルがあるのに無いと判定する（M-8）。
for _ps1 in sorted((root/'app').rglob('*.ps1')):
    for _lineno, _line in enumerate(_ps1.read_text(encoding='utf-8-sig').splitlines(), 1):
        if re.search(r'\b(Test-Path|Get-Item|Remove-Item)\s+[$(]', _line):
            raise SystemExit(f'use -LiteralPath for file paths: {_ps1.relative_to(root).as_posix()}:{_lineno}')
# Windows PowerShell 5.1 は BOM の無い .ps1 を ANSI として読む。日本語の文字列を
# 照合する検査スクリプトでは、照合する側だけが化けて検査が必ず失敗する（または空振りする）。
# 一覧に無いものも含め、ASCII 以外の文字を含む .ps1 はすべて BOM 付きにする。
# tests/ の .ps1 も CI の門で powershell.exe -File により実行されるため対象にする。
for _ps1 in sorted([*(root/'app').rglob('*.ps1'), *(root/'tests').rglob('*.ps1')]):
    _raw = _ps1.read_bytes()
    if not _raw.startswith(b'\xef\xbb\xbf') and any(byte > 0x7f for byte in _raw):
        raise SystemExit(f'PowerShell with non-ASCII text must be UTF-8 BOM: {_ps1.relative_to(root).as_posix()}')
# 関数が return @(...) しても、出力はパイプラインで展開され、1件なら配列でなくなる。
# Windows PowerShell 5.1 では単独の PSCustomObject に .Count が無く（$null になる。6.1 で追加）、
# pwsh 7 では通る件数の比較が Windows だけで外れる。コマンドの結果に .Count・[n] を
# 使うときは @() で包む。意図して単独のオブジェクトを数えるときは行末に # ps51-count-ok を付ける。
# 1件のオブジェクト（コレクション自体・ファイル情報など）を返すものは対象外。
# Get-DataProperty は保存値（主に辞書）をそのまま返す。配列の値は呼び出し側が Get-Array で包む。
_ps_command = r'(?!(?:New-Object|Get-Item|Get-Date|Join-Path|Split-Path|ConvertFrom-Json|Get-DataProperty)\b)[A-Z][A-Za-z]*-[A-Z][A-Za-z0-9]*'
for _ps1 in sorted([*(root/'app').rglob('*.ps1'), *(root/'tests').rglob('*.ps1')]):
    _lines = _ps1.read_text(encoding='utf-8-sig').splitlines()
    for _lineno, _line in enumerate(_lines, 1):
        if '# ps51-count-ok' in _line: continue
        _where = f'{_ps1.relative_to(root).as_posix()}:{_lineno}'
        if re.search(r'(?<![@$\w])\(\s*' + _ps_command + r'\b[^()\r\n]*(?:\([^()\r\n]*\)[^()\r\n]*)*\)(?:\.Count\b|\[\d+\])', _line):
            raise SystemExit(f'wrap command output in @() before .Count/[n] (Windows PowerShell 5.1): {_where}')
        _assigned = re.match(r'\s*(\$\w+)\s*=\s*' + _ps_command + r'\b', _line)
        if not _assigned: continue
        _var = re.escape(_assigned.group(1))
        for _next in _lines[_lineno:_lineno + 10]:
            if re.match(r'\s*' + _var + r'\s*=', _next) or '# ps51-count-ok' in _next: break
            if re.search(_var + r'(?:\.Count\b|\[\d+\])', _next):
                raise SystemExit(f'wrap command output in @() before .Count/[n] (Windows PowerShell 5.1): {_where}')

launcher_cmd=(root/'資料をPDFにまとめる.cmd').read_text(encoding='utf-8-sig')
for needed in ['app\\launch.ps1', 'start "" /b', 'powershell.exe']:
    if needed not in launcher_cmd:
        raise SystemExit(f'CMD launcher regression: {needed}')
if '-Mode ' in launcher_cmd:
    raise SystemExit('the user-facing launcher must not expose a language mode')
shared_folder_cmd=(root/'共有フォルダー用フォルダー作成.cmd').read_text(encoding='utf-8-sig')
for needed in ['app\\tools\\package-release.ps1', '-SharedFolderOnly', 'pause']:
    if needed not in shared_folder_cmd:
        raise SystemExit(f'shared-folder CMD regression: {needed}')

server=(root/'app/server.ps1').read_text(encoding='utf-8-sig')
# 出力したPDFの照合（M-2）は、隠し属性の付いたPDFも見つけなければならない。
# Get-Item は -Force が無いと隠しファイルを返さず、Windows で「出力したPDFが見つかりません」になる。
_integrity_at=server.find('function Get-OutputPdfIntegrity(')
_integrity=server[_integrity_at:server.find('function Get-FinalBuildReadiness', _integrity_at)]
if _integrity_at < 0 or _integrity.count('Get-Item -LiteralPath $Path -Force') != 2:
    raise SystemExit('output PDF integrity checks must use Get-Item -Force so hidden PDFs are found')


for needle in [
    '[Security.Cryptography.RandomNumberGenerator]::Create()',
    'function Test-FixedTimeTokenEquals',
    '[Security.Cryptography.SHA256]::Create()',
    '$difference = $difference -bor ($candidateHash[$i] -bxor $expectedHash[$i])'
]:
    if needle not in server: raise SystemExit(f'token hardening missing: {needle}')
if 'Get-Random -Minimum 0 -Maximum 256' in server:
    raise SystemExit('server token fallback must use a cryptographic RNG')
test_token_block=server.split('function Test-Token($Request)',1)[1].split('\nfunction ',1)[0]
if '-eq $Script:Token' in test_token_block:
    raise SystemExit('token comparison must use fixed-time byte comparison')
diff_skeleton_block=server.split('function New-DiffDetailSkeleton',1)[1].split('function Get-DiffDetail',1)[0]
if 'if ([bool]$Context.available)' not in diff_skeleton_block:
    raise SystemExit('unavailable diff detail must not resolve empty history ids')
compare_block=server.split('function Compare-SnapshotVisual',1)[1].split('function Invoke-PostRenderAnalysis',1)[0]
if 'previousSnapshotId' in '\n'.join(
        line for line in compare_block.splitlines() if not line.strip().startswith('#')):
    raise SystemExit('automatic comparison must not fall back to an arbitrarily old previous snapshot')
if '$baseSnap -eq $CurrentSnapshotId' not in compare_block:
    raise SystemExit('current version must become the baseline without self-comparison')
for needle in ['$comparisonKey = (Get-Sha256Text', '"cmp-{0}.json"']:
    if needle not in compare_block: raise SystemExit(f'comparison path shortening missing: {needle}')
post_analysis_block=server.split('function Invoke-PostRenderAnalysis',1)[1].split('function Get-LatestComparison',1)[0]
if "'comparison-analysis.json'" not in post_analysis_block:
    raise SystemExit('post-render comparison analysis must remain auditable')
stored_comparison_block=server.split('function Get-StoredComparison',1)[1].split('\nfunction ',1)[0]
for field in ['scope','baselineSnapshotId','baselineVersionId','currentSnapshotId','currentVersionId']:
    if f"Get-DataProperty $candidate '{field}'" not in stored_comparison_block:
        raise SystemExit(f'stored comparison identity must include {field}')
latest_comparison_block=server.split('function Get-LatestComparison([string]',1)[1].split('\nfunction ',1)[0]
if "'automatic'" not in latest_comparison_block or "'scope'" not in latest_comparison_block:
    raise SystemExit('historical comparisons must not replace the automatic latest comparison')
for needed in ["currentSnapshotId", "currentVersionId", "$candidateSnapshot -ne $snap", "$candidateVersion -ne $ver"]:
    if needed not in latest_comparison_block:
        raise SystemExit(f'latest automatic comparison identity check missing: {needed}')

# Historical comparison GET paths are read-only; persistence is explicit and verified.
_history_calc=server.split('function New-HistoricalSnapshotComparison',1)[1].split('\nfunction ',1)[0]
for forbidden in ['Write-JsonFile','Write-HistoryEvent']:
    if forbidden in _history_calc: raise SystemExit(f'historical comparison calculation must be pure: {forbidden}')
_history_save=server.split('function Save-HistoricalSnapshotComparison',1)[1].split('\nfunction ',1)[0]
for needed in ['Read-JsonFile $path', "'scope'", "'baselineVersionId'", "'currentVersionId'", "'compare.history.created'"]:
    if needed not in _history_save: raise SystemExit(f'historical comparison save verification missing: {needed}')
if _history_save.index('Read-JsonFile $path') > _history_save.index("'compare.history.created'"):
    raise SystemExit('history event must be written only after comparison save verification')
_auto_compare=server.split('function Compare-SnapshotVisual',1)[1].split('\nfunction ',1)[0]
for needed in ['Get-HistoryRenderVersionAvailability', 'Render-SnapshotForComparison', 'Read-JsonFile $comparisonPath', "'currentVersionId'", "'compare.completed'"]:
    if needed not in _auto_compare: raise SystemExit(f'automatic comparison integrity missing: {needed}')
if _auto_compare.index('Read-JsonFile $comparisonPath') > _auto_compare.index("'compare.completed'"):
    raise SystemExit('automatic comparison event must follow save verification')
if 'Set-LatestComparisonAssets' not in _auto_compare or _auto_compare.index('Set-LatestComparisonAssets') > _auto_compare.index("'compare.completed'"):
    raise SystemExit('automatic comparison assets must be pinned before publishing the completion event')
if 'Remove-Item -LiteralPath $comparisonPath' not in _auto_compare:
    raise SystemExit('unprotected automatic comparison metadata must be discarded')
_latest_assets=server.split('function Set-LatestComparisonAssets',1)[1].split('\nfunction ',1)[0]
for needed in ['latest-comparison-baseline','latest-comparison-current','New-SnapshotPin','New-ContentPdfPin','Get-HistoryRenderVersionAvailability','Read-JsonFile $pointerPath']:
    if needed not in _latest_assets: raise SystemExit(f'latest automatic comparison asset protection missing: {needed}')

# Hashes and content PDFs must come from the exact same render version.
_resolve_diff=server.split('function Resolve-DiffContentPdfPath',1)[1].split('\nfunction ',1)[0]
if 'Resolve-ContentPdfSheetPathExact' not in _resolve_diff:
    raise SystemExit('diff content PDF lookup must use exact render-version resolution')
for forbidden in ['contentPdfRetained','candidateVersion','foreach ($ver in $versions)']:
    if forbidden in _resolve_diff: raise SystemExit(f'diff content PDF lookup must not fall back: {forbidden}')
_pdf_index=server.split('function Get-ContentPdfSheetIndex',1)[1].split('\nfunction ',1)[0]
if '[void]$Script:ContentPdfSheetIndexCache.Remove($oldestKey)' not in _pdf_index:
    raise SystemExit('PDF index cache eviction must not leak a Boolean into the function pipeline')
_availability=server.split('function Get-HistoryRenderVersionAvailability',1)[1].split('\nfunction ',1)[0]
for needed in ['visualHashAvailable','contentPdfAvailable','missingSheets','Get-ContentPdfSheetIndex','Resolve-ContentPdfSheetPathFromIndex']:
    if needed not in _availability: raise SystemExit(f'history visual-compare readiness missing: {needed}')

# Pair generation is cross-PC serialized and both inputs are leased until finally cleanup.
for fn in ['function Get-DiffLaunchLockPath','function Get-DiffGenerationLockPath','function New-DiffJobLeases','function Refresh-DiffJobLeases','function Remove-DiffJobLeases','function Get-ContentPdfMaintenanceLockPath']:
    if fn not in server: raise SystemExit('missing diff concurrency protection: '+fn)
_start_diff=server.split('function Start-DiffDetailJob',1)[1].split('\nfunction ',1)[0]
for needed in ['Get-DiffLaunchLockPath','New-DiffJobLeases','generationLockPath','Save-HistoricalSnapshotComparison']:
    if needed not in _start_diff: raise SystemExit(f'diff launch protection missing: {needed}')
_worker_wrap=server.split('function Invoke-DiffDetailJobFromFile',1)[1].split('\nfunction ',1)[0]
if 'finally {' not in _worker_wrap or 'Remove-DiffJobLeases $job' not in _worker_wrap:
    raise SystemExit('diff worker must release leases on every exit path')
_baseline=server.split('function Set-ComparisonBaseline',1)[1].split('\n# ---- 比較専用レンダリング',1)[0]
for needed in ['New-ContentPdfPin','Remove-ContentPdfPin','Get-HistoryRenderVersionAvailability','Get-ContentPdfMaintenanceLockPath']:
    if needed not in _baseline: raise SystemExit(f'automatic comparison baseline protection missing: {needed}')

# Comparison metadata is returned immediately; the browser renders and analyzes only the visible page.
_skeleton=server.split('function New-DiffDetailSkeleton',1)[1].split('\nfunction Get-DiffDetail',1)[0]
for needed in ["status = 'ready'", 'unchangedPageNumbers', '表示したページをブラウザで比較します。']:
    if needed not in _skeleton: raise SystemExit(f'browser comparison skeleton missing: {needed}')
_get_detail=server.split('function Get-DiffDetail(',1)[1].split('\nfunction ',1)[0]
if '$detail = New-DiffDetailSkeleton $Language $context' not in _get_detail or "'performance'" not in _get_detail:
    raise SystemExit('diff detail must return metadata without starting or reading a comparison-image job')
for forbidden in ['diff-detail.json', 'diff-job.json', 'Read-RenderJobStatus']:
    if forbidden in _get_detail: raise SystemExit(f'diff detail still depends on server-generated comparison assets: {forbidden}')
_appjs_early=(root/'app/web/app.js').read_text(encoding='utf-8-sig')
_diff_worker=(root/'app/web/diff-worker.js').read_text(encoding='utf-8-sig')
for needed in ['ensureDiffPdfJs', 'fetchDiffPdfDocument', 'renderDiffPdfPage', 'buildDiffBrowserPage', 'diffBrowserPageCache', "new Worker(new URL('diff-worker.js?v=20260808_v23'"]:
    if needed not in _appjs_early: raise SystemExit(f'browser PDF comparison missing: {needed}')
for needed in ['buildRowDescriptors', 'alignRows', 'mappedRowY', 'ROW_ALIGNMENT_BAND',
               'choosePixelRowMapping', 'pixel-scale-and-row-shift', 'clearlyImproves',
               'choosePixelColumnMapping', 'mappedColumnX', 'refinePixelColumnMapping',
               'scaleX', 'scaleY', 'maxLocalShiftJump', 'tolerantPixelDifference',
               'mergeNearbyComponents', 'gapX=2', 'self.onmessage']:
    if needed not in _diff_worker: raise SystemExit(f'human-aligned browser diff worker missing: {needed}')
if 'for(let dy=-4;dy<=4;dy++)' in _diff_worker:
    raise SystemExit('browser diff worker still uses fixed +/-4px-only alignment')
for needed in ['alignmentAdjusted:!!analysis?.alignmentAdjusted', 'changedRatio:Number(analysis?.changedRatio||0)']:
    if needed not in _appjs_early:
        raise SystemExit(f'human-aligned browser diff UI missing: {needed}')
for forbidden in ['prepareDiffDetail(', "api('/api/history/diff/prepare'", '/api/history/diff-page']:
    if forbidden in _appjs_early: raise SystemExit(f'browser still starts server comparison-image generation: {forbidden}')
for needle in ['function New-HistoricalSnapshotComparison',
               "scope = 'history'",
               'function Get-PreferredHistoryRenderVersion',
               'fromSnapshotId',
               'toSnapshotId']:
    if needle not in server: raise SystemExit(f'historical visual comparison missing: {needle}')
for needle in ['[string]$Context.scope', "Join-Path 'comparisons' (\"d{0}\"", "return ('s-' + $hash.Substring(7, 10))", "Join-Path 'p'"]:
    if needle not in server: raise SystemExit(f'diff cache path shortening missing: {needle}')
if "Join-Path 'diff-pages'" in server:
    raise SystemExit('long diff-pages cache path remains')
write_json_block=server.split('function Write-JsonFile',1)[1].split('function Read-TextFileTailSafe',1)[0]
try_pos=write_json_block.find('try {')
tmp_write_pos=write_json_block.find('Write-Utf8NoBomFile $tmp $json')
if try_pos < 0 or tmp_write_pos < try_pos:
    raise SystemExit('atomic JSON temp write must be inside fallback try block')
for route in ['/api/state','/api/v2/state','/api/diagnostics/run','/api/v2/pack-templates','/api/v2/packs','/api/v2/sources/','/api/paths','/api/workbooks/register-batch','/api/workbooks/render/start','/api/jobs/status','/api/jobs/cancel','/api/pages/reorder','/api/pages/sort-by-numeric-sheet','/api/pages/sort-by-sheet','/api/final/readiness','/api/final/build','/api/final/publish','/api/final/file','/api/scan-updates','/api/history/diff-detail','/api/history/diff/prepare','/api/history/diff-page']:
    if route not in server: raise SystemExit(f'route not found: {route}')
for needed in ['/api/history/diff-review','function Get-DiffReviewStatePath','function Get-DiffReviewStateForContext','function Set-DiffReviewState',
               'confirmedSheetKeys','id="diff-unreviewed-only"','id="diff-confirm-sheet"','function toggleDiffSheetReviewed']:
    review_sources = server + (root/'app/web/index.html').read_text(encoding='utf-8') + (root/'app/web/app.js').read_text(encoding='utf-8-sig')
    if needed not in review_sources: raise SystemExit(f'diff review workflow missing: {needed}')
# 記録の保存はサーバー側の review API のままだが、画面は「自分用の確認記録」に
# 作り替えた。ローカル1利用者のデータに $env:USERNAME を承認者として書くだけで、
# 提出・承認・差し戻しは相手が存在しない。UIは確認済み/取り消しの2操作だけを出す。
for needed in ["^/api/v2/packs/([^/]+)/review$", 'function Get-PackReviewSnapshot', 'function Invoke-PackReviewAction',
               'submittedFingerprints', "'review-stale'", 'id="pack-review-approve"',
               'id="pack-review-reopen"', 'id="pack-review-events"', 'function performPackReviewAction',
               '確認済みにする', 'この記録はこのPCのあなたの環境にだけ残り']:
    review_sources = server + (root/'app/web/index.html').read_text(encoding='utf-8') + (root/'app/web/app.js').read_text(encoding='utf-8-sig')
    if needed not in review_sources: raise SystemExit(f'personal confirmation record UI missing: {needed}')
for needle in ['function New-DocumentPack', 'function Copy-DocumentPack', 'function Set-DocumentPackArchived',
               'function Remove-DocumentPack', "^/api/v2/packs/([^/]+)/duplicate$", "^/api/v2/packs/([^/]+)/archive$",
               "^/api/v2/packs/([^/]+)/restore$", "^/api/v2/packs/([^/]+)$"]:
    if needle not in server: raise SystemExit(f'pack lifecycle API missing: {needle}')
_remove_pack = server.split('function Remove-DocumentPack', 1)[1].split('\nfunction ', 1)[0]
for needed in ['if (-not (Test-PackArchived $pack))', "sourceFilesDeleted=$false",
               "Set-NoteProperty $structure 'packs'", "Set-NoteProperty $structure 'workbooks'",
               "Set-NoteProperty $structure 'pages'", "Set-NoteProperty $structure 'outputs'"]:
    if needed not in _remove_pack:
        raise SystemExit(f'archived pack deletion safety contract missing: {needed}')
for needle in [
    'Update-StructureLocked','Read-StructureUnlocked','Write-StructureUnlocked','Initialize-Or-MigrateStructure','structure.json.v1.bak',
    'Get-VolumeStateKey','builtFingerprint','Get-FinalBuildInputSnapshot','contentPdfLastWriteUtcTicks','contentPdfSize',
    # 旧V4.1経路(Build-FinalPdfLegacy)を消したので、現行のトランザクション経路の形で固定する。
    'exports\\manifest_{0}_{1}.json','~building_{0}_{1}.pdf','Require-WorkbookCategory','System.ArgumentException',
    'Mark-VolumeNeedsRebuild','staleReasons','Sort-PagesByNumericSheet','Sort-NumericPagesWithinAnchors','Insert-PageInSheetOrder','Renumber-VolumeOrder',
    'CenterHorizontally = $true','LeftMargin = Convert-CmToPt 1.2','RightMargin = Convert-CmToPt 1.2','punchShiftPt=(Convert-CmToPt 0.2)',
    'lib\\java\\bin\\java.exe','Apply-DefaultNumberingPerVolume','first-page-none','ExcelPrintProfileVersion',
    'ConvertTo-NormalizedPageRange','Resolve-OutputFileNamePattern','physicalPages=$snap.physicalPages','schemaVersion=3'
]:
    if needle not in server: raise SystemExit(f'server feature not found: {needle}')
if len(re.findall(r'(?<!function )Save-Structure\s',server)):
    raise SystemExit('direct Save-Structure use is forbidden')

# OpenXML workbooks must receive the standard print profile before Excel opens them,
# avoiding the slow PageSetup COM round-trip on every numeric worksheet.
if 'function Remove-XlsxHeaderFooterXml' in server:
    raise SystemExit('header/footer-only package preparation must be replaced by full print preparation')
_print_package=server.split('function Prepare-XlsxPrintPackage',1)[1].split('\nfunction Clear-ExcelPageSetupHeadersAndFooters',1)[0]
for needed in ["pageSetUpPr 'fitToPage' '1'", "printOptions 'horizontalCentered' '1'",
               "pageMargins 'left' '0.47244094'", "pageMargins 'top' '0.31496063'",
               "pageSetup 'fitToWidth' '1'", "pageSetup 'fitToHeight' '1'",
               'printSettingsPrepared=($sheetsPrepared -gt 0)']:
    if needed not in _print_package:
        raise SystemExit(f'OpenXML print preparation missing: {needed}')
_render_workbook=server.split('function Render-Workbook(',1)[1].split('\nfunction ',1)[0]
for needed in ['Prepare-XlsxPrintPackage $tmpPath', '$packagePrintSettingsPrepared',
               'if (-not $packagePrintSettingsPrepared)', 'timingsMs = $timingsMs',
               '$timingsMs.excelOpen', '$timingsMs.excelExportAndSplit']:
    if needed not in _render_workbook:
        raise SystemExit(f'PDF render optimization/measurement missing: {needed}')
# First-run setup initializes the selected dataDir before local config is committed.
for signature in [
    "function Get-WorkspacePath([string]$Language, [string]$DataDir = '')",
    "function Read-StructureUnlocked([string]$Language, [string]$DataDir = '')",
    "function Write-StructureUnlocked([string]$Language, $Structure, [string]$DataDir = '')",
    "function Initialize-Or-MigrateStructure([string]$Language, [string]$DataDir = '')",
    "Initialize-Or-MigrateStructure $lang ([string]$Paths.dataDir)"
]:
    if signature not in server: raise SystemExit(f'first-run workspace initialization regression: {signature}')
# Migration must be isolated from read-only Get-Structure.
get_block=server.split('function Get-Structure',1)[1].split('function Update-StructureLocked',1)[0]
if 'Write-StructureUnlocked' in get_block or re.search(r'(?m)^\s*Initialize-Or-MigrateStructure\b', get_block): raise SystemExit('Get-Structure must stay read-only')
for needed in ['$Script:StructureReadCache', 'LastWriteTimeUtc.Ticks', '$file.Length']:
    if needed not in get_block: raise SystemExit(f'Get-Structure cold-read cache missing: {needed}')
# last-good に切り替えて読んだ1つ前の版を、今のファイルの版としてキャッシュしない。
if 'if ($Script:StructureReadUsedLastGood) { return $structure }' not in get_block.split('$Script:StructureReadCache[$cacheKey] =',1)[0]:
    raise SystemExit('Get-Structure must not cache a structure recovered from structure.json.last-good')
if '$Script:StructureReadUsedLastGood = $true' not in server.split('function Read-StructureUnlocked',1)[1].split('\nfunction ',1)[0]:
    raise SystemExit('Read-StructureUnlocked must report when it fell back to structure.json.last-good')
_update_structure = server.split('function Update-StructureLocked',1)[1].split('\nfunction ',1)[0]
if '$Script:StructureReadCache.Clear()' not in _update_structure:
    raise SystemExit('structure writes must invalidate the read cache')
# Fingerprint must represent rendered inputs, not the source Excel hash.
fp_block=server.split('function Get-FinalBuildInputSnapshot',1)[1].split('function Get-FinalBuildFingerprint',1)[0]
if 'currentExcelHash' in fp_block: raise SystemExit('currentExcelHash must not be in final build fingerprint')
for needle in ['contentPdfSize','contentPdfLastWriteUtcTicks','lastRenderedVersionId']:
    if needle not in fp_block: raise SystemExit(f'fingerprint input missing: {needle}')
# Legacy category endpoints must fail closed; the shared snapshot resolves either a
# validated built-in category or an existing document pack.
for fn in ['Build-FinalPdf','Serve-FinalPdfByVolume']:
    block=server.split(f'function {fn}',1)[1].split('\nfunction ',1)[0]
    if 'Require-WorkbookCategory' not in block: raise SystemExit(f'category not required: {fn}')
snapshot_block=server.split('function Get-FinalBuildInputSnapshot',1)[1].split('\nfunction ',1)[0]
if 'Resolve-DocumentPackScope' not in snapshot_block:
    raise SystemExit('final build snapshot must require an existing document pack')
# Long-running Excel/Java work must be outside the structure transaction body.
# 旧V4.1経路を消したので、実際に使われる Build-DocumentPackPdf を見る。以前はここが
# 到達しない Build-FinalPdfLegacy に当たっており、現行経路を検査していなかった。
build=server.split('function Build-DocumentPackPdf',1)[1].split('function Get-StatePayload',1)[0]
java_pos=build.find('ReportPdfComposer'); commit_pos=build.find('$commit = Update-StructureLocked')
if java_pos < 0 or commit_pos < java_pos: raise SystemExit('final composer/commit order is invalid')

appjs=(root/'app/web/app.js').read_text(encoding='utf-8-sig')
for needle in ['renderGlobalHeader','renderStepBar','renderNavBadges','aggregateFinalState','volumeReadiness','isEditing','lastPageBoardRenderSignature','sortPagesBySheet','sortPagesByNumericSheet','/api/pages/sort-by-numeric-sheet','category:activePreset','openFinalVolume(volume, category=activePreset)','notice-actions','insertedAtEndCount','modalReturnFocus','render-all-btn','openDiffDetail','moveDiffRegion','syncDiffScroll','fetchDiffPdfDocument','buildDiffBrowserPage','rememberPageLayoutUndo','preparePageThumbnails','page-filter-empty','pageMatchesSearch','applyPageThumbnailSize','savePageFromThumbnail','restorePageSettings','data-thumb-editor','data-thumb-page-range','savePackSettings','pack-output-pattern']:
    if needle not in appjs: raise SystemExit(f'ui feature not found: {needle}')
for needle in ['function renderPackSwitcher', 'function openPackEditor', 'function submitPackEditor', 'function duplicatePack', 'function archivePack', 'function restorePack', 'function deletePack', 'includeArchived=true', 'ReportBinderPackId']:
    if needle not in appjs: raise SystemExit(f'pack management UI behavior missing: {needle}')
for needed in ['data-pack-action="delete"', "method:'DELETE'", '提出フォルダーへ出力済みのPDFは削除しません']:
    if needed not in appjs:
        raise SystemExit(f'archived pack deletion UI missing: {needed}')
if 'function reviewChip' in appjs or '${reviewChip(' in appjs:
    raise SystemExit('the unclear personal 未確認 chip must not appear on Home')
if 'function pageChangeBadge' not in appjs:
    raise SystemExit('detail view must retain change state for the changed-only workflow')
_page_row_html = appjs.split('function pageRowHtml', 1)[1].split('\nfunction pageThumbnailHtml', 1)[0]
_page_thumbnail_html = appjs.split('function pageThumbnailHtml', 1)[1].split('\nfunction pageThumbnailCacheKey', 1)[0]
if 'pageChangeBadge(p)' not in _page_row_html:
    raise SystemExit('detail view must show the comparison state')
if 'pageChangeBadge(' in _page_thumbnail_html:
    raise SystemExit('thumbnail cards must not show the redundant 変更あり tag')
if '変換PDFの更新が必要' not in appjs:
    raise SystemExit('Home must describe render freshness as an actionable PDF update')
_pack_dashboard = server.split('function Get-PackProgressDashboard', 1)[1].split('\nfunction ', 1)[0]
if 'Test-WorkbookRenderIsCurrent' not in _pack_dashboard:
    raise SystemExit('Home render status must use the canonical workbook freshness check')
for dead in ["bind('refresh-btn'","bind('load-files-btn'","bind('save-paths-btn'","bind('render-updated-btn'","bind('render-selected-pages-btn'","$('category-heading')","$('category-caption')"]:
    if dead in appjs: raise SystemExit(f'dead ui code remains: {dead}')
if "body:{volumes:collectBoardVolumes()}" in appjs: raise SystemExit('page reorder must send category')
if 'function handlePageCardSelection' not in appjs or "if(pointerType==='touch')return" not in appjs:
    raise SystemExit('thumbnail cards must use Explorer selection and keep touch scrolling safe')
for needed in ['const interactive=', 'selectedPages.clear();drag.rows.forEach', 'renderPageOverview({volumes:afterVolumes})',
               'moved < 7', 'lostpointercapture', "window.addEventListener('blur'", 'handlePageCardSelection(row,ev)',
               'syncPageRovingTabIndex(card)', 'const visibleSelection=new Set',
               'window.getSelection?.()?.removeAllRanges()']:
    if needed not in appjs:
        raise SystemExit(f'pointer drag state isolation missing: {needed}')
if 'class="page-thumb-check"' in appjs or 'class="drag-handle page-thumb-drag"' in appjs:
    raise SystemExit('thumbnail selection controls must not remain in the primary card UI')
_schedule_board = appjs.split('function scheduleBoardSave(', 1)[1].split('\n}', 1)[0]
_save_board_state = appjs.split('function saveBoardOrder()', 1)[1].split('\nasync function savePageFromRow', 1)[0]
if 'renderPageOverview({volumes:afterVolumes})' not in _schedule_board or 'pageMutationBusy=false' not in _save_board_state or 'renderPageOverview()' not in _save_board_state:
    raise SystemExit('numeric sort state must be recomputed when queued save busy state changes')

html=(root/'app/web/index.html').read_text(encoding='utf-8')
for needle in ['workspace-top','step-bar','id="pack-menu-button"','id="pack-menu-list"','id="create-pack-btn"','id="pack-editor-modal"','global-final-status','nav-excel-count','sort-by-sheet-btn','build-all-btn','render-all-btn','unregister-selected-btn','id="final-target-grid"','id="bulk-target-buttons"','notice-actions','app-menu-popover','<symbol id="i-home"','<symbol id="i-edit"','id="diff-modal"','id="diff-before-viewport"','id="diff-after-viewport"','id="diff-mode-overlay"','id="page-view-thumbnail-btn"','id="page-layout-undo-btn"','id="page-command-bar"','id="page-search-input"','id="page-thumbnail-size"']:
    if needle not in html: raise SystemExit(f'html feature not found: {needle}')
for dead in ['collapse-hint','pagination-lite','info-dot','menu-col','recent-folder-list','page-output-summary','category-card','workflow-card']:
    if dead in html: raise SystemExit(f'dead ui remains: {dead}')
for symbol in '⌂□▦▤▣△⋮◉⌄↻⌕⊘›':
    if symbol in html: raise SystemExit(f'font symbol remains in html: {symbol}')

css=(root/'app/web/style.css').read_text(encoding='utf-8')
for needed in ['grid-template-columns:repeat(auto-fill,minmax(min(100%,232px),1fr))',
               '.thumbnail-board .page-thumb-card,.detail-board .page-row{-webkit-user-select:none;user-select:none}',
               '[contenteditable="true"]){-webkit-user-select:text;user-select:text}',
               '.thumbnail-board .page-thumb-card{cursor:grab;touch-action:pan-y}',
               '.volume-panel:not(.inbox) .thumbnail-grid{grid-template-columns:repeat(2,minmax(0,1fr))}',
               '.volume-panel.inbox .thumbnail-grid{grid-template-columns:1fr}',
               'main.shell.pages-shell .overview-board.thumbnail-board{display:grid;align-items:start;grid-template-columns:repeat(3,minmax(0,1fr))}']:
    if needed not in appjs + css:
        raise SystemExit(f'20-page lane density or pointer scrolling contract missing: {needed}')
# 「プレビュー」「設定」はサムネイル右の狭い列に置くとカードの外へはみ出す。操作の行は
# カードの全幅に置いて折り返せるようにし、760px以下ではレーンを1列に積む。
for needed in ['.thumbnail-board .page-thumb-card{grid-template-areas:"paper copy" "meta meta" "editor editor"}',
               '.page-thumb-settings-summary{flex:1 1 auto;min-width:0;max-width:100%;flex-wrap:wrap}',
               '@media(max-width:800px){\n  main.shell.pages-shell .overview-board.thumbnail-board{grid-template-columns:minmax(0,1fr)}']:
    if needed not in css:
        raise SystemExit(f'page card actions must stay inside the card: {needed}')
if '@media(max-width:800px) and (min-width:761px)' in css:
    raise SystemExit('lanes below 761px must fold to one column')
if "pages.length>=12?'high-volume':''" in appjs or '.volume-panel.high-volume' in css:
    raise SystemExit('page card geometry must not change at a page-count threshold')
for needle in ['--accent:#1e293b','--step-h:68px','backdrop-filter','box-shadow:none','.badge.attention','background:var(--attention-subtle)','font-weight:600','.modal-card','.drop-placeholder','.notice{position:fixed','.diff-dialog{width:min(1800px,94vw)','.diff-viewers.overlay-mode','@media(max-width:1100px)','.thumbnail-grid','.page-command-bar.has-selection','.page-thumb-editor','.page-thumb-card.editing']:
    if needle not in css: raise SystemExit(f'css feature not found: {needle}')
if 'font-weight:900' in css or 'radial-gradient' in css: raise SystemExit('old visual style remains')

# V4.5 Excel screen width and Explorer-matching timestamp checks.
for needle in ['availableFilesScannedAt','formatDateTimeWithSeconds','formatSubmissionFileModifiedAt','modifiedAtDisplay','setFileSelectionSummary','title="原稿ファイルの最終保存日時：']:
    if needle not in appjs: raise SystemExit(f'v4.5 Excel UI feature not found: {needle}')
if '<th class="numeric-col">シート数</th>' in appjs or '<th class="numeric-col">ページ数</th>' in appjs:
    raise SystemExit('Excel tables must not show sheet/page count columns')
if 'formatDateTimeWithSeconds(f.modifiedAt' in appjs:
    raise SystemExit('submission file modified time must display to the minute')

if 'const byEpoch = formatLocalDateTimeMinuteFromUnixMs(file?.modifiedAtUnixMs)' in appjs:
    raise SystemExit('submission file time must not be converted again in the browser')
if 'id="select-render-needed-btn"' in html or 'selectRenderNeededWorkbooks' in appjs:
    raise SystemExit('needed PDF targets must not require a separate selection action')
for needle in ['`必要な${info.count}件の変換PDFを作成`', "btn.disabled = info.mode === 'none'", 'await renderUpdated($(\'render-selected-btn\'))']:
    if needle not in appjs: raise SystemExit(f'one-click needed PDF rendering missing: {needle}')
if appjs.count("selectedWorkbooks.clear();\n    lastWorkbookRangeAnchor = '';\n    renderAll();") < 1 or "await refresh();selectedWorkbooks.clear();lastWorkbookRangeAnchor='';renderAll();" not in appjs:
    raise SystemExit('workbook selection must reset after update scan and PDF rendering')
for needle in ['unregistered-card','registered-card','workbook-context-bar','render-target-hint']:
    if needle not in html: raise SystemExit(f'v4.3 Excel HTML feature not found: {needle}')
for needle in ['font-family:"Segoe UI","BIZ UDPGothic","BIZ UDPゴシック"','grid-template-columns:minmax(460px,.82fr) minmax(650px,1.18fr)','font-size:16px','.workbook-table{width:100%;min-width:0']:
    if needle not in css: raise SystemExit(f'v4.3 readability CSS feature not found: {needle}')
for needle in ['.workbook-table .pdf-status-col{width:320px}', '.excel-grid{grid-template-columns:minmax(360px,.62fr) minmax(600px,1.38fr)', '.excel-grid>.card+.card{margin-top:0}', '.excel-grid .file-name-cell strong{overflow:visible;text-overflow:clip;white-space:normal;overflow-wrap:anywhere', '.pdf-status-stack{display:grid;gap:5px}', '@media(max-width:1320px){.excel-grid{grid-template-columns:1fr}']:
    if needle not in css: raise SystemExit(f'change column readability CSS missing: {needle}')
for needle in ['<div class="file-meta"', 'formatFileSize(f.size)', 'sourceContentText(w)', 'title="変換PDF作成日時：', '<th class="pdf-status-col">変換PDFの状態</th>', '原稿更新あり', '最新の内容でPDFを更新', '見た目変更 ${affected}', 'class="pdf-comparison-link"', 'data-open-history', 'sourceTypeBadge', 'data-source-owner', 'data-source-required']:
    if needle not in appjs: raise SystemExit(f'file identity UX feature missing: {needle}')
for needle in ['class="source-advanced-settings"', '<summary>原稿の扱いを変更</summary>', '提出用PDFに必須', '更新で増えたページの追加先', '既に並べたページは移動しません', 'data-source-settings-details', 'activePackDefaultTargetLabel()', '一式の既定：']:
    if needle not in appjs: raise SystemExit(f'advanced source settings disclosure missing: {needle}')
if 'ひな形に従う' in appjs:
    raise SystemExit('source settings must explain the default instead of saying template-driven')
if "closest('input,button,a,select,textarea,label,summary,details')" not in appjs:
    raise SystemExit('opening advanced source settings must not toggle workbook selection')
for needle in ['class="pack-switcher"', 'aria-label="今回まとめる一式"', '1. 原稿をそろえる', 'まだ取り込んでいない資料', '取り込んだ原稿']:
    if needle not in html: raise SystemExit(f'generalized document pack UI feature missing: {needle}')
if '<th class="date-col" title="Excelファイルの最終保存日時">更新日時</th>' in appjs or '<th class="date-col" title="最後にページPDFを作成した日時">PDF作成日時</th>' in appjs:
    raise SystemExit('Excel timestamps must be secondary metadata under the file name')
if '<th class="change-col">変更</th>' in appjs or '<th class="status-col">状態</th>' in appjs:
    raise SystemExit('change and state must be merged into one PDF status column')
for needle in ['$f.Refresh()','ReportBinderNative.FileTimes','Get-FileLastWriteSnapshot','modifiedAtDisplay','scannedAt = (New-NowIso)']:
    if needle not in server: raise SystemExit(f'v4.5 file freshness feature not found: {needle}')

# Fixtures document the real v1 shape and order normalization contract.
v1=json.loads((root/'app/tools/fixtures/structure-v1-ja.json').read_text(encoding='utf-8'))
if set(v1['volumes']) != {'ja-main','ja-appendix'}: raise SystemExit('v1 fixture must use language-specific old two-key volumes')
expected={f'ja-{kind}|{cat}' for kind in ('main','appendix') for cat in ('ecm','bod','dmm')}
if len(expected)!=6: raise SystemExit('six-key migration model invalid')
order=json.loads((root/'app/tools/fixtures/structure-mixed-order.json').read_text(encoding='utf-8'))
renumbered=[(i+1)*10 for i,_ in enumerate(sorted(order['orders']))]
if renumbered != order['expected']: raise SystemExit('10-step order fixture invalid')
v2_general=json.loads((root/'app/tools/fixtures/structure-v2-generalized-ja.json').read_text(encoding='utf-8'))
v3_expected=json.loads((root/'app/tools/fixtures/structure-v3-migration-expected.json').read_text(encoding='utf-8'))
if v2_general['schemaVersion'] != 2 or v3_expected['schemaVersion'] != 3:
    raise SystemExit('schema v2-to-v3 fixture versions are invalid')
if set(v3_expected['packIds']) != {'pack_ecm','pack_bod','pack_dmm'}:
    raise SystemExit('schema v3 built-in pack fixture is invalid')
for needed in ['function Sync-StructureV3FromLegacy','function ConvertTo-StructureV3','function ConvertTo-V4StructureCompatibilityView',
               'structure.json.v2.bak',"Set-NoteProperty $Structure 'schemaVersion' 3"]:
    if needed not in server: raise SystemExit(f'schema v3 compatibility feature missing: {needed}')
for needed in ['function Get-SourceAdapterDescriptor','function Test-SourceCandidate','function Get-SourceCandidates','function Inspect-Source',
               'function Register-Source','function Register-SourcesBatch','function Render-Source','function Get-SourceChangeSummary',
               "adapterId = 'excel-com-v1'",'Render-Source $language $id $excel $true']:
    if needed not in server: raise SystemExit(f'source adapter feature missing: {needed}')
powershell = shutil.which('powershell.exe') or shutil.which('powershell')
def run_powershell_selfcheck(script_name, marker, label, timeout=240):
    # stdout=subprocess.PIPE を使わない。subprocess のタイムアウトはプロセスの終了
    # ではなくパイプの EOF を待つ。PowerShell が起動した java は CreateProcess の
    # ハンドル継承でこのパイプの書き込み端を受け取るため、PowerShell が終了しても
    # (あるいは kill されても) java が生きている限り EOF は来ず、Python は待たされ
    # 続ける。さらに subprocess.run は TimeoutExpired を捕まえたあとタイムアウト
    # なしで communicate を再実行するので、例外が報告する秒数は実際の経過時間と
    # 一致しない。ローカル実測では timeout=5 指定の例外が19.4秒後に発生した。
    # 一時ファイルへ落とせばリーダースレッドが不要になり、タイムアウトは素直に
    # 「プロセスが終わらないこと」だけに掛かる。
    # 上限は内側 < 外側にする。server.ps1 の Invoke-NativeCapture が120秒で
    # 外部コマンドを打ち切り NATIVE_TIMEOUT を返すので、ここはその後始末が
    # 終わるのを待つ backstop でよい。逆順(内側300秒/外側90秒)にしていたときは、
    # 製品側のタイムアウトが発火する前にハーネスがツリーごと殺してしまい、
    # 何が固まったのか分からないまま終わっていた。
    script_path = root/'app/tools'/script_name
    started = time.monotonic()
    # 段階トレース。強制終了で標準出力のバッファは失われるため、どこまで進んだかは
    # 1行ごとに開いて閉じる別ファイルへ書かせる。
    trace_path = os.path.join(tempfile.gettempdir(), 'reportbinder-selfcheck-trace-%d.log' % os.getpid())
    try:
        if os.path.exists(trace_path):
            os.remove(trace_path)
    except OSError:
        pass
    child_env = dict(os.environ)
    child_env['REPORTBINDER_SELFCHECK_TRACE'] = trace_path
    with tempfile.TemporaryFile() as sink:
        proc = subprocess.Popen(
            [powershell,'-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass','-File',str(script_path)],
            cwd=root, env=child_env, stdin=subprocess.DEVNULL, stdout=sink, stderr=subprocess.STDOUT
        )
        try:
            returncode = proc.wait(timeout=timeout)
        except subprocess.TimeoutExpired:
            # 生きているプロセスは kill する前に採る。順序を逆にすると、自分で
            # 殺しておいて「残っていない」と報告することになる(実際に一度そうした)。
            survivors = ''
            try:
                survivors = subprocess.run(
                    ['wmic','process','where',"name='java.exe'",'get','processid,commandline'],
                    capture_output=True, text=True, timeout=30).stdout.strip()
            except Exception:
                pass
            if not survivors:
                try:
                    survivors = subprocess.run(['tasklist','/FI','IMAGENAME eq java.exe'],
                                               capture_output=True, text=True, timeout=30).stdout
                except Exception:
                    pass
            # proc.kill() は PowerShell だけを終了させ java を孤児にする。ツリーごと落とす。
            subprocess.run(['taskkill','/F','/T','/PID',str(proc.pid)],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            proc.wait()
            sink.seek(0)
            partial = sink.read().decode('utf-8','replace')
            trace = ''
            try:
                with open(trace_path, encoding='utf-8', errors='replace') as handle:
                    trace = handle.read()
            except OSError:
                trace = '(no trace file)'
            raise SystemExit(
                '{0} timed out after {1}s (actual wall clock {2:.1f}s)\n'
                '--- stage trace (last line is where it stopped) ---\n{3}\n'
                '--- surviving java processes ---\n{4}\n--- output so far ---\n{5}'.format(
                    label, timeout, time.monotonic()-started, trace, survivors, partial))
        sink.seek(0)
        output = sink.read().decode('utf-8','replace')
    if returncode != 0 or marker not in output:
        raise SystemExit('{0} failed (exit {1}, {2:.1f}s):\n{3}'.format(
            label, returncode, time.monotonic()-started, output))
    # 成功時も所要と段階の時刻を出す。断続的に遅くなる箇所を、落ちてからではなく
    # 落ちる前に見つけられるようにするため。
    print('{0}: {1:.1f}s'.format(label, time.monotonic()-started))
    try:
        with open(trace_path, encoding='utf-8', errors='replace') as handle:
            stages = handle.read().strip()
        if stages:
            print('  ' + stages.replace(chr(10), chr(10) + '  '))
    except OSError:
        pass
    return output

if STATIC_ONLY:
    # 飛ばしたことは必ず出す。黙って範囲が狭まると、通った表示が実際より広く見える。
    print('powershell subchecks skipped (--static-only)')
elif powershell:
    run_powershell_selfcheck('schema-v3-selfcheck.ps1', 'schema-v3 selfcheck ok', 'schema v3 PowerShell selfcheck')
    run_powershell_selfcheck('source-adapter-selfcheck.ps1', 'source-adapter selfcheck ok', 'source adapter PowerShell selfcheck')
    run_powershell_selfcheck('operational-readiness-selfcheck.ps1', 'operational readiness selfcheck ok', 'operational readiness PowerShell selfcheck')

logs=[x for x in (root/'app/logs').glob('*') if x.name!='.gitkeep'] if (root/'app/logs').exists() else []
if logs: raise SystemExit('runtime logs must not be distributed')
cache=[x for x in (root/'app/thirdparty-cache').glob('*') if x.is_file()] if (root/'app/thirdparty-cache').exists() else []
if cache: raise SystemExit('download cache must not be distributed')
if (root/'app/lib/pdfbox/classes').exists():
    raise SystemExit('compiled class staging directory must not be distributed')
python_cache=[x for x in root.rglob('*') if x.name == '__pycache__' or x.suffix == '.pyc']
if python_cache:
    raise SystemExit('Python cache must not be distributed: ' + ', '.join(str(x.relative_to(root)) for x in python_cache))

with zipfile.ZipFile(root/'app/lib/pdfbox/ReportPdfComposer.jar') as zf:
    for cls in ['ReportPdfComposer.class','ReportPdfComposer$ContentSpec.class','BatchPdfSplitter.class','BatchPdfSplitter$PdfBox.class']:
        if cls not in set(zf.namelist()): raise SystemExit(f'jar class missing: {cls}')

root_files={x.name for x in root.iterdir() if x.is_file()}
extra=sorted(root_files-{'資料をPDFにまとめる.cmd','共有フォルダー用フォルダー作成.cmd','README.md','THIRD_PARTY_NOTICES.md','CHANGELOG_V4.md','CHANGELOG_V5.md','.gitignore','AGENTS.md','CLAUDE.md'})
if extra: raise SystemExit('unexpected top files: '+', '.join(extra))

# PowerShell automatic variable $PID is read-only and variable names are case-insensitive.
# Assigning to a local variable named $pid therefore breaks PDF rendering at runtime.
if re.search(r'(?im)\$pid\s*=', server):
    raise SystemExit('reserved PowerShell variable $PID is assigned')

# ---- V5 Stage 1: field ownership, hash format, IDs, locks ----

# Render-Workbook must not write currentExcel* (Scan-Updates owns those fields).
_rw = server.index('function Render-Workbook(')
_rw_end = server.find('function Set-WorkbookRenderError', _rw)
_rw_body = server[_rw:_rw_end if _rw_end > 0 else len(server)]
if re.search(r"Set-NoteProperty \$wb 'currentExcel", _rw_body):
    raise SystemExit('Render-Workbook must not write currentExcel* (Scan-Updates owns them)')
if re.search(r"foreach\(\$name in @\('currentExcelModifiedAt'", server):
    raise SystemExit('render commit must not copy currentExcel* into the locked structure')

# Failure status must be decided against the attempted version, on every catch path.
if 'AttemptedHash' not in server:
    raise SystemExit('Set-WorkbookRenderError must accept the attempted version')
_calls = re.findall(r'Set-WorkbookRenderError \$\w+ \$id \$msg \$errorDetail(.*)', server)
if len(_calls) != 3:
    raise SystemExit(f'expected 3 Set-WorkbookRenderError call sites, found {len(_calls)}')
for tail in _calls:
    if 'att.hash' not in tail:
        raise SystemExit('every Set-WorkbookRenderError call must pass the attempted version')

# File hashes and string fingerprints use different formats and must not be compared directly.
if 'function Normalize-FileHash' not in server:
    raise SystemExit('Normalize-FileHash is required (New-Sha256 is uppercase without prefix)')

# IDs must not be second-granular.
if re.search(r"\$versionId\s*=\s*'v'\s*\+\s*\(Get-Date\)", server):
    raise SystemExit('versionId must be millisecond+GUID8, not second-granular')
for fn in ['function New-RbId', 'function New-RbVersionId']:
    if fn not in server: raise SystemExit('missing: ' + fn)

# Excel COM is limited to one job per language; lock order must be engine -> workbook.
if 'function Invoke-WithRenderLock' not in server:
    raise SystemExit('Invoke-WithRenderLock is required (render-engine -> render_<workbookId>)')
if 'locks\\workbook_$WorkbookId.lock' in server:
    raise SystemExit('legacy workbook lock name remains')
_render_lock = server.split('function Invoke-WithRenderLock', 1)[1].split('\nfunction ', 1)[0]
for needed in ['Invoke-WithLock $enginePath', 'Invoke-WithLock $bookPath $Body']:
    if needed not in _render_lock:
        raise SystemExit('render lock order regression: ' + needed)
_generic_lock = server.split('function Invoke-WithLock', 1)[1].split('\nfunction ', 1)[0]
if '[scriptblock]$Action' not in _generic_lock or 'return & $Action' not in _generic_lock:
    raise SystemExit('generic lock action must not shadow Invoke-WithRenderLock $Body')
if '[scriptblock]$Body' in _generic_lock:
    raise SystemExit('generic lock must not use the dynamically shadowing $Body parameter name')
for fn in ['function Try-AcquireLockHandle', 'function Release-LockHandle']:
    if fn not in server: raise SystemExit('missing: ' + fn)
_insert = server.split('function Insert-PageInSheetOrder', 1)[1].split('\nfunction ', 1)[0]
if 'pages=@($ordered)' in _insert or 'pages=$ordered.ToArray()' not in _insert:
    raise SystemExit('generic page list must use ToArray() for Windows PowerShell 5.1')

# History/diff is enabled by default; the old workspace policy gate must not return.
for fn in ['function Test-InputHistoryEnabled', 'function Test-SourceRetentionEnabled']:
    if fn not in server: raise SystemExit('missing: ' + fn)
if 'function Get-WorkspacePolicy' in server or '$Script:WorkspacePolicyCache' in server:
    raise SystemExit('legacy policy.json gate/cache must be removed')
_history_enabled = server.split('function Test-InputHistoryEnabled', 1)[1].split('\nfunction ', 1)[0]
if 'return $true' not in _history_enabled:
    raise SystemExit('input history and diff must be enabled without policy.json')
_source_retention = server.split('function Test-SourceRetentionEnabled', 1)[1].split('\nfunction ', 1)[0]
if '$Script:LocalProjectsRoot' not in _source_retention or 'StartsWith($localRoot, [StringComparison]::OrdinalIgnoreCase)' not in _source_retention:
    raise SystemExit('source retention must remain limited to the per-user local project root')
if (root/'docs/POLICY_SAMPLE.json').exists():
    raise SystemExit('obsolete POLICY_SAMPLE.json must not be distributed')
if 'function Merge-ConfigDefaults' not in server:
    raise SystemExit('Get-AppConfig must merge default-config so existing users receive new keys')

_cfg = json.loads((root/'app/default-config.json').read_text(encoding='utf-8'))
for key in ('inputHistory', 'autoRender'):
    if key not in _cfg: raise SystemExit(f'default-config.json is missing {key}')
if _cfg['autoRender'].get('enabled') is not False:
    raise SystemExit('autoRender must ship disabled')

# Environment is captured per job, not once per server process.
if 'function Reset-RenderEnvironmentForJob' not in server:
    raise SystemExit('render environment must be re-captured per job')

# ---- V5 Stage 2-5: history, pipeline, visual hashes, transaction ----
for fn in ['function Ensure-SnapshotMetadata', 'function Capture-RenderInput', 'function Save-SnapshotSourceFile',
           'function Capture-DetectedSnapshot', 'function Invoke-InputHistoryCleanup',
           'function New-SnapshotPin', 'function New-SnapshotLease', 'function Clear-ExpiredLeases',
           'function Invoke-AutoSchedulerFromFile', 'function Invoke-AutoSchedulerTick',
           'function Test-InteractiveExcelInUse', 'function Recover-AutoStates',
           'function Invoke-PdfPageAnalyzer', 'function Compare-SnapshotVisual',
           'function Render-SnapshotForComparison', 'function Set-ComparisonBaseline',
           'function Save-LayoutSnapshot', 'function Restore-LayoutSnapshot', 'function Get-LayoutRestorePreview',
           'function New-FinalArchive', 'function Invoke-FinalBuildTransaction',
           'function Restore-FinalTransaction', 'function Recover-FinalTransactions']:
    if fn not in server: raise SystemExit('missing: ' + fn)

# Snapshot capture happens at detection, never after the quiet period.
if 'Update-InputHistoryAfterScan' not in server:
    raise SystemExit('scan must capture snapshots at detection time')

# The scheduler runs as a child process, not inside the single-threaded HTTP listener.
if "AutoSchedulerPath" not in server:
    raise SystemExit('server.ps1 must support -AutoSchedulerPath')
_handle = server.split('function Handle-Api', 1)[1].split('\nfunction ', 1)[0]
if re.search(r'Start-Sleep\s+-Seconds\s+([1-9]\d+)', _handle):
    raise SystemExit('Handle-Api must not block the listener for long periods')

# Restore must apply layout fields only.
_restore = server.split('function Restore-LayoutSnapshot', 1)[1].split('\nfunction ', 1)[0]
for forbidden in ["'contentPdf'", "'currentExcelHash'", "'lastRenderedVersionId'", "'lastRenderedExcelHash'"]:
    if f'Set-NoteProperty $p {forbidden}' in _restore:
        raise SystemExit('layout restore must not touch ' + forbidden)

# The journal phase must be written before its side effect.
_txn = server.split('function Invoke-FinalBuildTransaction', 1)[1].split('\nfunction ', 1)[0]
for phase in ['backups-created', 'replacing-files', 'structure-committing', 'archiving', 'completed']:
    if f"'{phase}'" not in _txn: raise SystemExit('journal phase missing: ' + phase)
if '$journal.oldVolumeStates' not in _txn or '$journal.newVolumeStates' not in _txn:
    raise SystemExit('journal must record old and new volume states for rollback')
# no-pages must not block a combined build.
if "-ne 'no-pages'" not in _txn:
    raise SystemExit('build-all must skip empty volumes instead of failing on no-pages')

# Recovery trusts file hashes, not progress flags.
_rec = server.split('function Restore-FinalTransaction', 1)[1].split('\nfunction ', 1)[0]
if 'newPdfHash' not in _rec or 'manual-recovery-required' not in _rec:
    raise SystemExit('recovery must compare real PDF hashes and stop on mismatch')

# The analyzer must exist and be built.
_analyzer = root / 'app/lib/pdfbox/src/PdfPageAnalyzer.java'
if not _analyzer.exists(): raise SystemExit('PdfPageAnalyzer.java missing')
_ajava = _analyzer.read_text(encoding='utf-8')
if 'ImageType.RGB' not in _ajava: raise SystemExit('visual hash must rasterize in RGB')
if 'toUpperCase' not in _ajava: raise SystemExit('pixel hashes must match New-Sha256 formatting')
if 'PdfPageAnalyzer.java' not in (root / 'app/lib/pdfbox/build.ps1').read_text(encoding='utf-8'):
    raise SystemExit('build.ps1 must compile PdfPageAnalyzer')
if "'-Djava.awt.headless=true'" not in server:
    raise SystemExit('PdfPageAnalyzer must run headless for scheduler/remote environments')

# ---- V5 P0: failures the previous selfcheck did not catch ----

# The scheduler child must be dispatched before the normal server starts,
# otherwise it boots another server and spawns its own child, recursively.
_tail = server[server.index('$prefix = "http://127.0.0.1:$Port/"') - 4000:]
if 'Invoke-AutoSchedulerFromFile -ControlPath $AutoSchedulerPath' not in server:
    raise SystemExit('missing -AutoSchedulerPath dispatch (child would start another server)')
_dispatch = server.index('Invoke-AutoSchedulerFromFile -ControlPath $AutoSchedulerPath')
_serverstart = server.index('Start-LocalTcpServer $Port')
if _dispatch > _serverstart:
    raise SystemExit('-AutoSchedulerPath dispatch must precede server start')

# NameValueCollection is enumerable. The custom TCP server must return the
# query-string collection as one object or token/category/jobId lookups fail.
_query = server.split('function New-QueryStringCollection', 1)[1].split('\nfunction ', 1)[0]
if _query.count('return ,$nvc') != 3:
    raise SystemExit('query-string parser must preserve NameValueCollection with unary-comma returns')

# API-supplied history identifiers become path segments and must fail closed.
if 'function Assert-SafeStorageSegment' not in server:
    raise SystemExit('history/storage identifiers must be validated before path construction')
for fn in ['function Get-WorkbookHistoryDir', 'function Get-SnapshotDir',
           'function Get-ContentPdfVersionDir', 'function Read-LayoutSnapshot']:
    blk = server.split(fn, 1)[1].split('\nfunction ', 1)[0]
    if 'Assert-SafeStorageSegment' not in blk:
        raise SystemExit(f'{fn} must validate its storage path segments')
for route in ['/api/history/pin', '/api/history/unpin', '/api/auto/run-now']:
    route_tail = server.split(f"$path -eq '{route}'", 1)[1].split('\n        if ', 1)[0]
    if 'Assert-SafeStorageSegment' not in route_tail:
        raise SystemExit(f'{route} must reject unsafe identifiers')

# The custom single-threaded HTTP listener must not accept unbounded bodies.
_tcp_read = server.split('function Read-TcpHttpContext', 1)[1].split('\nfunction ', 1)[0]
for needed in ['1048576', 'Invalid Content-Length header.', 'Incomplete HTTP request body.']:
    if needed not in _tcp_read:
        raise SystemExit(f'custom HTTP request limit regression: {needed}')

# The scheduler must detect changes itself; the browser timer is not the source of truth.
_tick = server.split('function Invoke-AutoSchedulerTick', 1)[1].split('\nfunction ', 1)[0]
for needed in ['Scan-Updates', 'Update-InputHistoryAfterScan']:
    if needed not in _tick: raise SystemExit(f'scheduler must call {needed}')

# The waited-on snapshot must be pinned into the job, not re-resolved at render time.
if 'snapshotPins' not in server: raise SystemExit('auto job must pin the waited-on snapshot')

# The hash must describe the file actually opened.
_rw = server.split('function Render-Workbook(', 1)[1].split('\nfunction ', 1)[0]
if _rw.index('Capture-RenderInput') > _rw.index('$sourceHash = New-StableHash'):
    raise SystemExit('render input must be resolved before hashing')

# Per-file deletion of old content-pdf breaks retained generations.
if 'Remove-ContentPdfFileSafe $workspace' in server:
    raise SystemExit('per-file content-pdf deletion must be removed')

# manifest.json is the completion marker, so it is written after the source copy.
_ensure = server.split('function Ensure-SnapshotMetadata', 1)[1].split('\nfunction ', 1)[0]
if "'manifest.json'" in _ensure: raise SystemExit('Ensure-SnapshotMetadata must write manifest.pending.json')
if 'function Complete-Snapshot' not in server: raise SystemExit('missing Complete-Snapshot')

# Final PDF output always uses the transactional history/archive path.
_bfp = server.split('function Build-FinalPdf(', 1)[1].split('\nfunction ', 1)[0]
if 'Invoke-FinalBuildTransaction' not in _bfp or 'Build-FinalPdfLegacy' in _bfp:
    raise SystemExit('Build-FinalPdf must always use the transactional path')
_build_all_route = server.split("'/api/final/build-all'", 1)[1].split("'/api/", 1)[0]
if 'Invoke-FinalBuildAllLegacy' in _build_all_route:
    raise SystemExit('build-all route must not fall back to the legacy path')

# Archive failures must roll the transaction back, not be swallowed.
_arch = server.split('function New-FinalArchive', 1)[1].split('\nfunction ', 1)[0]
if "return ''" in _arch: raise SystemExit('New-FinalArchive must not swallow failures')
if 'throw (' not in _arch: raise SystemExit('New-FinalArchive must rethrow on failure')
if _arch.index('Set-FinalPdfSnapshotPins') < _arch.index('Move-Item -LiteralPath $stage'):
    raise SystemExit('pins must be created after the archive is moved into place')
if 'Get-Structure' in _arch: raise SystemExit('archive metadata must come from the immutable build snapshot')
if 'function Remove-FinalArchiveArtifacts' not in server:
    raise SystemExit('rollback must clean partial archives and pins')

# Visual analysis must not run while the render lock and Excel are held.
if 'Invoke-PostRenderAnalysis' in _rw.split('Invoke-WithRenderLock', 1)[1].split('\n    # V5-P1: ここではレンダリングロック', 1)[0]:
    raise SystemExit('analysis must run after the render lock is released')

# The fingerprint must cover the analysis toolchain.
_fp = server.split('function Get-RenderEnvironmentFingerprint', 1)[1].split('\nfunction ', 1)[0]
for needed in ['pdfBox=', 'dpi=', 'analyzer=']:
    if needed not in _fp: raise SystemExit(f'render environment fingerprint missing {needed}')

# Added and removed sheets are part of the diff.
_cmp = server.split('function Compare-SnapshotVisual', 1)[1].split('\nfunction ', 1)[0]
for needed in ['addedSheets', 'removedSheets']:
    if needed not in _cmp: raise SystemExit(f'comparison must report {needed}')
for needed in ['function addedSheetSet', 'const added = addedNames.size', 'affected=changed+added+removed', "badge('追加','attention')", 'addedSheetSet(p.workbookId).has(name)']:
    if needed not in appjs:
        raise SystemExit(f'added sheets must appear in the change column/filter: {needed}')

# Detailed visual diff is rendered from the source PDFs in the browser.
for needed in ['function Get-DiffDetailContext', 'function Serve-HistoryContentPdf',
               '$Script:VisualHashDpi = 120',
               'Resolve-ContentPdfSheetPathExact', 'function Get-ContentPdfSheetIndex',
               'function Write-FileResponse',
               "Write-FileResponse $Context 200 $full 'application/pdf' $false 'private, max-age=31536000, immutable'"]:
    if needed not in server:
        raise SystemExit(f'browser PDF comparison server support missing: {needed}')
for needed in ['diffDetailRequestPath', 'diffHistoryPdfParams', 'fetchDiffPdfDocument',
               'fromSnapshotId:from', 'toSnapshotId:to',
               '選んだ2版を比較', '比較元・比較先を入れ替え',
               'renderSnapshotHistorySelectionHint', 'visualCompareReady', 'unavailableReason']:
    if needed not in appjs:
        raise SystemExit(f'historical browser PDF comparison UI missing: {needed}')
if "if (-not [string]::IsNullOrWhiteSpace($DiffJobPath))" not in server:
    raise SystemExit('diff-detail job child mode is missing')
diff_script=(root/'app/tools/diff-image-pages.ps1').read_text(encoding='utf-8-sig')
for needed in ['PDFToImage','ReportBinderDiffEngine','MinimumRegionPixels','Threshold','ConvertTo-Json']:
    if needed not in diff_script:
        raise SystemExit(f'diff image wrapper feature missing: {needed}')
if "Join-Path ([IO.Path]::GetTempPath()) ('rb-diff-'" not in diff_script:
    raise SystemExit('diff raster work files must stay under a short TEMP path')
if "Join-Path $outputFull ('.raster-'" in diff_script:
    raise SystemExit('long diff raster work path remains under the history cache')
diff_engine=(root/'app/tools/DiffImageEngine.cs').read_text(encoding='utf-8')
for needed in ['FindRegions','minimumRegionPixels','pageSizeChanged','beforeMaskFile','afterOverlayFile','DashStyle.Dash']:
    if needed not in diff_engine:
        raise SystemExit(f'diff image engine feature missing: {needed}')

# The shipped jar must actually contain the analyzer, or the feature silently does nothing.
with zipfile.ZipFile(root/'app/lib/pdfbox/ReportPdfComposer.jar') as zf:
    if 'PdfPageAnalyzer.class' not in set(zf.namelist()):
        raise SystemExit('ReportPdfComposer.jar must contain PdfPageAnalyzer.class')

# --- V5-P2: hot-path I/O regressions -------------------------------------
# Get-AppConfig must not rewrite config.json on every read: it is reached from
# Get-Paths -> Get-WorkspacePath, i.e. from almost every function.
_cfg = server.split('function Get-AppConfig', 1)[1].split('\nfunction ', 1)[0]
if '$Script:ConfigMergeChanged' not in _cfg:
    raise SystemExit('Get-AppConfig must only write config.json when defaults were merged in')
if '$Script:AppConfigCache' not in _cfg:
    raise SystemExit('Get-AppConfig must cache its result')
for fn, cache in [('function Get-Paths', '$Script:PathsCache'),
                  ('function Get-InputHistorySizeMb', '$Script:HistorySizeCache')]:
    blk = server.split(fn, 1)[1].split('\nfunction ', 1)[0]
    if cache not in blk: raise SystemExit(f'{fn} must be cached ({cache})')
if 'function Reset-ConfigCaches' not in server:
    raise SystemExit('missing Reset-ConfigCaches')
for fn in ['function Save-AppConfig', 'function Ensure-Package']:
    blk = server.split(fn, 1)[1].split('\nfunction ', 1)[0]
    if 'Reset-ConfigCaches' not in blk: raise SystemExit(f'{fn} must invalidate the config caches')

# The state poll must not reload structure.json once per workbook.
_glc = server.split('function Get-LatestComparison([string]', 1)[1].split('\nfunction ', 1)[0]
if '$Workbook = $null' not in _glc:
    raise SystemExit('Get-LatestComparison must accept an already-loaded workbook')
for needed in ['$Script:LatestComparisonCache', '$cacheKey', '$snap', '$ver']:
    if needed not in _glc:
        raise SystemExit(f'latest automatic comparison cache missing: {needed}')
_state_payload = server.split('function Get-StatePayload', 1)[1].split('\nfunction ', 1)[0]
if 'Get-WorkbookChangeSummary' in _state_payload:
    raise SystemExit('initial state must not read one comparison file per workbook')
for needed in ["Get-DataProperty $w 'latestComparisonSummary'", 'Get-AutoStateSummary $Language -Fast',
               'Get-AllFinalReadiness $structure $Language $false']:
    if needed not in _state_payload:
        raise SystemExit(f'fast initial state path missing: {needed}')


# Background scans are throttled and history data is not requested twice per render.
for needed in ['300000', 'lastUpdateScanAt', "setTimeout(() => scanUpdatesSilently({withFiles:true}), 30000)"]:
    if needed not in appjs:
        raise SystemExit(f'shared-folder scan throttle missing: {needed}')
_render_all = appjs.split('function renderAll', 1)[1].split('\nfunction ', 1)[0]
if "if(activeView==='history')loadHistoryPanels()" in _render_all:
    raise SystemExit('renderAll must not duplicate the history request already started by setActiveView')
if "const previewUrl=apiUrl('/api/history/content-pdf'" not in appjs:
    raise SystemExit('history PDF preview must use direct browser streaming')

# Obsolete timeline/layout/archive UI no longer creates shared-folder files.
_history_writer = server.split('function Write-HistoryEvent', 1)[1].split('\nfunction ', 1)[0]
if 'return' not in _history_writer or 'Write-JsonFile' in _history_writer:
    raise SystemExit('obsolete history timeline must not write event files')
_transaction = server.split('function Invoke-FinalBuildTransaction', 1)[1].split('\nfunction ', 1)[0]
if 'New-FinalArchive $Language $cat $v' in _transaction or "Save-LayoutSnapshot $Language $cat 'final-build'" in _transaction:
    raise SystemExit('final build must not create removed archive/layout-history artifacts')

# Existing automatic comparisons use their deterministic analysis file and skip redundant SMB validation.
_glc = server.split('function Get-LatestComparison([string]', 1)[1].split('\nfunction ', 1)[0]
if "Join-Path $recordDir 'comparison-analysis.json'" not in _glc or _glc.index('comparison-analysis.json') > _glc.index("Join-Path $recordDir 'comparisons'"):
    raise SystemExit('existing automatic comparison must use the direct analysis file before directory enumeration')
_diff_context = server.split('function Get-DiffDetailContext', 1)[1].split('\nfunction ', 1)[0]
_auto_context = _diff_context.split("$status = [string]", 1)[1]
for forbidden in ['currentPdfDir', 'baselinePdfDir', 'Get-DiffSnapshotDate $Language $safeWorkbookId $currentSnapshotId',
                  'Get-DiffSnapshotDate $Language $safeWorkbookId $baselineSnapshotId']:
    if forbidden in _auto_context:
        raise SystemExit(f'automatic comparison open still performs redundant SMB validation: {forbidden}')

# Shared-folder hot paths use local immutable caches and mutation responses.
for needed in ['$Script:SnapshotManifestCache', '$Script:VisualHashCache', '$Script:SnapshotSummaryCache',
               '$Script:LocalRuntimeCacheRoot', 'function Get-LocalSnapshotSummaryCachePath',
               'function Get-LocalDiffDetailCache', 'function Get-LocalDiffDetailCacheIdentity',
               '$BaselineVersionId', '$CurrentVersionId', '$Script:DiffDetailAlgorithmVersion',
               "foreach ($field in @('scope','baselineSnapshotId','baselineVersionId','currentSnapshotId','currentVersionId'))",
               'function Publish-LatestComparisonCaches',
               "source = 'local-cache'"]:
    if needed not in server:
        raise SystemExit(f'local shared-folder cache missing: {needed}')
_snapshot_ids = server.split('function Get-SnapshotIds', 1)[1].split('\nfunction ', 1)[0]
if "Where-Object { Test-Path" in _snapshot_ids:
    raise SystemExit('snapshot listing must not stat every manifest')
for needed in ["-Filter 'manifest.json'", "-Depth 1", 'function Clear-SnapshotRuntimeCaches']:
    if needed not in (_snapshot_ids + server):
        raise SystemExit(f'completed snapshot/cache integrity safeguard missing: {needed}')
_pdf_index = server.split('function Get-ContentPdfSheetIndex', 1)[1].split('\nfunction ', 1)[0]
if _pdf_index.index('$cached =') > _pdf_index.index('Test-DirectoryExistsCompat $dir'):
    raise SystemExit('immutable content PDF index must be checked before SMB directory access')
_preview = server.split('function Serve-ContentPdfByValues', 1)[1].split('\nfunction ', 1)[0]
if "Write-FileResponse $Context 200 $full 'application/pdf'" not in _preview or 'ReadAllBytes($full)' in _preview:
    raise SystemExit('page preview must stream the PDF instead of buffering it')
for route_marker in [
    "Save-LayoutSnapshot $language (Require-WorkbookCategory ([string]$body.category)) 'reorder'",
    "Save-LayoutSnapshot $language (Require-WorkbookCategory ([string]$body.category)) 'sort-by-sheet'",
    "Save-LayoutSnapshot $language (Require-WorkbookCategory ([string]$body.category)) 'page-update'",
]:
    if route_marker in server:
        raise SystemExit(f'page mutation still writes obsolete layout history: {route_marker}')
for needed in ['function applyPageMutationResult', 'applyPageMutationResult(response)',
               "const previewUrl=apiUrl('/api/file'", 'function loadFinalReadiness']:
    if needed not in appjs:
        raise SystemExit(f'client-side fast mutation/preview path missing: {needed}')
for needed in ['cMapUrl', 'cMapPacked', 'standardFontDataUrl']:
    if not re.search(rf'\b{needed}\b', appjs):
        raise SystemExit(f'PDF.js offline rendering option missing: {needed}')
for reason in ['sheet-selection-cleanup', 'source-relinked', 'source-sheets-changed',
               'pre-unregister', 'sheet-selection', 'assign-unassigned']:
    if not re.search(rf"""['"]{reason}['"]\s*:\s*['"][^'"]+['"]""", appjs):
        raise SystemExit(f'layout snapshot reason label missing: {reason}')
_history_loader = appjs.split('function loadHistoryPanels', 1)[1].split('\n}', 1)[0]
if 'loadSnapshotHistory(' not in _history_loader or any(x in _history_loader for x in ['loadHistoryTimeline', 'loadLayoutSnapshots', 'loadFinalArchives']):
    raise SystemExit('history view must load only the selected workbook versions')
for obsolete in ['id="history-timeline"', 'id="layout-history"', 'id="final-archives"']:
    if obsolete in html:
        raise SystemExit(f'obsolete history panel remains: {obsolete}')

# The scheduler child must be stopped explicitly, not only by parent-PID polling.
_srv = server.split('function Start-LocalTcpServer', 1)[1].split('\nfunction ', 1)[0]
if 'Stop-AutoSchedulerProcess' not in _srv:
    raise SystemExit('Start-LocalTcpServer must stop the auto-scheduler child on exit')
if _srv.index('try {') > _srv.index('$tcp.Start()'):
    raise SystemExit('listener startup must be covered by the scheduler-stop finally block')
if _srv.index('$tcp.Start()') > _srv.index('Start-AutoSchedulerProcess'):
    raise SystemExit('listener must start before the scheduler child to keep startup responsive')

# Workspace switches must not reuse the previous input-history size.
_hsize = server.split('function Get-InputHistorySizeMb', 1)[1].split('\nfunction ', 1)[0]
if '$Script:HistorySizeCacheKey' not in _hsize or 'Get-InputHistoryRoot' not in _hsize:
    raise SystemExit('history-size cache must be keyed by the current input-history root')
_reset = server.split('function Reset-ConfigCaches', 1)[1].split('\nfunction ', 1)[0]
if '$Script:HistorySizeCache' not in _reset:
    raise SystemExit('Reset-ConfigCaches must invalidate the history-size cache')

# Scheduler shutdown should be graceful and should not leave control files behind.
_child = server.split('function Invoke-AutoSchedulerFromFile', 1)[1].split('\nfunction ', 1)[0]
if 'Start-Sleep -Seconds 10' in _child or 'Start-Sleep -Milliseconds 500' not in _child:
    raise SystemExit('auto scheduler must check for stop requests during the 10-second interval')
if "Remove-Item -LiteralPath $path" not in _child:
    raise SystemExit('auto scheduler must remove its control files on exit')
if 'Invoke-InputHistoryCleanup $language' not in _child:
    raise SystemExit('input-history cleanup must run in the deferred scheduler process')
_startup_recovery = server.split('function Invoke-StartupRecovery', 1)[1].split('\nfunction ', 1)[0]
for forbidden in ['Clear-ExpiredLeases', 'Clear-StaleEphemeralCopies', 'Recover-AutoStates', 'Invoke-InputHistoryCleanup']:
    if forbidden in _startup_recovery:
        raise SystemExit(f'UI startup must not repeat deferred recovery work: {forbidden}')
if 'Ensure-Package $startupPaths -Languages @((Get-EffectiveLanguage))' not in server:
    raise SystemExit('normal startup must initialize only the active language package')
_stop = server.split('function Stop-AutoSchedulerProcess', 1)[1].split('\nfunction ', 1)[0]
for needed in ['WaitForExit(2500)', '$Script:AutoSchedulerProcessId = 0', "Remove-Item -LiteralPath $path"]:
    if needed not in _stop: raise SystemExit(f'scheduler stop cleanup missing: {needed}')

# Rolled-back transactions must not leave old output PDFs in final-backups forever.
_restore = server.split('function Restore-FinalTransaction', 1)[1].split('\nfunction ', 1)[0]
if 'Remove-FinalTransactionBackupDir' not in _restore:
    raise SystemExit('rolled-back transactions must remove their backup directory')
_recover = server.split('function Recover-FinalTransactions', 1)[1].split('\nfunction ', 1)[0]
if 'AddDays(-30)' not in _recover or 'Remove-FinalTransactionBackupDir' not in _recover:
    raise SystemExit('journal pruning must also remove matching final-backup directories')

# All documentation must state that V5 preview uses the browser viewer, not PDF.js.
for rel in ['README.md', 'THIRD_PARTY_NOTICES.md', 'docs/THIRD_PARTY_SETUP.md', 'app/web/pdfjs/README.md']:
    doc = (root/rel).read_text(encoding='utf-8-sig')
    if 'ブラウザ内蔵' not in doc:
        raise SystemExit(f'PDF.js usage documentation is incomplete: {rel}')

# Release ZIPs must set the UTF-8 name flag so Japanese filenames remain usable.
_pkg = (root/'app/tools/package-release.ps1').read_text(encoding='utf-8-sig')
if 'New-Utf8Zip' not in _pkg or 'System.Text.Encoding]::UTF8' not in _pkg:
    raise SystemExit('package-release.ps1 must build the ZIP with UTF-8 entry names')
if any(l.strip().startswith('Compress-Archive') for l in _pkg.splitlines()):
    raise SystemExit('Compress-Archive does not set the UTF-8 name flag; use New-Utf8Zip')

# A shared-Excel batch job collects $Script:PendingAnalysis itself; Render-Workbook
# must not clear it first, or visual-hash analysis never runs for any batch render.
_tail = _rw.split('$renderResult = Invoke-WithRenderLock', 1)[1]
if '$KeepExcelOpen) { return $renderResult }' not in _tail:
    raise SystemExit('Render-Workbook must hand PendingAnalysis to the caller when KeepExcelOpen')
_pos_clear = _tail.index('$Script:PendingAnalysis = $null')
_pos_guard = _tail.index('if ($KeepExcelOpen) { return $renderResult }')
if _pos_clear < _pos_guard:
    raise SystemExit('PendingAnalysis must not be cleared before the KeepExcelOpen guard')
_job = server.split('function Invoke-RenderJobFromFile', 1)[1].split('\nfunction ', 1)[0]
if '$deferredAnalyses' not in _job or 'Invoke-PostRenderAnalysis' not in _job:
    raise SystemExit('batch render job must run the deferred visual-hash analysis')

# 外部コマンドの起動はすべて Invoke-NativeCapture を通す。PDFBox が stderr へ出す
# フォント警告を失敗と誤認しないことに加え、待ち時間に上限を持たせるため。上限が
# 無いと、PDFをラスタライズする java (PdfPageAnalyzer) が Windows の AWT ツール
# キット初期化で止まったときに、呼び出し元ごと永久に固まる。
if 'function Invoke-NativeCapture' not in server:
    raise SystemExit('missing Invoke-NativeCapture')
_nc = server.split('function Invoke-NativeCapture', 1)[1].split('\nfunction ', 1)[0]
for needed in ['[int]$TimeoutSeconds', 'WaitForExit(', 'Stop-ReportBinderProcessTree',
               'NATIVE_TIMEOUT', 'RedirectStandardInput']:
    if needed not in _nc:
        raise SystemExit('Invoke-NativeCapture must bound the wait and kill the tree: ' + needed)
# 上限まで一息に待つと、上限を伸ばした分がそのまま「中止が効かない時間」になる。
# 1秒ずつ待って、そのたびに実行中のジョブの中止要求を見る。
for needed in ['WaitForExit(1000)', '$Script:NativeCancelProbe', 'NATIVE_CANCELLED']:
    if needed not in _nc:
        raise SystemExit('the native wait must stay interruptible by a cancel request: ' + needed)
for _job, _label in [('function Invoke-RenderJobFromFile', 'render job'), ('function Invoke-FinalBuildJobFromFile', 'final build job')]:
    if _job not in server:
        raise SystemExit(f'the {_label} entry point was renamed; the cancel-probe check no longer applies')
    _body = server.split(_job, 1)[1].split('\nfunction ', 1)[0]
    # 「= $null」で片付ける行にも同じ名前が出るので、公開している形そのものを見る。
    if '$Script:NativeCancelProbe = {' not in _body:
        raise SystemExit(f'the {_label} must publish a cancel probe for the native wait')
if server.count('$Script:NativeCancelProbe = $null') < 2:
    raise SystemExit('each job must clear its cancel probe when it finishes')
for line_no, line in enumerate(server.splitlines(), 1):
    if '2>&1' in line and 'Invoke-NativeCapture' not in line and not line.strip().startswith('#'):
        raise SystemExit(f'raw native 2>&1 capture outside Invoke-NativeCapture at line {line_no}')
# 画面が使っていない経路を「正式仕様」として区別なく並べると、次に触る人がそれを
# 採用して誤る。実態と、baseLayout による競合検出を明記する。
_apidoc = (root/'docs/API.md').read_text(encoding='utf-8')
for needed in ['現行UIが使っていない経路について', 'baseLayout', '409 `structure-conflict`']:
    if needed not in _apidoc:
        raise SystemExit(f'the API document must say which v2 routes the UI never calls: {needed}')
# V2 wrapper が request を組み直す際に baseLayout を落とすと、内側の楽観ロックが
# 空文字扱いになり、古いタブが新しい構成を黙って上書きする。
_patch_items = server.split("$path -match '^/api/v2/items/([^/]+)$'", 1)[1][:600]
if 'baseLayout' not in _patch_items:
    raise SystemExit('PATCH /api/v2/items drops baseLayout before optimistic locking')

# このリポジトリで繰り返し事故が起きた箇所の決まりごと。消えると同じ失敗を繰り返す。
_rules_path = root/'docs/DEVELOPMENT_RULES.md'
if not _rules_path.exists():
    raise SystemExit('docs/DEVELOPMENT_RULES.md is missing; the lessons that cost the most would be lost')
_rules = _rules_path.read_text(encoding='utf-8')
for needed in ['新しい仕組みを足したら、それを疑う工程を必ず挟む',
               '追加した検査は、必ず落ちることを確かめる',
               'サブフォルダー探索', '旧形式']:
    if needed not in _rules:
        raise SystemExit(f'the development rules must keep this section: {needed}')
if 'DEVELOPMENT_RULES.md' not in (root/'README.md').read_text(encoding='utf-8'):
    raise SystemExit('README must point at the development rules; an unreferenced document is not read')

# 原稿ファイルの名前変更・移動に付け替えで対応する。登録解除→再登録はページを
# 丸ごと消すため、それしか手が無い状態にしてはいけない。
for needed in ["'/api/v2/sources/relink'", "'/api/v2/sources/relink-candidates'",
               'function Relink-Source', 'function Get-RelinkCandidates']:
    if needed not in server:
        raise SystemExit(f'renaming a source must be recoverable without losing the page layout: {needed}')
_relink = server.split('function Relink-Source', 1)[1].split('\nfunction ', 1)[0]
# workbookId は content-pdf / input-history / locks のディレクトリ名そのもの。
# 変えると変換PDFと履歴が孤児になる。
if "Set-NoteProperty $w 'workbookId'" in _relink:
    raise SystemExit('relink must keep the workbookId; it names the content-pdf and history folders')
# 中身が違うのに古い変換PDFが提出用PDFへ載らないようにする。
if "Set-NoteProperty $w 'lastRenderedExcelHash'" in _relink:
    raise SystemExit('relink must not pretend the new file was already rendered')
for needed in ["'source-relinked'", 'Save-LayoutSnapshot', 'Test-SourceCandidate',
               "'stale'", 'Mark-VolumeNeedsRebuild', "Set-NoteProperty $w 'currentExcelHash'"]:
    if needed not in _relink:
        raise SystemExit(f'relink is missing a required step: {needed}')
# 見つかっている原稿を取り違えて付け替えない。
if "-ne 'missing'" not in _relink:
    raise SystemExit('relink must only apply to a source whose file is missing')
# 画面側: missing を正しく出し、そこから付け替えへ行けること。
_cell = appjs.split('function workbookPdfStatusCell(', 1)[1].split('\nfunction ', 1)[0]
for needed in ["=== 'missing'", 'ファイル欠損', 'data-relink-source']:
    if needed not in _cell:
        raise SystemExit(f'a missing source must say so and offer the way out: {needed}')
_hint = appjs.split('function updateRenderTargetUi(', 1)[1].split('\nfunction ', 1)[0]
if 'missingCount' not in _hint:
    raise SystemExit('the render hint must not claim everything is up to date while sources are missing')

# 62歳・IT不慣れ・老眼・多忙という前提で入れた手当て。数値と導線を固定する。
# 1) 同じものを3通りに呼ばない。画面に「資料パック」が戻ると、同じ物か確信が持てなくなる。
for _stale in ['資料パック', '監査履歴', '静止待ち', '判定不能', 'PDF処理エンジン']:
    if _stale in html or _stale in appjs:
        raise SystemExit(f'this wording was replaced with plain Japanese; it must not come back: {_stale}')
# 一式メニューに「使用するパックを選択します」が残っていた。画面の文言では「一式」だけを使う。
if 'パック' in html:
    raise SystemExit('the screen calls it 一式; パック must not appear in index.html')
# 登録の失敗は理由を画面に出す。以前は「詳細を確認してください」とだけ出し、詳細は非表示のログにしかなかった。
_register = appjs.split('async function registerSelected(', 1)[1].split(chr(10) + 'function registerErrorSummary(', 1)[0]
if '詳細を確認してください' in _register or _register.count('registerErrorSummary(errors)') != 1 or '${reasons}' not in _register:
    raise SystemExit('a failed registration must show why on screen, not only in the hidden log')
# 2) 13px以下の日本語は読ませない（この方針は style.css 自身に書いてある）。
_small = re.findall(r'font-size:(\d+)px', css) + re.findall(r'font:[^;{}]*?(\d+)px', css)
_too_small = sorted({int(v) for v in _small if int(v) < 14})
if _too_small:
    raise SystemExit(f'font sizes below 14px are unreadable for the intended users: {_too_small}')
# 3) 画面より高いモーダルは、閉じるボタンごと画面外に出る（1366x768では上下各47px）。
_diff_dialog = css.split('.diff-dialog{', 1)[1].split('}', 1)[0]
if 'min-height:min(' not in _diff_dialog:
    raise SystemExit('the diff dialog must never claim more height than the screen has')
# 4) 起動のたびに最も古い一式を選ぶと、先月の一式に今月の原稿を積んでしまう。
for needed in ['localStorage', 'packsByRecency', 'function rememberActivePack']:
    if needed not in appjs:
        raise SystemExit(f'the last used pack must survive a restart: {needed}')
if 'workflowPacks[0]' in appjs:
    raise SystemExit('falling back to the first pack picks the oldest one')
# 5) 一括選択は常に見える場所に。全ページが既定で未振り分けに入るため。
if 'select-all-visible-pages-btn' not in html:
    raise SystemExit('selecting every visible page must not be hidden inside a closed disclosure')
# 6) 失敗したら次の一手を出す。ほぼ全操作の失敗が runBusy の catch に落ちる。
_run_busy = appjs.split('async function runBusy(', 1)[1].split(chr(10) + 'async function ', 1)[0]
if "label:'もう一度試す'" not in _run_busy:  # コメント中の同じ語に一致しないよう、コードの形で見る
    raise SystemExit('a failed operation must offer a way forward')
# 7) 登録解除で消えるのはページ構成。何が失われるかを言わずに実行させない。
if 'ページを削除' not in appjs:
    raise SystemExit('unregistering must say that the page layout is what gets deleted')
_unregister = server.split('function Unregister-Workbook', 1)[1].split(chr(10) + 'function ', 1)[0]
if 'Save-LayoutSnapshot' not in _unregister:
    raise SystemExit('unregistering must leave a restore point; it is the only way back')
# 8) 色だけで状態を伝えない。
if 'targetStateSuffix' not in appjs:
    raise SystemExit('output chips must name their state, not only colour it')
# 9) 会議中に見えるのはタブだけ。進捗をタイトルに出す。
if 'document.title' not in appjs:
    raise SystemExit('a long job must show progress where a busy person can see it')

# 62歳・IT不慣れ・老眼・多忙という前提で入れた手当て。数値と導線を固定する。
# 1) 同じものを3通りに呼ばない。画面に「資料パック」が戻ると、同じ物か確信が持てなくなる。
for _stale in ['資料パック', '監査履歴', '静止待ち', '判定不能', 'PDF処理エンジン']:
    if _stale in html or _stale in appjs:
        raise SystemExit(f'this wording was replaced with plain Japanese; it must not come back: {_stale}')
# 2) 13px以下の日本語は読ませない。この方針は style.css 自身のコメントに書いてある。
_small = [int(v) for v in re.findall(r'font-size:(\d+)px', css)]
_small += [int(v) for v in re.findall(r'font:[^;{}]*?(\d+)px', css)]
_too_small = sorted({v for v in _small if v < 14})
if _too_small:
    raise SystemExit(f'font sizes below 14px are unreadable for the intended users: {_too_small}')
# 3) 画面より高いモーダルは、閉じるボタンごと画面外に出る（1366x768では上下各47px）。
_diff_dialog = css.split('.diff-dialog{', 1)[1].split('}', 1)[0]
if 'min-height:min(' not in _diff_dialog:
    raise SystemExit('the diff dialog must never claim more height than the screen has')
# 4) 起動のたびに最も古い一式を選ぶと、先月の一式に今月の原稿を積んでしまう。
for _needed in ['localStorage', 'packsByRecency', 'function rememberActivePack']:
    if _needed not in appjs:
        raise SystemExit(f'the last used pack must survive a restart: {_needed}')
if 'workflowPacks[0]' in appjs:
    raise SystemExit('falling back to the first pack picks the oldest one')
# 5) 一括選択は常に見える場所に。新しいページは全部「未振り分け」に入るため。
if 'select-all-visible-pages-btn' not in html:
    raise SystemExit('selecting every visible page must not be hidden inside a closed disclosure')
# 6) 失敗したら次の一手を出す。ほぼ全操作の失敗が runBusy の catch に落ちる。
_run_busy = appjs.split('async function runBusy(', 1)[1].split(chr(10) + 'async function ', 1)[0]
if 'もう一度試す' not in _run_busy:
    raise SystemExit('a failed operation must offer a way forward')
# 7) 登録解除で消えるのはページ構成。何が失われるかを言わずに実行させない。
if 'ページを削除' not in appjs:
    raise SystemExit('unregistering must say that the page layout is what gets deleted')
_unregister = server.split('function Unregister-Workbook', 1)[1].split(chr(10) + 'function ', 1)[0]
if 'Save-LayoutSnapshot' not in _unregister:
    raise SystemExit('unregistering must leave a restore point; it is the only way back')
# 8) 色だけで状態を伝えない。
if 'targetStateSuffix' not in appjs:
    raise SystemExit('output chips must name their state, not only colour it')
# 9) 会議中に見えるのはタブだけ。進捗をタイトルに出す。
if 'document.title' not in appjs:
    raise SystemExit('a long job must show progress where a busy person can see it')

# 10) 「複製」は設定だけをコピーする。何が引き継がれないかを言わずに押させない。
_dup = appjs.split('async function duplicatePack(', 1)[1].split(chr(10) + 'async function ', 1)[0]
for _needed in ['confirmAction', '引き継ぎません']:
    if _needed not in _dup:
        raise SystemExit(f'duplicating a pack must say what it does not carry over: {_needed}')
if '>設定だけ複製<' not in appjs:
    raise SystemExit('the duplicate button must say it copies settings only')
# 11) 見つからない原稿が複数あるとき、1件ずつ付け替えさせない。ただし自動確定はしない。
# 入口はHTML側に、処理はJS側にあること。片方だけ見ると、要素が消えても素通りする。
for _needed in ['id="relink-all-btn"', 'id="relink-bulk-modal"']:
    if _needed not in html:
        raise SystemExit(f'relinking many sources needs its entry point in the page: {_needed}')
for _needed in ['function openRelinkBulkDialog', 'function submitRelinkBulk']:
    if _needed not in appjs:
        raise SystemExit(f'relinking many sources must be possible in one pass: {_needed}')
_bulk = appjs.split('async function submitRelinkBulk(', 1)[1].split(chr(10) + 'function ', 1)[0]
if 'document.querySelectorAll' not in _bulk:
    raise SystemExit('the bulk relink must confirm what the person actually saw, not recompute it')
_open_bulk = appjs.split('async function openRelinkBulkDialog(', 1)[1].split(chr(10) + 'function ', 1)[0]
if 'relink-bulk-modal' not in _open_bulk:
    raise SystemExit('the bulk relink must show the mapping before anything is changed')
# 12) 「ひな形管理」は一式の切り替えメニューから外す。押した結果が予測できなかった。
_pack_head = html.split('class="pack-menu-head-actions"', 1)[1].split('</div>', 1)[0]
if 'manage-pack-templates-btn' in _pack_head:
    raise SystemExit('template management must not sit next to creating a pack')
if 'manage-pack-templates-btn' not in html:
    raise SystemExit('template management must still be reachable from the app menu')

# 絞り込みは app.js に実装済みなのに入力欄がHTMLに無く、到達不能なコードだった。
if 'file-filter' not in html:
    raise SystemExit('the unregistered-source filter has code but no input to drive it')
# 空表示が「全部登録済み」だけを意味しないようにする。3つの状況を言い分ける。
_empty = appjs.split('if (!selectable.length) {', 1)[1].split('\n  }', 1)[0]
for needed in ['サブフォルダーの中は探しません', 'この一式が受け付けない形式']:
    if needed not in _empty:
        raise SystemExit(f'an empty source list must say why it is empty: {needed}')

# サーバーは30分の無操作やスリープで自ら終了する。fetch の失敗を素通りさせると
# 英語の "Failed to fetch" だけが出て、戻り方(cmdの再実行)が画面のどこにも無い。
if 'SERVER_GONE_MESSAGE' not in appjs:
    raise SystemExit('a dead local server must be explained in Japanese')
if '資料をPDFにまとめる.cmd' not in appjs:
    raise SystemExit('the way back must name the launcher the user double-clicks')
# api() と PDF取得の両方を包む。どちらか一方だと、片方の操作で英語のまま出る。
for _fn, _label in [('async function api(', 'api'), ('async function fetchPdfObjectUrl(', 'fetchPdfObjectUrl')]:
    _body = appjs.split(_fn, 1)[1].split('\nasync function ', 1)[0]
    if 'SERVER_GONE_MESSAGE' not in _body:
        raise SystemExit(f'{_label} must turn a dead server into the Japanese guidance')
    if "'AbortError'" not in _body:
        raise SystemExit(f'{_label} must let a deliberate abort through unchanged')
# 押すまで気付けないのでは遅い。続けて落ちたら知らせる。
_hb = appjs.split('async function sendHeartbeat(', 1)[1].split('\nfunction ', 1)[0]
for needed in ['heartbeatFailures++', 'showServerGoneScreen()']:
    if needed not in _hb:
        raise SystemExit(f'heartbeat failures must not be swallowed silently: {needed}')

# Excel の監視は「Excelを起動してからの経過」ではなく「進捗が止まってからの経過」を
# 測る。心拍が主経路に無いと、正常に動いている大きなブックを終了させてしまう。
if 'Update-ExcelRenderHeartbeat' not in server:
    raise SystemExit('the Excel watchdog needs a heartbeat')
_batch = server.split('function Export-WorkbookSheetsToPdfBatch', 1)[1].split('\nfunction ', 1)[0]
if 'Update-ExcelRenderHeartbeat' not in _batch:
    raise SystemExit('the batch export is the default path for multi-sheet books and must beat')
# 1回の同期COM呼び出しの内側では心拍を打てないので、シート数ぶん猶予を伸ばして入る。
if 'Get-ExcelBatchAllowanceSeconds' not in _batch:
    raise SystemExit('the batch export must widen the allowance before the blocking call')
_job_callback = server.split('$callback = {', 1)[1].split('\n            }', 1)[0]
if 'Update-ExcelRenderHeartbeat' not in _job_callback:
    raise SystemExit('the render progress callback must beat so long jobs are not killed')
# 固まりやすい Quit() を保護の外に出さない。
_close_excel = server.split('function Close-ExcelApplicationForRender', 1)[1].split('\nfunction ', 1)[0]
if _close_excel.index('Quit()') > _close_excel.index('Stop-ExcelRenderWatchdog'):
    raise SystemExit('Excel must be closed while the watchdog is still running')
# 監視が殺したことは、開く・閉じる・一括書き出しのどこで踏んでも同じ説明になること。
_render_err = server.split('function ConvertTo-UserRenderError', 1)[1].split('\nfunction ', 1)[0]
if 'Test-ExcelRenderWatchdogFired' not in _render_err:
    raise SystemExit('a watchdog kill must be explained wherever it surfaces')
# 監視の枠は1組しかない。2つ目を黙って始めると現役のExcelが殺される。
_start_watchdog = server.split('function Start-ExcelRenderWatchdog', 1)[1].split('\nfunction ', 1)[0]
if 'throw' not in _start_watchdog:
    raise SystemExit('starting a second Excel watchdog must fail loudly')
_stop_watchdog = server.split('function Stop-ExcelRenderWatchdog', 1)[1].split('\nfunction ', 1)[0]
if 'ExcelWatchdogLogPaths' not in _stop_watchdog:
    raise SystemExit('the watchdog must not leave its log files behind')

# 既定の上限に頼らない。既定はWord/PowerPointのCOM変換に合わせた値で、javaの実計算
# (2000ページの分割、共有フォルダー宛ての組版)に流用できるものではない。呼び出しごとに
# 用途の上限を明示させる。
_timeout_vars = ['$Script:JavaProbeTimeoutSeconds', '$Script:PdfSplitTimeoutSeconds',
                 '$Script:FinalComposeTimeoutSeconds', '$Script:PdfAnalyzeTimeoutSeconds',
                 '$Script:EdgePrintMaxTimeoutSeconds']
for needed in _timeout_vars:
    if needed + ' = ' not in server:
        raise SystemExit(f'missing native command timeout constant: {needed}')
for line_no, line in enumerate(server.splitlines(), 1):
    if 'Invoke-NativeCapture ' not in line or line.strip().startswith('#'):
        continue
    if 'function Invoke-NativeCapture' in line:
        continue
    if not any(v in line for v in _timeout_vars):
        raise SystemExit(f'Invoke-NativeCapture must be given an explicit timeout at line {line_no}')
# 時間切れと異常終了を呼び出し側が区別しないと、健全な入力に「破損」と表示してしまう。
for anchor, label in [("'PDFSplit'", 'PDF split'), ("'BatchPdfSplitter'", 'batch split')]:
    _seg = server.split(anchor, 1)[1][:1200]
    if 'timedOut' not in _seg:
        raise SystemExit(f'{label} must tell a timeout apart from a corrupt file')
# 件数で数えると、到達しないコードの分まで数に入って抜けを見逃す(実際に
# Build-FinalPdfLegacy を数えていて、利用者が通る組版経路の抜けを通してしまった)。
# 呼び出しごとに、その直後で時間切れを判定していることを見る。
for _line_no, _line in enumerate(server.splitlines(), 1):
    if 'Invoke-NativeCapture ' not in _line or _line.strip().startswith('#'):
        continue
    if 'function Invoke-NativeCapture' in _line or '$Script:JavaProbeTimeoutSeconds' in _line:
        continue
    _after = '\n'.join(server.splitlines()[_line_no - 1:_line_no + 12])
    if 'timedOut' not in _after:
        raise SystemExit(f'the caller must tell a timeout apart from a failure at line {_line_no}')
# 起動できないjavaを「使える」と診断しない。診断画面が最も頼られる場面での誤報を防ぐ。
if '$javaProbe.exitCode' not in server:
    raise SystemExit('the environment diagnosis must check the java probe exit code')

# The one workspace may restart its own stale UI process, never worker processes.
launch = (root/'app/launch.ps1').read_text(encoding='utf-8-sig')
_stale = launch.split('function Stop-StaleUiServerProcesses', 1)[1].split('\nfunction ', 1)[0]
for needed in ['-autoschedulerpath', '-renderjobpath', '-diffjobpath']:
    if needed not in _stale:
        raise SystemExit(f'stale-server cleanup must exclude workers ({needed})')
if 'Stop-StaleUiServerProcesses $server' not in launch or '$TargetMode' in _stale:
    raise SystemExit('stale-server cleanup must target the single workspace')
for needed in ['System.Threading.Mutex', '$launchMutexOwned', 'duplicate invocation will exit without opening a tab']:
    if needed not in launch:
        raise SystemExit(f'launcher single-instance guard missing: {needed}')
for needed in ['ReportBinderを準備しています', 'アプリを起動しています。', '通常より時間がかかっています。']:
    if needed not in launch:
        raise SystemExit(f'startup wait page guidance missing: {needed}')
if '準備ができたら画面を開く' in launch or 'class="actions"' in launch:
    raise SystemExit('startup wait page must not ask the user to open the app manually')
if '$readyWaitMs -ge 12000' in launch:
    raise SystemExit('delayed direct browser fallback can race the wait-page redirect and open a duplicate tab')

# Existing structure.json must never be converted to an empty workspace after a
# transient shared-folder read or parse failure.
for needed in ['function Test-StructureDocument', 'structure.json.last-good',
               'structure.json は上書きしていません', '不完全な登録情報の保存を拒否しました']:
    if needed not in server:
        raise SystemExit(f'structure fail-closed protection missing: {needed}')
_read_structure = server.split('function Read-StructureUnlocked', 1)[1].split('\nfunction ', 1)[0]
if 'Read-JsonFile $path (New-EmptyStructure' in _read_structure:
    raise SystemExit('existing structure read failures must not fall back to New-EmptyStructure')

# 2026-07-30 review fixes ------------------------------------------------------
# A lazily generated single sheet must not mark the whole diff detail as ready,
# or sheets left pending by a failed full run can never be generated again.
_diff_core = server.split('function Invoke-DiffDetailJobCore', 1)[1].split('\nfunction ', 1)[0]
if '$pendingSheets' not in _diff_core or '$failedSheets' not in _diff_core:
    raise SystemExit('diff detail status must be derived from pending and failed sheets')
if "if (Test-Path -LiteralPath $detailPath)" not in _diff_core or "if (-not [string]::IsNullOrWhiteSpace($requestedSheetKey) -and (Test-Path -LiteralPath $detailPath))" in _diff_core:
    raise SystemExit('full diff retry must reload existing detail so failed unchanged sheets remain retryable')
if "Set-NoteProperty $active 'joinedExistingDiffJob' $true" not in server:
    raise SystemExit('lazy diff retry must distinguish joining an existing job from its own failure')
for needed in ["@('pending','generating') -contains", "$sheet.status = 'failed'", "$detail.status = 'ready'", "$detail.status = 'failed'"]:
    if needed not in _diff_core:
        raise SystemExit(f'diff detail completion status check missing: {needed}')
if "$detail.status = 'ready'; $detail.message = ''; $detail.generatedAt" in _diff_core:
    raise SystemExit('diff detail must not be marked ready unconditionally')

engine = (root/'app/tools/DiffImageEngine.cs').read_text(encoding='utf-8-sig')
# Add-Type on Windows PowerShell 5.1 compiles with the C# 5 CodeDom provider.
for forbidden in ['=>', '$"', 'nameof(', '?.', 'out var ', 'using static ']:
    if forbidden in engine:
        raise SystemExit(f'DiffImageEngine.cs must stay C# 5 compatible for Add-Type: {forbidden}')
if os.name == 'nt':
    # The release runtime is Windows PowerShell 5.1. Parse every changed PowerShell
    # entry point and compile the C# diff engine instead of relying on text checks.
    ps_paths = [
        root/'app/server.ps1',
        root/'app/launch.ps1',
        root/'app/tools/package-release.ps1',
        root/'app/tools/diff-image-batch.ps1',
    ]
    quoted_paths = ','.join("'" + str(path).replace("'", "''") + "'" for path in ps_paths)
    engine_path = str(root/'app/tools/DiffImageEngine.cs').replace("'", "''")
    runtime_check = (
        "$failed=$false;"
        f"foreach($path in @({quoted_paths})){{"
        "$tokens=$null;$errors=$null;"
        "[void][System.Management.Automation.Language.Parser]::ParseFile($path,[ref]$tokens,[ref]$errors);"
        "if($errors.Count -gt 0){$errors|ForEach-Object{Write-Error ($path+': '+$_.Message)};$failed=$true}"
        "};"
        "if($failed){exit 1};"
        f"Add-Type -Path '{engine_path}' -ReferencedAssemblies @('System.Drawing')"
    )
    checked = subprocess.run(
        ['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', runtime_check],
        capture_output=True,
        text=True,
        encoding='utf-8',
        errors='replace',
    )
    if checked.returncode:
        raise SystemExit('Windows PowerShell/C# compile check failed:\n' + checked.stdout + checked.stderr)
# DrawImageUnscaled rescales by the source DPI metadata despite its name.
if 'DrawImageUnscaled(' in engine:
    raise SystemExit('page normalization must use an explicit destination rectangle, not DrawImageUnscaled')
# Change pixels within 2x padding belong to one region; without this a single edited
# number becomes one box per glyph and a shifted row produces thousands of boxes.
for needed in ['private static bool[] Dilate(', 'bool[] grouped = Dilate(candidate, width, height, padding);', 'if (!grouped[seed] || visited[seed]) continue;']:
    if needed not in engine:
        raise SystemExit(f'diff region merging missing: {needed}')
if 'MaximumRegionsPerPage' not in engine or 'pixelRegions.Count > MaximumRegionsPerPage' not in engine:
    raise SystemExit('diff engine must cap the highlighted region count per page')
# Asset names stay short: the cache path is already ~236 chars on the real share.
_engine_code = '\n'.join(l for l in engine.splitlines() if not l.strip().startswith('//'))
if '"page-' in _engine_code or '-before.png' in _engine_code or '-overlay.png' in _engine_code:
    raise SystemExit('diff asset file names must stay short for MAX_PATH')
for needed in ['string prefix = pageNumber.ToString("0000")', 'stem + "-b.png"', 'stem + "-a.png"']:
    if needed not in engine:
        raise SystemExit(f'short diff asset naming missing: {needed}')
if '$Script:DiffDetailAlgorithmVersion = 23' not in server:
    raise SystemExit('ambiguous physical page alignment changes must bump DiffDetailAlgorithmVersion to 23')
diff_batch = (root/'app/tools/diff-image-batch.ps1').read_text(encoding='utf-8-sig')
for needed in ['function Get-DiffRasterSignature', '[double]$gapCost = 0.0028', '[double]$substitutionCap = 0.005',
               '$alignmentBaseline', "'perceptual-raster-sequence-ambiguous'", 'beforePageNumber', 'afterPageNumber',
               'comparisonKind', 'mappingAmbiguous', 'mappingMessage']:
    if needed not in diff_batch:
        raise SystemExit(f'physical PDF page alignment missing: {needed}')
for needed in ['beforePageNumber = Get-IntDataProperty', 'afterPageNumber = Get-IntDataProperty', "comparisonKind = [string]", 'mappingAmbiguous = [bool]', 'mappingMessage = [string]']:
    if needed not in server:
        raise SystemExit(f'physical PDF page mapping persistence missing: {needed}')
if server.count(')).Substring(7, 16)') < 2:
    raise SystemExit('diff detail cache keys must use at least 64 bits')
if 'function Test-DiffDetailMatchesContext' not in server:
    raise SystemExit('stored diff detail identity validation is missing')
_match = server.split('function Test-DiffDetailMatchesContext', 1)[1].split('\nfunction ', 1)[0]
for needed in ['workbookId', 'scope', 'baselineSnapshotId', 'baselineVersionId', 'currentSnapshotId', 'currentVersionId']:
    if needed not in _match:
        raise SystemExit(f'diff detail identity validation missing: {needed}')
_serve_diff = server.split('function Serve-DiffPage', 1)[1].split('\nfunction ', 1)[0]
if 'Test-DiffDetailMatchesContext $detail $diffContext' not in _serve_diff:
    raise SystemExit('diff page assets must validate the stored detail identity before serving')
if "'private, max-age=31536000, immutable'" not in _serve_diff:
    raise SystemExit('immutable diff page assets must opt into browser caching')
_bytes_response = server.split('function Write-BytesResponse', 1)[1].split('\nfunction ', 1)[0]
if 'Write-TcpResponse $Context $Status $Bytes $ContentType $AllowCors $CacheControl' not in _bytes_response:
    raise SystemExit('diff asset cache policy must reach the TcpListener response path')
appjs = (root/'app/web/app.js').read_text(encoding='utf-8-sig')
diff_worker = (root/'app/web/diff-worker.js').read_text(encoding='utf-8-sig')
for needed in ["canvas.style.visibility='hidden'", 'beginDiffBrowserRender', 'task.cancel()', 'DIFF_PAGE_CACHE_LIMIT = 6', 'setDiffBrowserProgress', 'PDFを読み込んでいます']:
    if needed not in appjs:
        raise SystemExit(f'browser page-switch responsiveness missing: {needed}')
for needed in ['getImageData(0,0,width,height)', 'postMessage({id,width,height', 'diffAnalysisPending']:
    if needed not in appjs:
        raise SystemExit(f'non-blocking browser diff analysis missing: {needed}')
for needed in ["const geometry=region?.[side]||region", 'Number(geometry.x||0)', 'Number(geometry.width||0)']:
    if needed not in appjs:
        raise SystemExit(f'side-specific diff region rendering missing: {needed}')
for needed in ['mappedPage?.comparisonKind', 'mappedPage.beforePageNumber', 'mappedPage.afterPageNumber', 'mappedPage?.mappingMessage',
               'buildDocumentTextRowStructureDiffResult(documentTextPair[0],documentTextPair[1],width,height,beforePageNumber,afterPageNumber)']:
    if needed not in appjs:
        raise SystemExit(f'browser physical page mapping missing: {needed}')

# Third-party installation must stay reproducible and fail closed.
installer = (root/'app/tools/install-thirdparty.ps1').read_text(encoding='utf-8-sig')
for needed in ['2.0.37', 'Verify-HashFile', 'Verify-SriSha512', 'dist.integrity', 'binary.package.checksum', 'PreferSystemJava', 'verify-thirdparty.ps1']:
    if needed not in installer: raise SystemExit(f'third-party installer hardening missing: {needed}')
verifier = (root/'app/tools/verify-thirdparty.ps1').read_text(encoding='utf-8-sig')
for needed in ['RequirePortableJava', 'SHA-512 verified', 'verified npm package tarball', 'PdfPageAnalyzer.class']:
    if needed not in verifier: raise SystemExit(f'third-party verifier check missing: {needed}')
package_release = (root/'app/tools/package-release.ps1').read_text(encoding='utf-8-sig')
for needed in ['Invoke-ThirdPartyCheck $true', 'Assert-StagedDependencies', 'JAVA_VERSION.txt',
               'function Remove-ReleaseDevelopmentFiles', 'function Write-ReleaseManifest',
               "'release-manifest.json'", "'ReportPdfComposer$ContentSpec.class'",
               "$excludedTopLevelNames", "'tmp'"]:
    if needed not in package_release: raise SystemExit(f'release dependency gate missing: {needed}')
for needed in ['[switch]$SharedFolderOnly', 'function Remove-SharedFolderDevelopmentFiles', 'function Assert-SharedFolderLayout',
               'ReportBinder_共有フォルダー用_', "'資料をPDFにまとめる.cmd'", 'Invoke-Item -LiteralPath $sharedFolder']:
    if needed not in package_release: raise SystemExit(f'shared-folder release feature missing: {needed}')
_shared_cleanup = package_release.split('function Remove-SharedFolderDevelopmentFiles', 1)[1].split('\nfunction ', 1)[0]
for needed in ["'app\\lib\\pdfbox\\src'", "'app\\tools\\fixtures'", "'app\\tools\\selfcheck.py'",
               "'app\\tools\\package-release.ps1'", "'共有フォルダー用フォルダー作成.cmd'",
               "'app\\tools\\scale-benchmark.ps1'", "'app\\tools\\ci-selfcheck.ps1'", "'app\\tools\\history-logic-selfcheck.ps1'", "'app\\tools\\ci-requirements.txt'", "'docs\\benchmarks'"]:
    if needed not in _shared_cleanup:
        raise SystemExit(f'shared-folder cleanup omission: {needed}')
if "-IncludeJava $true" not in package_release:
    raise SystemExit('shared-folder release must always include portable Java')
_shared_release_entry = package_release.split('if ($SharedFolderOnly) {', 1)[1].split('\n}\n\nInvoke-SelfCheck', 1)[0]
if 'Invoke-SelfCheck' in _shared_release_entry:
    raise SystemExit('shared-folder creation must not run the development-tree selfcheck')
if '\nInvoke-SelfCheck\n# PDFBox and PDF.js' not in package_release:
    raise SystemExit('ZIP releases must keep the fail-closed development-tree selfcheck')
for needed in ["GetFolderPath('LocalApplicationData')", "'ReportBinder\\release'",
               'function Copy-DirectoryContents', 'function Publish-SharedFolderStage',
               "'_作成中.txt'", 'ReportBinderShared_', 'Publish-SharedFolderStage -StageRoot $stage']:
    if needed not in package_release:
        raise SystemExit(f'OneDrive-safe shared release feature missing: {needed}')
_publish_shared = package_release.split('function Publish-SharedFolderStage', 1)[1].split('\nfunction ', 1)[0]
for needed in ['Move-Item -LiteralPath $StageRoot', 'catch {', 'Copy-DirectoryContents',
               'Assert-StagedDependencies -StageRoot $TargetRoot', 'Assert-SharedFolderLayout $TargetRoot',
               'Remove-Item -LiteralPath $TargetRoot -Recurse -Force']:
    if needed not in _publish_shared:
        raise SystemExit(f'shared release publish fallback missing: {needed}')
_new_shared = package_release.split('function New-SharedFolderRelease', 1)[1].split('\nfunction ', 1)[0]
if 'Move-Item -LiteralPath $stage' in _new_shared:
    raise SystemExit('shared release must publish through the OneDrive-safe fallback helper')
# 2026-10-30 共有用フォルダー作成後に別の場所が開いていた。Write-IntegrityManifest の
# Write-Output が戻り値へ混ざってパスが配列になり、explorer へ手組みのクォートで渡していた。
_integrity_body = package_release.split('function Write-IntegrityManifest', 1)[1].split('\nfunction ', 1)[0]
if 'Write-Output' in _integrity_body:
    raise SystemExit('Write-IntegrityManifest must not emit to the pipeline (it pollutes the release path return value)')
for needed in ['[void](Write-IntegrityManifest $stage)', '[void](Copy-ReleaseSource $stage)',
               '[void](Assert-SharedFolderLayout $stage)', 'if ($published -ne $target)', 'return $target']:
    if needed not in _new_shared:
        raise SystemExit(f'shared release must return only the created folder path: {needed}')
if 'return [string]$TargetRoot' not in _publish_shared:
    raise SystemExit('Publish-SharedFolderStage must return only the created folder path')
if 'explorer.exe' in _shared_release_entry or '-ArgumentList' in _shared_release_entry:
    raise SystemExit('shared release must not hand-quote the folder path to explorer.exe')
for needed in ['if (-not $NoOpen)', 'Test-Path -LiteralPath $sharedFolder -PathType Container',
               'Invoke-Item -LiteralPath $sharedFolder', 'Write-Warning']:
    if needed not in _shared_release_entry:
        raise SystemExit(f'shared release must open the created folder safely: {needed}')
if _shared_release_entry.index('-PathType Container') > _shared_release_entry.index('Invoke-Item -LiteralPath'):
    raise SystemExit('shared release must check the folder exists before opening it')
if 'app/thirdparty-cache/' not in (root/'.gitignore').read_text(encoding='utf-8'):
    raise SystemExit('third-party cache must be ignored by git')

# V5.1: history comparison must be a first-class destination and list actions must be visible before the list.
for needed in ['data-view-nav="history"', 'data-view-panel="history"', '<h2>変更履歴・差分</h2>', '比較する原稿', 'class="list-action-bar contextual-action-bar"']:
    if needed not in html: raise SystemExit(f'history/list action UX missing: {needed}')
if html.index('id="register-selected-btn"') > html.index('id="file-list"'):
    raise SystemExit('unregistered Excel actions must appear before the file list')
if "history: '変更履歴・差分'" not in appjs or "activeView === 'history'" not in appjs:
    raise SystemExit('history navigation is not wired')

# Final PDF names must use the selected category, not a category inherited from an Excel file name.
for needed in ['function Get-CategoryProjectId', 'Resolve-OutputFileNamePattern', '$outputName = [string]$snapshotBefore.outputFileName', '$outName = [string]$snapshots[$v].outputFileName']:
    if needed not in server: raise SystemExit(f'category-aware final filename missing: {needed}')
if '$outName=Get-OutputFileName $Volume $projectId;' in server:
    raise SystemExit('legacy final output still omits category')

# V5.2/V5.4: stable visual hashes plus browser-side PDF rendering and diff analysis.
for needed in [
    '$Script:VisualHashProfileVersion = 3',
    '$Script:VisualHashDpi = 120',
    'function Test-SheetVisualEquivalent',
    '$Script:DiffDetailAlgorithmVersion = 23',
]:
    if needed not in server:
        raise SystemExit(f'comparison tolerance/browser setting missing: {needed}')
diff_engine = (root/'app/tools/DiffImageEngine.cs').read_text(encoding='utf-8-sig')
for needed in [
    'MaximumModifiedLabelsPerPage = 12',
    'FindBestOffset',
    'MergeNearbyRegions',
    'SaveBaseImage',
    'sparseFullPage',
    'changedIntegral',
    'Parallel.For',
    'MeanAbsoluteByteDistance',
    'FindRoot',
    'MaximumRegionsPerPage * 3',
]:
    if needed not in diff_engine:
        raise SystemExit(f'diff-region noise control missing: {needed}')
analyzer = (root/'app/lib/pdfbox/src/PdfPageAnalyzer.java').read_text(encoding='utf-8-sig')
for needed in ['ANALYZER_VERSION = 2', 'pageHashes', 'normalizedPixelHash', 'pagePerceptualHashes', 'perceptualHash']:
    if needed not in analyzer:
        raise SystemExit(f'perceptual visual hash missing: {needed}')
_visual_equivalence = server.split('function Test-SheetVisualEquivalent', 1)[1].split('\nfunction ', 1)[0]
for needed in ["Get-DataProperty $Before 'pageHashes'", "Get-DataProperty $After 'pageHashes'",
               'Legacy records without normalized page hashes retain the perceptual fallback']:
    if needed not in _visual_equivalence:
        raise SystemExit(f'exact page-hash comparison priority missing: {needed}')
if _visual_equivalence.index("Get-DataProperty $Before 'pageHashes'") > _visual_equivalence.index('Get-HexHammingRatio'):
    raise SystemExit('exact page hashes must be authoritative before the legacy perceptual fallback')

# V5.3: all changed sheets share one bounded-concurrency Java raster job,
# and region decoration is drawn from JSON instead of four PNG layers per page.
batch_script = (root/'app/tools/diff-image-batch.ps1').read_text(encoding='utf-8-sig')
for needed in ['PdfBatchRasterizer', 'ProcessorCount', 'ReportBinderDiffEngine', 'items = @($results)', 'rasterMs', 'analysisMs']:
    if needed not in batch_script:
        raise SystemExit(f'batched diff rasterization missing: {needed}')
for needed in ['Get-CachedRasterPages', 'cacheHitSides', '$needsRaster', 'beforePersistent', 'afterPersistent']:
    if needed not in batch_script:
        raise SystemExit(f'persistent render-raster reuse missing: {needed}')
for needed in ['ReportBinderDiffBatchPageRequest', 'ComparePages(', 'analysisThreads', 'analyzedPages']:
    if needed not in batch_script:
        raise SystemExit(f'parallel diff analysis missing: {needed}')
for needed in ['unchangedPageNumbers', "if ($pageKind -eq 'unchanged')", "'exact-raster-sequence'", 'unchangedPagesSkipped', 'fullyAnalyzedPages']:
    if needed not in batch_script:
        raise SystemExit(f'exact-page diff fast path missing from batch script: {needed}')
for needed in ['BuildSimplePage', 'forcedKind == "unchanged"', 'TryGetImageSize']:
    if needed not in diff_engine:
        raise SystemExit(f'non-analysis diff fast path missing from engine: {needed}')
_diff_skeleton = server.split('function New-DiffDetailSkeleton', 1)[1].split('\nfunction ', 1)[0]
for needed in ['pageHashes', 'Normalize-FileHash', 'unchangedPageNumbers', "status = 'ready'"]:
    if needed not in _diff_skeleton:
        raise SystemExit(f'exact page hash/browser propagation missing: {needed}')
_diff_core = server.split('function Invoke-DiffDetailJobCore', 1)[1].split('\nfunction ', 1)[0]
for needed in ['$preferredIndex', '$workIndexes += $preferredIndex', '1ジョブにつき1シートだけ処理する']:
    if needed not in _diff_core:
        raise SystemExit(f'one-sheet lazy generation missing: {needed}')
if "$sheetKind -ne 'unchanged' -or $sheetStatus -eq 'failed'" in _diff_core:
    raise SystemExit('diff job must not eagerly queue every changed sheet')
for needed in ['ensureDiffPdfJs', 'renderDiffPdfPage',
               'analyzeDiffCanvases', 'buildDiffBrowserPage', 'clearDiffBrowserResources',
               'fetchDiffDetailResponse', 'prefetchAutomaticDiffDetail',
               'disableRange:false', 'disableStream:false', 'clearDiffBrowserResources(true)']:
    if needed not in appjs:
        raise SystemExit(f'browser on-demand PDF comparison missing: {needed}')
_open_diff = appjs.split('async function openDiffDetail', 1)[1].split('\nfunction ', 1)[0]
if 'ensureDiffPdfJs' not in _open_diff:
    raise SystemExit('initial comparison open must warm PDF.js in parallel with metadata loading')
for forbidden in ['renderDiffRasterPage', 'renderDiffSourcePage', "'/api/history/render-page'"]:
    if forbidden in appjs:
        raise SystemExit(f'saved raster browser path must be removed: {forbidden}')
if "path -eq '/api/history/render-page'" in server or 'function Serve-HistoryRasterPage' in server:
    raise SystemExit('saved raster server endpoint must be removed')
_fetch_pdf = appjs.split('async function fetchDiffPdfDocument', 1)[1].split('\nfunction ', 1)[0]
for forbidden in ["cache:'no-store'", 'arrayBuffer()']:
    if forbidden in _fetch_pdf:
        raise SystemExit(f'PDF fetch must stream and remain browser-cacheable: {forbidden}')
for forbidden in ['prepareDiffDetail(', 'diffPrepareRequestBody(', 'diffAssetUrl(', 'setDiffImage(']:
    if forbidden in appjs:
        raise SystemExit(f'legacy server-image comparison remains in browser: {forbidden}')
batch_java = (root/'app/lib/pdfbox/src/PdfBatchRasterizer.java').read_text(encoding='utf-8-sig')
for needed in ['newFixedThreadPool', 'Math.min(4', 'renderSafely', 'ImageIO.write']:
    if needed not in batch_java:
        raise SystemExit(f'bounded parallel PDF rasterizer missing: {needed}')
for needed in ['function Invoke-DiffImageBatchGeneration', '$batchRequest', '$batchResultMap',
               '新旧PDFをまとめて画像化・解析しています']:
    if needed not in server:
        raise SystemExit(f'diff job does not use the batch path: {needed}')
for needed in ['function Get-RenderRasterSheetDir', 'rasterDirectory', 'beforeRasterDirectory', 'afterRasterDirectory']:
    if needed not in server:
        raise SystemExit(f'render-time raster cache wiring missing: {needed}')
for needed in ['copyBefore', 'copyAfter', 'reusedRasterPageAssets']:
    if needed not in batch_script:
        raise SystemExit(f'comparison PNG copy avoidance missing from batch script: {needed}')
for needed in ['public bool copyBefore', 'PrepareBaseAsset', 'return "render.png"', 'if (copyBefore)']:
    if needed not in diff_engine:
        raise SystemExit(f'comparison PNG copy avoidance missing from engine: {needed}')
_serve_diff = server.split('function Serve-DiffPage', 1)[1].split('\nfunction ', 1)[0]
for needed in ["fileName -eq 'render.png'", 'Get-RenderRasterSheetDir', "'page-{0:0000}.png'"]:
    if needed not in _serve_diff:
        raise SystemExit(f'direct render-raster serving missing: {needed}')
for needed in ['id="diff-before-regions"', 'id="diff-after-regions"', 'canvas id="diff-before-base"', 'canvas id="diff-after-base"', 'id="diff-export-summary"', 'id="final-preflight-summary"', 'id="final-preflight-list"', 'id="final-preflight-refresh"', 'id="app-exit-button"', 'id="change-source-folder-btn"', 'id="shutdown-screen"', 'id="main-content"', 'id="page-volume-tabs"', 'id="source-next-action"', 'id="app-loading-screen"', 'id="error-actions"', 'id="error-close"', 'app.js?v=20261030_v234', 'style.css?v=20261030_v141']:
    if needed not in html:
        raise SystemExit(f'browser canvas diff markup/cache version missing: {needed}')
for needed in ['function renderDiffRegionLayer', "document.createElement('span')", 'diff-region-layer',
               'function buildDiffSummaryCsv', 'function exportDiffSummary', "text/csv;charset=utf-8"]:
    if needed not in appjs:
        raise SystemExit(f'browser region rendering missing: {needed}')
compare_page = diff_engine.split('public static ReportBinderDiffPage ComparePage', 1)[1]
if 'SaveLayerImages(' in compare_page:
    raise SystemExit('ComparePage must not encode full-page mask/overlay PNGs')
with zipfile.ZipFile(root/'app/lib/pdfbox/ReportPdfComposer.jar') as zf:
    if 'PdfBatchRasterizer.class' not in set(zf.namelist()):
        raise SystemExit('ReportPdfComposer.jar must contain PdfBatchRasterizer.class')

composer_source = (root/'app/lib/pdfbox/src/ReportPdfComposer.java').read_text(encoding='utf-8')
for needed in ['Map<String, PDDocument> sourceDocuments', 'out.save(outFile)', 'for (PDDocument src : sourceDocuments.values())']:
    if needed not in composer_source:
        raise SystemExit(f'composer source-document lifetime regression: {needed}')
if composer_source.index('out.save(outFile)') > composer_source.index('for (PDDocument src : sourceDocuments.values())'):
    raise SystemExit('composer must save the destination before closing imported source documents')

# 2026-07-31 comparison/final-output pipeline fixes ---------------------------
_render_job = server.split('function Invoke-RenderJobFromFile', 1)[1].split('\nfunction ', 1)[0]
if _render_job.index("$status.status = 'analyzing'") > _render_job.index('Invoke-PostRenderAnalysis'):
    raise SystemExit('render job must announce comparison analysis before running deferred analysis')
if _render_job.rindex("$status.status = 'completed'") < _render_job.rindex('Invoke-PostRenderAnalysis'):
    raise SystemExit('render job must not announce completion before comparison analysis is saved')
for needed in ['$renderLoopSucceeded', '比較情報を準備しています']:
    if needed not in _render_job:
        raise SystemExit(f'render comparison handoff is missing: {needed}')
_capture_input = server.split('function Capture-RenderInput', 1)[1].split('\nfunction ', 1)[0]
_render_workbook = server.split('function Render-Workbook', 1)[1].split('\nfunction ', 1)[0]
if 'verified = $true' not in _capture_input or '$inputHashVerified' not in _render_workbook:
    raise SystemExit('verified render input hash reuse is missing')
_post_analysis = server.split('function Invoke-PostRenderAnalysis', 1)[1].split('\nfunction ', 1)[0]
if '$pdf -and $name -and (Test-Path' in _post_analysis:
    raise SystemExit('post-render analysis must not repeat one SMB stat per rendered sheet')
_final_build = server.split('function Invoke-FinalBuildTransaction', 1)[1].split('\nfunction ', 1)[0]
for forbidden in ['Scan-Updates $Language', '$ready = Get-FinalBuildReadiness']:
    if forbidden in _final_build:
        raise SystemExit(f'final build still contains redundant shared-folder work: {forbidden}')
for needed in ['Assert-FinalBuildSourcesUnchanged $snapshots $targets',
               '$initialSnapshots = Update-StructureLocked',
               '[IO.Path]::GetTempPath()']:
    if needed not in _final_build:
        raise SystemExit(f'optimized final build path is missing: {needed}')
if 'function Assert-FinalBuildSourcesUnchanged' not in server:
    raise SystemExit('targeted final-build Excel metadata validation is missing')
if 'signal: options.signal' not in appjs or 'DIFF_DETAIL_TIMEOUT_MS = 15000' not in appjs:
    raise SystemExit('comparison metadata request timeout is missing')
_fetch_detail = appjs.split('async function fetchDiffDetailResponse', 1)[1].split('\nfunction ', 1)[0]
for needed in ['new AbortController()', 'attempt<2', 'diffDetailResponseCache.delete(key)']:
    if needed not in _fetch_detail:
        raise SystemExit(f'comparison metadata retry/recovery is missing: {needed}')
if 'app.js?v=20261030_v234' not in html:
    raise SystemExit('comparison request fix must bump the app cache version')

# 2026-07-31 history selection rendering fixes -------------------------------
_history_loader = appjs.split('async function loadSnapshotHistory', 1)[1].split('\nasync function ', 1)[0]
for needed in ['snapshotHistoryLoadSerial', 'fetchSnapshotHistoryList', 'requestSerial!==snapshotHistoryLoadSerial']:
    if needed not in _history_loader:
        raise SystemExit(f'history response race guard is missing: {needed}')
_fetch_snapshots = appjs.split('async function fetchSnapshotHistoryList', 1)[1].split('\nfunction ', 1)[0]
for needed in ['snapshotHistoryResponseCache', 'snapshotHistoryRequestCache', 'if(!promise)']:
    if needed not in _fetch_snapshots:
        raise SystemExit(f'history request cache/deduplication is missing: {needed}')
if 'if(!promise||force)' in _fetch_snapshots:
    raise SystemExit('forced history refresh must join an identical in-flight request')
_set_view = appjs.split('function setActiveView', 1)[1].split('\nfunction ', 1)[0]
for needed in ['viewChanged', '!historyPanelsInitialized', 'options.reloadPanels']:
    if needed not in _set_view:
        raise SystemExit(f'history tab side-effect guard is missing: {needed}')
_swap_part = _history_loader.split("const swap=$('snap-swap-btn')", 1)[1].split("const db=$('snap-diff-btn')", 1)[0]
if 'loadSnapshotHistory' in _swap_part or 'syncSnapshotHistorySelectionInputs' not in _swap_part:
    raise SystemExit('snapshot swap must update controls without refetching or rebuilding the table')
if 'function Update-SnapshotSummaryCacheEntry' not in server or 'function Get-SnapshotSummaryEntry' not in server:
    raise SystemExit('incremental snapshot summary cache update is missing')
_publish_cache = server.split('function Publish-LatestComparisonCaches', 1)[1].split('\nfunction ', 1)[0]
if 'Update-SnapshotSummaryCacheEntry' not in _publish_cache or 'Clear-SnapshotSummaryCache' in _publish_cache:
    raise SystemExit('render completion must keep the snapshot summary cache warm')
if 'app.js?v=20261030_v234' not in html:
    raise SystemExit('history rendering fix must bump the app cache version')

# 2026-08-01 per-user local runtime/project architecture ----------------------
runtime_info=json.loads((root/'app/runtime-version.json').read_text(encoding='utf-8'))
runtime_version=str(runtime_info.get('version',''))
if not re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9._-]{0,63}', runtime_version):
    raise SystemExit('runtime version must be a safe immutable directory name')
# 資料をPDFにまとめる.cmd は -LocalRuntime なしで launch.ps1 を呼ぶため、
# LOCALAPPDATA 配下の runtime/versions/<version> のコピーを再利用する。
# app/web だけ直して runtime-version.json を据え置くと、利用者には古い画面が
# 出続ける。両者の日付が一致していることを機械で担保する。
_runtime_date=re.fullmatch(r'(\d{4})\.(\d{2})\.(\d{2})\.\d+', runtime_version)
_asset_date=re.search(r'app\.js\?v=(\d{8})_', html)
if _runtime_date and _asset_date:
    if ''.join(_runtime_date.groups()) != _asset_date.group(1):
        raise SystemExit(
            'runtime version date %s must match the app.js cache-buster date %s; '
            'bumping app/web without bumping app/runtime-version.json ships a stale UI '
            'to anyone launching from 資料をPDFにまとめる.cmd'
            % (''.join(_runtime_date.groups()), _asset_date.group(1)))
launch=(root/'app/launch.ps1').read_text(encoding='utf-8-sig')
for needed in ['[switch]$LocalRuntime', "'runtime\\versions'", 'installed.json',
               '$script:SharedAppRoot', 'runtimeVersion']:
    if needed not in launch:
        raise SystemExit(f'local runtime bootstrap is missing: {needed}')
for needed in ['startup-workspace-', 'ReportBinder-workspace.url', 'ReportBinder.Launch.$appRootKey.workspace']:
    if needed not in launch:
        raise SystemExit(f'single-workspace launcher is missing: {needed}')
if '-Mode $Mode' in launch or '[string]$Mode' in launch:
    raise SystemExit('launcher must not expose or forward a language mode')
_workspace_path = server.split('function Get-WorkspacePath',1)[1].split('\nfunction ',1)[0]
if "Join-Path $resolvedDataDir 'workspace'" not in _workspace_path:
    raise SystemExit('all document packs must use the single workspace directory')
if 'Join-Path $resolvedDataDir $Language' in _workspace_path:
    raise SystemExit('language-specific workspace storage must stay removed')
for obsolete in ['includeCover','includeToc','includeSectionDividers','template-include-toc']:
    if obsolete in (server + html + appjs):
        raise SystemExit(f'generated front-matter setting must stay removed: {obsolete}')
composer_source=(root/'app/lib/pdfbox/src/ReportPdfComposer.java').read_text(encoding='utf-8')
for obsolete in ['includeCover','includeToc','includeSectionDividers','drawGeneratedPage']:
    if obsolete in composer_source:
        raise SystemExit(f'composer must use registered source pages only: {obsolete}')
for needed in ['function Get-LocalProjectKey', '$Script:LocalProjectsRoot',
               "dataDir = (Join-Path $projectRoot 'data')",
               "outputDir = (Join-Path $projectRoot 'output')",
               'function Initialize-LocalProjectConfig',
               'function Initialize-CleanLocalProject',
               'function Move-IncompleteLocalProjectPath']:
    if needed not in server:
        raise SystemExit(f'per-user local project storage is missing: {needed}')
_clean_project = server.split('function Initialize-CleanLocalProject',1)[1].split('\nfunction ',1)[0]
for needed in ["initializationMode = 'clean'", 'legacySharedImport = $false',
               "reason = 'clean-start'", 'Move-IncompleteLocalProjectPath $targetData',
               'Move-IncompleteLocalProjectPath $targetOutput',
               "'Local\\ReportBinder.ProjectMigration.'", 'Write-JsonFile $marker']:
    if needed not in _clean_project:
        raise SystemExit(f'clean local project initialization missing: {needed}')
if 'Test-Path -LiteralPath $submissionDir' in _clean_project:
    raise SystemExit('clean local initialization must not stat the shared submission folder')
_quarantine_local = server.split('function Move-IncompleteLocalProjectPath',1)[1].split('\nfunction ',1)[0]
for needed in ["'.preclean-' + $Kind", 'Move-Item -LiteralPath $Path -Destination $backup',
               'Get-ChildItem -LiteralPath $Path -Force']:
    if needed not in _quarantine_local:
        raise SystemExit(f'incomplete local project quarantine missing: {needed}')
for forbidden in ['function Invoke-LegacyProjectMigration', 'function Copy-DirectoryContents',
                  'function New-LegacyMigrationStagePath', 'function Update-MigratedOutputPaths',
                  "Join-Path $submissionDir '_reportbinder'", "Join-Path $submissionDir '出力'"]:
    if forbidden in server:
        raise SystemExit(f'legacy shared-folder import must stay removed: {forbidden}')
if server.count('Initialize-CleanLocalProject') != 5:
    raise SystemExit('all startup and folder-selection paths must use clean local initialization')
_default_paths = server.split('function Get-DefaultChildPaths',1)[1].split('\nfunction ',1)[0]
for forbidden in ["Join-Path $trimmed '_reportbinder'", "Join-Path $trimmed '出力'"]:
    if forbidden in _default_paths:
        raise SystemExit(f'shared folder is still the default working storage: {forbidden}')
_publish = server.split('function Publish-DocumentPackPdfToSharedLocked',1)[1].split('\nfunction ',1)[0]
for needed in ['Get-SafePublishUserName', "Get-Date -Format 'MMdd_HHmmss'",
               'Get-SafePublishPackName',
               '$baseFolderName = "{0}_{1}" -f $stamp, $packName',
               "'.publishing-' + $userName", 'publishedBy = $userName', 'userName = $userName',
               '$fileName = [IO.Path]::GetFileName($sourceFull)', "'.publishing-'",
               'Move-Item -LiteralPath $stagingDir -Destination $publishDir',
               "$ready.displayState -ne 'built'"]:
    if needed not in _publish:
        raise SystemExit(f'safe shared publishing is missing: {needed}')
# 作業用フォルダーの隠し属性は改名しても残る。改名の後に発行フォルダーと中のPDFから外す。
_move_at = _publish.find('Move-Item -LiteralPath $stagingDir -Destination $publishDir')
_unhide_at = _publish.find('Clear-PublishHiddenAttribute $_', _move_at)
if _move_at < 0 or _unhide_at < 0 or 'Clear-PublishHiddenAttribute $stagedPdf' not in _publish:
    raise SystemExit('the published folder and PDFs must not keep the staging hidden attribute')
for forbidden in ["Join-Path ([string]$paths.submissionDir) '共有発行'",
                  "Get-Date -Format 'yyyyMMdd_HHmmss'",
                  # 発行フォルダー名にユーザー名を入れない（誰が発行したかは publishedBy と履歴に残す）。
                  '"{0}_{1}_{2}" -f $stamp, $packName, $userName',
                  '$fileName = "{0}_{1}_{2}.pdf"']:
    if forbidden in _publish:
        raise SystemExit(f'obsolete shared publish layout remains: {forbidden}')
for needed in ["'/api/final/publish'", "'/api/v2/outputs/publish'", 'data-final-publish',
               "publishable=available&&String(r.displayState||'')==='built'"]:
    if needed not in (server + html + appjs):
        raise SystemExit(f'shared publish UI/API is missing: {needed}')
# 本体・補足を別々にしかコピーできないと、共有側に発行フォルダーが出力先の数だけでき、
# 受け取る側が組み合わせを取り違える。まとめてコピーは1つの発行フォルダーへ全冊を入れ、
# 1冊でも最新でなければ何もコピーしない。
if '[string[]]$Volumes' not in _publish or not re.search(r'foreach \(\$entry in \$entries\) \{\s*\$stagedPdf = Join-Path \$stagingDir', _publish):
    raise SystemExit('shared publishing must copy every requested PDF into one publish folder')
if _publish.count('Move-Item -LiteralPath $stagingDir -Destination $publishDir') != 1:
    raise SystemExit('shared publishing must switch the staged folder into place exactly once')
_publish_all = server.split('function Publish-DocumentPackAllPdfsToShared',1)[1].split('\nfunction ',1)[0] if 'function Publish-DocumentPackAllPdfsToShared' in server else ''
if 'Get-PackTargetIds' not in _publish_all or 'Publish-DocumentPackPdfToShared $Language $volumes' not in _publish_all:
    raise SystemExit('publish-all must collect every target with pages and publish them together')
# 変更点の下準備: 「前回コピーした版」を後から引けるよう、発行ごとに buildId と sha256 を
# 出力先ごとの発行記録に残す。Write-HistoryEvent は何も書かない（履歴タイムラインは廃止）ので、
# final.published のイベントに足すだけでは残らない。振る舞いは output-publish-selfcheck.ps1 が見る。
for needed in ['buildId = [string]$entry.buildId', 'sha256 = [string]$entry.sha256',
               "Write-PublishRecord $Language $packId ([string]$entry.volume) $publishedEvent"]:
    if needed not in _publish:
        raise SystemExit(f'shared publishing must record which output was copied: {needed}')
def _publish_server_function(name):
    if f'function {name}(' not in server: raise SystemExit(f'server function is missing: {name}')
    return server.split(f'function {name}(',1)[1].split('\nfunction ',1)[0]
_last_published = _publish_server_function('Get-LastPublishedBuildId')
if 'Get-PublishRecords' not in _last_published or 'Get-HistoryTimeline' in _last_published:
    raise SystemExit('the last published build must come from the publish records, not the (unwritten) history timeline')
if "'exports\\publish-records'" not in _publish_server_function('Get-PublishRecordDir'):
    raise SystemExit('publish records must stay outside the archive tree')
_archive_record = _publish_server_function('Get-FinalArchiveRecord')
for needed in ['Assert-SafeStorageSegment $BuildId', 'Assert-SafeStorageSegment $Volume', "'sha256.txt'", 'New-Sha256 $pdfPath']:
    if needed not in _archive_record:
        raise SystemExit(f'Get-FinalArchiveRecord must refuse unsafe ids and swapped PDFs: {needed}')
# 覚えたハッシュはサイズ・更新日時で引くので、それを揃えたすり替えを見逃す。
if 'Get-Sha256Reusing' in _archive_record:
    raise SystemExit('Get-FinalArchiveRecord must hash the archived PDF every time')
_archive_list = _publish_server_function('Get-FinalArchives')
for needed in ['isLastPublished =', 'isCurrent =', 'hasPageMap =', 'publishedAt =', 'folderName =', 'Get-OutputPdfIntegrityProblem']:
    if needed not in _archive_list:
        raise SystemExit(f'the archive list must say which output is current and which was copied: {needed}')
# 一式の変更点（GET /api/v2/outputs/changes）。振る舞いは pack-change-selfcheck.ps1 が見る。
# ここでは、対応付けがファイルを読まない純粋な関数であること、頁・左右をアーカイブの記録から
# 取り数え直さないこと（見開きの契約）、既定の組み合わせが発行の記録を使うことを見る。
if "$path -eq '/api/v2/outputs/changes'" not in server or 'Get-PackChangeSummary $language' not in server:
    raise SystemExit('GET /api/v2/outputs/changes must be routed to Get-PackChangeSummary')
_pack_compare = _publish_server_function('Compare-PackArchivePageMaps')
for forbidden in ['Read-JsonFile', 'Get-VisualHashes', 'Test-Path', 'Get-Structure', 'Write-JsonFile', '% 2', '%2']:
    if forbidden in _pack_compare:
        raise SystemExit(f'Compare-PackArchivePageMaps must stay a pure function that never decides sides itself: {forbidden}')
for needed in ['Get-PackChangeItemKey', "'side'", "'moved'", 'shiftOnly', 'partCountChanged', 'Get-PackChangePageHash', '$hasSides']:
    if needed not in _pack_compare:
        raise SystemExit(f'Compare-PackArchivePageMaps lost part of the page matching: {needed}')
_pack_map = _publish_server_function('Get-PackArchivePageMap')
if "'physicalPages'" not in _pack_map or "side = ''" not in _pack_map or '%' in _pack_map:
    raise SystemExit('old archives without physicalPages must leave sides empty, never infer them')
if 'outputPageNumber' in _publish_server_function('Get-PackChangeItemKey').split("return ('output:'", 1)[0]:
    raise SystemExit('pages must be matched by item, not by output page number')
_pack_pair = _publish_server_function('Resolve-PackChangePair')
for needed in ['Get-LastPublishedBuildId', 'Get-FinalArchives', "'isCurrent'", 'Get-PublishRecords', 'Assert-SafeStorageSegment $fromRequested', 'Assert-SafeStorageSegment $toRequested', '[ArgumentException]::new']:
    if needed not in _pack_pair:
        raise SystemExit(f'the default comparison pair must come from the publish records and the current output: {needed}')
if 'Get-HistoryTimeline' in _pack_pair:
    raise SystemExit('the default comparison pair must not read the (unwritten) history timeline')
_pack_summary = _publish_server_function('Get-PackChangeSummary')
for needed in ['Get-FinalArchiveRecord', 'Compare-PackArchivePageMaps', 'Get-PackChangeVisualHashes', "'summary.json'", "'complete'", 'PackChangeAlgorithmVersion', "'unsupported'"]:
    if needed not in _pack_summary:
        raise SystemExit(f'the pack change summary is missing a safeguard: {needed}')
if "'exports\\change-reports'" not in _publish_server_function('Get-PackChangeReportDir'):
    raise SystemExit('pack change results must be kept under exports\\change-reports')
# H-1: 出力先パスの重なりの検査そのものは output-publish-selfcheck.ps1 が振る舞いで見る。
# ここでは、組版（Java）より前に両方の出力経路から呼ばれていることを見る。
for _fn in ['function Build-DocumentPackPdf', 'function Invoke-FinalBuildTransaction']:
    _body = server.split(_fn,1)[1].split('\nfunction ',1)[0]
    _guard = _body.find('Assert-PackOutputPathsDistinct')
    if _guard < 0 or _guard > _body.find('Resolve-JavaExe'):
        raise SystemExit(f'{_fn} must reject overlapping output paths before composing the PDF')
if 'Output and shared-copy regression' not in _fast:
    raise SystemExit('the fast gate must run the output and shared-copy regression')
for needed in ["'/api/v2/outputs/publish-all'", 'Publish-DocumentPackAllPdfsToShared $language']:
    if needed not in server:
        raise SystemExit(f'publish-all API route is missing: {needed}')
for needed in ['id="publish-all-btn"', '提出用PDFをまとめて共有用フォルダーにコピー']:
    if needed not in html:
        raise SystemExit(f'publish-all button is missing: {needed}')
for needed in ["api('/api/v2/outputs/publish-all'", "bind('publish-all-btn','click'",
               "withPages.every(r=>!!(r.outputPdf&&r.outputPdfExists)&&String(r.displayState||'')==='built')"]:
    if needed not in appjs:
        raise SystemExit(f'publish-all UI wiring is missing: {needed}')
# 出力したPDFは別タブで見られるだけでは持ち出せない。保存先そのものと、そこを開く
# 手段を画面に出す。ここが無いと、添付も共有フォルダーへのコピーもできない。
for needed in ["'/api/v2/outputs/reveal'", 'function Resolve-OutputPdfForReveal', 'function Open-OutputPdfLocation',
               'data-final-reveal', 'data-final-path', 'async function revealFinalVolume']:
    if needed not in (server + html + appjs):
        raise SystemExit(f'the way to reach the produced PDF on disk is missing: {needed}')
# 控えの作成に失敗しても、出力の元になった版を守る pin だけは作る。pin が無い版は
# Invoke-InputHistoryCleanup が保持期間の猶予なしに消してよい対象として扱う。
if 'function Set-FinalPdfSnapshotPins' not in server:
    raise SystemExit('the snapshot pins must be separable from the archive')
_arch_catch = server.split('New-FinalArchive $Language ([string]$scope.packId)', 1)[1][:1400]
for needed in ['Set-FinalPdfSnapshotPins', "'final.archive.failed'"]:
    if needed not in _arch_catch:
        raise SystemExit(f'a failed archive must not silently drop the protection or the record: {needed}')
if 'archiveError' not in appjs:
    raise SystemExit('a failed archive must be shown to the person who pressed the button')
_reveal = server.split('function Resolve-OutputPdfForReveal', 1)[1].split('\nfunction ', 1)[0]
if 'StartsWith($root' not in _reveal:
    raise SystemExit('reveal must refuse paths outside the output folder')
# 実測: `/select` 直後のカンマを空白にすると窓が出ない。パスを引用しないと、カンマを
# 含むファイル名(出力名は利用者が編集できるパターン由来)で窓が出ない。
if """'/select,"' + $FullPath + '"'""" not in server:
    raise SystemExit('reveal needs the comma after /select and the path quoted, or Explorer opens nothing')
# 保存先は省略せず全体を出す。省略するとどのフォルダーか分からないままになる。
if 'word-break:break-all' not in css.split('.final-path-value', 1)[1].split('}', 1)[0]:
    raise SystemExit('the saved location must wrap instead of being truncated')
for needed in ["'/api/v2/layout/snapshots'", "'/api/v2/layout/restore/preview'", "'/api/v2/layout/restore'",
               'function Get-LayoutScopeInfo', 'Test-WorkbookPack $wb[0] ([string]$scope.packId)',
               'layoutSnapshotId=$layoutSnapshotId', 'id="page-layout-revisions-btn"',
               'id="page-layout-revisions-modal"', "custom?'/api/v2/layout/restore/preview'"]:
    if needed not in (server + html + appjs):
        raise SystemExit(f'pack-scoped layout history is missing: {needed}')
_layout_restore = server.split('function Restore-LayoutSnapshot', 1)[1].split('\nfunction ', 1)[0]
for needed in ["Set-NoteProperty $p 'pageRange'", '$workbookIds.ContainsKey',
               'Get-NormalizedLayoutSnapshotPages', "Save-LayoutSnapshot $Language ([string]$lockedScope.packId) 'pre-restore' $st",
               'invalidVolumePageCount']:
    if needed not in _layout_restore:
        raise SystemExit(f'pack-scoped layout restore invariant is missing: {needed}')
for needed in ['function ConvertTo-NormalizedPackTemplate', 'function Save-PackTemplate',
               'function Remove-PackTemplate', 'function New-PackTemplateSnapshot',
               'function Get-PackEffectiveTemplate', "'/api/v2/pack-templates'",
               "code='required-source-missing'", "'required-source-stale'",
               "'required-source-failed'", 'Get-NewItemTargetId']:
    if needed not in server:
        raise SystemExit(f'user template workflow is missing: {needed}')
for needed in ['id="manage-pack-templates-btn"', 'id="template-manager-modal"',
               'id="template-new-destination"', 'data-source-default-target',
               'function openTemplateManager', 'function submitTemplateManager']:
    if needed not in (html + appjs):
        raise SystemExit(f'user template UI is missing: {needed}')

# 2026-08-03 two-axis comparison and quiet startup --------------------------
# ここには `runtime_version != '2026.08.10.4'` が置かれていた。「版番号を上げよ」と
# 書いてありながら、実際には版番号をその値に固定する検査で、上げたときだけ落ちる。
# 上げ忘れは素通りするため、配布対象を変えた #59 #60 を通してしまい、既に同じ版を
# 持つPCへ修正が届かない状態になっていた。
# 上げ忘れの判定には基準との差分が要るので ci-selfcheck.ps1 側に置いた。ここでは
# その門と、門が働く前提が消えていないことだけを見る。
if 'function Assert-RuntimeVersionBumped' not in ci_selfcheck:
    raise SystemExit('ci-selfcheck.ps1 must keep the runtime version bump gate')
if ci_selfcheck.count('Assert-RuntimeVersionBumped') < 2:
    raise SystemExit('the runtime version bump gate must be called, not only defined')
# 除外一覧を写しで持つと片方だけ直されてずれる。門は package-release.ps1 から読む。
if 'function Get-ReleaseExcludedPaths' not in ci_selfcheck or 'Remove-ReleaseDevelopmentFiles' not in ci_selfcheck:
    raise SystemExit('the bump gate must read the exclusion list from package-release.ps1')
# 履歴が浅いと門は基準を解決できず、SKIPPED のまま通る。fast-gate だけ全履歴を取る。
_fast_gate_job = ci_workflow.split('fast-gate:', 1)[1].split('full-suite:', 1)[0]
if 'fetch-depth: 0' not in _fast_gate_job:
    raise SystemExit('fast-gate must check out full history, or the bump gate silently skips')
# 成果物の呼称は「提出用PDF」に統一する。サーバーの日本語 throw は加工されずに画面へ
# 出るため、ここに旧称が残ると利用者が画面に無い言葉を見せられる。
for _old_name in ['最終PDF', '正式版PDF']:
    if _old_name in server or _old_name in appjs or _old_name in html:
        raise SystemExit(f'the produced PDF must be called 提出用PDF everywhere: {_old_name}')
for needed in ['id="confirm-modal"', 'id="file-context-bar"', 'id="workbook-context-bar"', 'id="source-first-run"', 'data-progress-view="excel"', '提出用PDF']:
    if needed not in html:
        raise SystemExit(f'workflow UX markup is missing: {needed}')
for needed in ['function confirmAction', 'function isConfirmModalOpen', 'snapshot-timeline', 'data-snapshot-from', 'data-snapshot-to']:
    if needed not in appjs:
        raise SystemExit(f'workflow UX behavior is missing: {needed}')
stop_script=(root/'app/tools/stop-reportbinder.ps1').read_text(encoding='utf-8-sig')
for needed in ['ReportBinder\\runtime\\versions', "'app\\server.ps1'", "'app\\launch.ps1'"]:
    if needed not in stop_script:
        raise SystemExit(f'local runtime stop coverage is missing: {needed}')
if 'confirm(' in appjs or 'data-step-view=' in html:
    raise SystemExit('blocking browser confirms and duplicate step navigation must not return')
for needed in ['.contextual-action-bar.has-selection', '.confirm-dialog', '.snapshot-timeline-item']:
    if needed not in css:
        raise SystemExit(f'workflow UX styling is missing: {needed}')
for needed in ['id="submissionDir" type="text"', 'id="use-submission-path-btn"', '入力した場所を使う']:
    if needed not in html:
        raise SystemExit(f'submission folder path fallback is missing: {needed}')
for needed in ["bind('use-submission-path-btn'", "event.key==='Enter'", "setTimeout(()=>$('welcome-start-btn')?.focus()"]:
    if needed not in appjs:
        raise SystemExit(f'submission folder keyboard/fallback wiring is missing: {needed}')
_folder_picker = server.split('function Select-FolderDialog', 1)[1].split('\nfunction ', 1)[0]
for needed in ['$proc.WaitForExit(60000)', '$proc.Kill()', '画面でパスを直接入力してください']:
    if needed not in _folder_picker:
        raise SystemExit(f'folder picker timeout recovery is missing: {needed}')

# 2026-08-08 first-time novice onboarding -----------------------------------
for needed in ['Excel・Word・PowerPoint・PDFを、<br>1冊の提出用PDFにまとめます', '元の資料は書き換えません',
               'id="dashboard-onboarding"', 'id="source-first-run"', '.xlsx / .xlsm / .docx / .pptx / .pdf',
               '<span>フォルダーの場所</span>', '<span>動作環境の確認</span>']:
    if needed not in html:
        raise SystemExit(f'first-time purpose/onboarding copy is missing: {needed}')
for needed in ["'資料フォルダーを選んで始める','folder')", "if(action==='folder'){await chooseSubmissionFolder($('dashboard-action-btn'));}",
               'function continueFirstRunAfterFolderSelection', 'await ensurePackForCurrentFolder();',
               "if(!wasRename){setActiveView('excel')", "button.disabled=!configured()&&!selected"]:
    if needed not in appjs:
        raise SystemExit(f'first-time single-path behavior is missing: {needed}')
if 'data-create-first-pack' in appjs:
    raise SystemExit('the initial dashboard must not show a competing pack-creation CTA')
_ensure_package = server.split('function Ensure-Package', 1)[1].split('\nfunction ', 1)[0]
for needed in ['$workspaceLanguages[0]', 'Read-StructureUnlocked $workspaceLanguage', 'Test-StructureDocument $verifiedStructure']:
    if needed not in _ensure_package:
        raise SystemExit(f'shared-workspace first-run verification is missing: {needed}')
if "foreach ($lang in @($Languages" in _ensure_package:
    raise SystemExit('the shared workspace must not be initialized once per display language')
for needed in ['choosePixelColumnMapping', 'mappedColumnX', 'refinePixelColumnMapping',
               "clearlyImproves(pixel.score,pixel.identityScore,.7)",
               "columnAlignment.split>=0", 'column-identity']:
    if needed not in diff_worker:
        raise SystemExit(f'two-axis diff alignment missing: {needed}')
for needed in ['MIN_LAYOUT_SCALE=.82', 'MAX_LAYOUT_SCALE=1.18',
               'for(let scaleStep=-8;scaleStep<=8;scaleStep++)',
               'function structuralColumnInkBounds', 'structuralColumnBox',
               'Residual antialiasing after an Excel fit-to-page scale',
               'MAX_LAYOUT_REGIONS=12', 'function findTableGridBand', 'lineCount:group.length',
               'cluster.lastX-cluster.firstX+1<=8', 'horizontalCandidates',
               "horizontalBest.detection='horizontal+vertical'", "detection.startsWith('horizontal')",
               'function strongestStructuralRowBox', 'rowAlignment.activeMinX',
               'function extractTableVerticalRules', 'function detectColumnWidthBoundaryChange',
               "kind:'column-width'", "columnMode=columnStructureChange?`column-${columnStructureChange.kind}`:columnBoundaryChange?'column-boundary-width'",
               'const beforeMinX=Math.max(tableBand.minX,left-edgePadding)', 'mappedAfterBoundary', 'changes.length>=3',
               'afterMinX=Math.max(tableBand.minX,afterLeft-edgePadding)', '.slice(0,1)',
               'structuralColumnBox.beforeBox', 'structuralColumnBox.afterBox',
               'if(columnStructureChange||columnBoundaryChange||!reliableColumnRules)', 'localizedResiduals', 'collectMaskComponents', 'const normalizeBox=box=>',
               'function strongestLocalBox', 'structuralRowBoxes', 'structuralSplit',
               'function findTableGridBands', 'function extractHeaderCellRules',
               'function detectColumnWidthBoundaryChanges', 'structuralColumnBoxes=[]',
               'difference>8',
               'verticalBand=null', 'activeMinY', 'dominantHorizontal']:
    if needed not in diff_worker:
        raise SystemExit(f'wide layout-scale correction missing: {needed}')
if 'candidate=Math.max(0,expected-3)' in diff_worker:
    raise SystemExit('diff refinement must not overfit content with a +/-3px per-line search')
if '-WindowStyle Hidden -PassThru -RedirectStandardOutput' not in launch:
    raise SystemExit('normal startup must keep the local server console hidden')
for forbidden in ['WindowStyle Normal', '起動ログ: <code>', '接続先: <code>', '<details class="dev-log">']:
    if forbidden in launch + html:
        raise SystemExit(f'development diagnostics are still visible during normal startup: {forbidden}')
if '<pre id="log" hidden></pre>' not in html:
    raise SystemExit('browser diagnostics sink must remain available without a visible development panel')

# A modified sheet must always lead the user to a visible highlight. Pages known to
# be unchanged are skipped initially, and sub-threshold pixel changes use a local
# fallback before the UI resorts to a whole-page indication.
for needed in ['function preferredDiffPageIndex', 'unchangedPageNumbers',
               'preferredDiffPageIndex(sheet)', 'preferredDiffPageIndex(preferred)',
               'このページに変更はありません。同じ原稿内の別ページに変更があります。',
               "if(!regions.length&&!noiseSuppressed){regions=[fullDiffRegion('modified'", 'analysis?.fallbackUsed']:
    if needed not in appjs:
        raise SystemExit(f'visible modified-page highlight fallback missing: {needed}')
for needed in ['function buildFallbackRegion', 'looseCounts', 'difference>8',
               'if(!regions.length)', 'fallbackUsed=true']:
    if needed not in diff_worker:
        raise SystemExit(f'small-difference region fallback missing: {needed}')
for forbidden in ['buildMicroTextFallbackRegion', 'exactCounts',
                  'MICRO_EXACT_THRESHOLD', 'MIN_MICRO_PIXELS']:
    if forbidden in diff_worker:
        raise SystemExit(f'noise-prone exact-pixel fallback remains: {forbidden}')
for needed in ['extractDiffPdfTextItems', 'buildNumericTextDiffResult',
               'buildNumericTextDiffRegions', 'mergeDiffRegionsWithText',
               'diffPdfNumericSignature', 'diffPdfNumericFragments',

               'parentIndex', 'fragmentIndex', 'diffPdfTextTemplatesMatch',

               'diffPdfNonNumericFingerprint', 'diffRegionsShareTextRow',
               'unmatchedDiffPdfNumericItems', 'pairChangedDiffPdfNumbers',
               'diffPdfNumericCenterDistance', 'matched.pairs.length>8',
               'diffPdfNonNumericFingerprint(beforeItems)===diffPdfNonNumericFingerprint(afterItems)',
               'isDiffNumericText', "source:'pdf-text'",
               'const textPromise=beforeRaw&&afterRaw', 'numericOnly',
               'selectDiffSemanticResult', "mode:'numeric'", 'rowStructureAdjusted']:
    if needed not in appjs:
        raise SystemExit(f'PDF numeric-text diff supplement missing: {needed}')
for forbidden in ['groupChangedDiffPdfText', 'diffPdfTextGroupHasNumericChange',
                  'items.map((item,index)=>({...item,index,signature:diffPdfNumericSignature(item.text)}))']:
    if forbidden in appjs:
        raise SystemExit(f'order-dependent numeric text matching remains: {forbidden}')
if "!regions.length||analysis.fallbackUsed||Number(analysis.changedRatio||0)<.01" in appjs:
    raise SystemExit('numeric text inspection must not be skipped because raster noise exceeded one percent')


# 2026-08-05 semantic row insertion/deletion localization --------------------
for needed in ['dedupeDiffPdfRowItems', 'groupDiffPdfTextRows', 'matchDiffPdfTextRows',
               'buildTextRowStructureDiffResult', 'new Uint16Array',
               "kind=delta>0?'added':'removed'", "source:'pdf-row'",
               'const pageRowDiff=buildTextRowStructureDiffResult',
               'diffPdfTextItemsInBand', 'buildLocalizedTextRowStructureDiffResult', 'diffHasLocalizedRowSignal',
               'pageRowDiff.confident?pageRowDiff:buildLocalizedTextRowStructureDiffResult',
               'rowDiff.confident&&diffHasLocalizedRowSignal', "mode:'row'"]:
    if needed not in appjs:
        raise SystemExit(f'semantic PDF row localization missing: {needed}')
for needed in ['rowStructureAdjusted', 'rowStructureRegions',
               'components=components.filter(component=>rowBoxes.some',
               'structuralSplit>=0&&Math.abs(columnAlignment.structuralJump)>=3']:
    if needed not in diff_worker:
        raise SystemExit(f'structural diff regression guard missing: {needed}')
for needed in ['function extractTableHorizontalRules', 'function tableRowRasterDistance', 'function detectTableRowInsertionDeletion',
               'tableRowStructureDetected:!!tableRowStructureChange', 'tableRowStructureBand', 'function detectRowHeightChanges',
               'function detectAlignedRowHeightChange', "kind:'row-height'",
               'rowHeightAdjusted', "const rowMode=rowHeightAdjusted?'row-boundary-height'",
               'headerNearTable', 'function detectColumnInsertionDeletion', "kind:added?'added':'removed'",
               'columnStructureKind', '`column-${columnStructureChange.kind}`',
               "kind:component.kind==='added'||component.kind==='removed'?component.kind:'modified'"]:
    if needed not in diff_worker:
        raise SystemExit(f'row-height or column add/remove localization missing: {needed}')
diff_regression=(root/'tests/diff-regression.mjs').read_text(encoding='utf-8')
for needed in ['row-height region needs side-specific geometry', "columnAdded.regions[0].kind,'added'",
               "columnRemoved.regions[0].kind,'removed'", 'added column is localized', 'removed column is localized',
               'duplicate PDF glyph rows must not multiply an inserted row',
               'side table must not split the inserted row',
               'column-width change highlights the whole column on both sides',
               'a width change is not an inserted column', 'a taller row is not an inserted column',
               'more than twenty vertical rules are not one credible table column model',
               'sparse noise overlapping unchanged text must be suppressed',
               'dense mixed-content report still recognizes one inserted row',
               'rich report column resize highlights the complete table column',
               'many scattered antialiasing specks on a dense report must be suppressed together',
               'two changed values stay detectable among paragraphs and multiple tables',
               'actual rich-report font-color pixels are not classified as raster noise',
               'page text comparison uses separate before/after physical page numbers after an insertion',
               'reverse page text comparison preserves the shifted physical page mapping']:
    if needed not in diff_regression:
        raise SystemExit(f'structural regression test missing: {needed}')
pdf_corpus_generator=(root/'app/tools/create-pdf-diff-corpus.py').read_text(encoding='utf-8')
pdf_corpus_selfcheck=(root/'app/tools/pdf-diff-corpus-selfcheck.ps1').read_text(encoding='utf-8-sig')
for needed in ['riskAlignment', 'page-duplicate-before.pdf', 'page-redesign-ambiguous.pdf', 'scan-noise-before.pdf']:
    if needed not in pdf_corpus_generator:
        raise SystemExit(f'PDF residual-risk corpus missing: {needed}')
for needed in ['redesign-ambiguous', 'duplicate-forward', 'scan-noise', 'mappingAmbiguous']:
    if needed not in pdf_corpus_selfcheck:
        raise SystemExit(f'PDF residual-risk quality gate missing: {needed}')
if 'centerX=(tableBand.minX+tableBand.maxX)/2;half=Math.max(8,(tableBand.maxX-tableBand.minX+1)/2)' in diff_worker:
    raise SystemExit('unreliable column rules must not highlight the whole table')


# 2026-08-05 Word prose/resume/column layout localization -------------------
for needed in ['diffPdfTextDocumentCache', 'extractDiffPdfDocumentTextPages',
               'diffPdfTextBoxUnion', 'mergeAdjacentDiffTextRegions',
               'findDiffPdfTextColumnSplit', 'buildColumnTextRowStructureDiffResult',
               'buildDocumentTextRowStructureDiffResult', 'buildTextLayoutShiftDiffResult',
               "source:'pdf-document-row'", "source:'pdf-layout'", "mode:'document-reflow'",
               'if(semantic.suppressRaster)noiseSuppressed=true']:
    if needed not in appjs:
        raise SystemExit(f'Word prose/resume PDF localization missing: {needed}')
for needed in ['wrapped paragraph lines merge into one edit',
               'repaginated unchanged text is not an edit on page 2',
               'Page-wide rows can also be masked by a two-column resume',
               "spacing.regions[0].source,'pdf-layout'"]:
    if needed not in diff_regression:
        raise SystemExit(f'Word prose/resume regression missing: {needed}')


# 2026-08-05 identical-layout raster noise suppression ----------------------
for needed in ['diffPdfTextLayoutFingerprint', 'diffRegionOverlapsPdfText',
               'shouldSuppressDiffRasterNoise', 'diffRegionOverlapsPdfText(region,beforeItems',
               'changedRatio>=.001', 'density<.035', 'changedRatio<.00055&&density<.12',
               'if(!regions.length&&!noiseSuppressed)',
               'このページに目に見える変更はありません。']:
    if needed not in appjs:
        raise SystemExit(f'identical-layout raster noise guard missing: {needed}')


# 2026-11-02 diff screen: no calculation notes, message box never over the images
explain_message=re.search(r"message\s*[:=]\s*'[^']*照合し", appjs)
if explain_message:
    raise SystemExit(f'diff calculation note must not be shown: {explain_message.group(0)}')
for forbidden in ['最も可能性の高い箇所を強調しています', '位置ずれを補正して差分を絞り込みました',
                  '微小な画像描画ノイズを除外しました', '改ページによる移動だけのため強調を省略しました']:
    if forbidden in appjs:
        raise SystemExit(f'diff calculation note must not be shown: {forbidden}')
for needed in ["mode:'document-reflow',regions:[],suppressRaster:true,message:'このページの変更は別のページにあります（改ページで移動しただけです）。'",
               'このページに変更はありません。同じ原稿内の別ページに変更があります。',
               '変更は検出されましたが位置を絞り込めないため、ページ全体を強調しています。']:
    if needed not in appjs:
        raise SystemExit(f'diff state message must remain: {needed}')
diff_state_rules=re.findall(r'\.diff-state-message\{([^}]*)\}', css)
if not diff_state_rules or not any('position:static' in rule for rule in diff_state_rules):
    raise SystemExit('diff state message must stay in normal flow')
for rule in diff_state_rules:
    for forbidden in ['position:absolute', 'position:fixed', 'inset:', 'z-index']:
        if forbidden in rule:
            raise SystemExit(f'diff state message must not overlay the PDF images: {forbidden}')
for needed in ["assert.equal(semantic.message,''", 'must not show a calculation note over the diff',
               "docReflowSemantic.mode,'document-reflow'"]:
    if needed not in diff_regression:
        raise SystemExit(f'diff calculation note regression missing: {needed}')


# 2026-08-04 unrestricted worksheet names and assignment inbox -------------
for forbidden in ["sheetName -match '^[0-9]+", '半角数字だけにしてください', 'シート名が半角数字のみ']:
    if forbidden in server:
        raise SystemExit(f'numeric-only worksheet restriction remains: {forbidden}')
for needed in ['function Get-WorksheetStorageStem', 'function New-WorksheetPageId',
               'sheetIndex = $i', '$newVolume = Get-LegacyVolumeFromTargetId', 'enabled=($newVolume -ne \'none\')',
               "newPagesAreUnassigned=($newVolume -eq 'none')", 'Get-WorksheetStorageStem $sheetName',
               "Set-NoteProperty $page 'enabled' ($volume -ne 'none')"]:
    if needed not in server:
        raise SystemExit(f'unrestricted worksheet/inbox behavior missing: {needed}')
_update_pages = server.split('function Update-WorkbookPagesFromInspection',1)[1].split('\nfunction ',1)[0]
for needed in ['$knownBySheet', 'Insert-PageInSheetOrder $Structure $page $newVolume', '$removed.Count -gt 0']:
    if needed not in _update_pages:
        raise SystemExit(f'existing page assignment preservation missing: {needed}')
_locked_render_commit = server.split('$pageSync = Update-StructureLocked $Language',1)[1].split('$timingsMs.total',1)[0]
for needed in ['[string]$_.workbookId -eq $WorkbookId', '[string]$_.sheetName -eq [string]$r.sheetName']:
    if needed not in _locked_render_commit:
        raise SystemExit(f'unrestricted worksheet render commit fallback missing: {needed}')
# 旧形式のID（<原稿>-<数字>）でPDFの書き戻し先を探すと、改名したページが同じ名前の
# 新しいシートのPDFを受け取る。シート名だけで探す。振る舞いは tests/sheet-assignment-regression.ps1。
if "[regex]::Replace([string]$r.sheetName" in server.split('function Render-Workbook(',1)[1].split('\nfunction ',1)[0]:
    raise SystemExit('rendered PDFs must be matched to pages by sheet name, not by the legacy page ID')
for needed in ['未振り分け（出力しない）', '出力先へ移したページだけ',
               '半角数字順に並べ直す', '未振り分けへ戻す', 'assignment-guide']:
    if needed not in html + appjs:
        raise SystemExit(f'page assignment inbox UI missing: {needed}')


for needed in ['カードをクリックで選ぶ', '移動先を押す／カードをドラッグ', 'Ctrl/Cmdクリックで追加・解除',
               'createPageDragGhost', 'function handlePageCardSelection',
               'page-thumb-preview-surface', "if(pointerType==='touch')return", 'page-drag-ghost']:
    if needed not in html + appjs + css:
        raise SystemExit(f'direct page movement UX missing: {needed}')
if 'class="page-thumb-check"' in appjs or 'class="drag-handle page-thumb-drag"' in appjs:
    raise SystemExit('thumbnail cards must not expose checkbox/handle as the primary interaction')
for needed in ['data-view-nav="pages"', '2. 順番とページを整える', 'class="page-tools-details"', 'id="page-tools-toggle"', '>履歴と表示<',
               '.page-command-bar:not(.has-selection) .page-destination-actions{display:none}',
               '.page-command-bar.has-selection .page-filter-tools{display:none}']:
    if needed not in html + css:
        raise SystemExit(f'page composition progressive disclosure missing: {needed}')
# The sticky workspace must not grow a disabled destination row before a
# selection. Selection swaps in its actions within the same stable-height bar.
_destination_default = css.rsplit('.page-command-bar:not(.has-selection) .page-destination-actions{', 1)[1].split('}', 1)[0]
if 'display:none' not in _destination_default:
    raise SystemExit('page destinations must replace normal tools only after a selection')
if "pages: '2. 順番とページを整える'" not in appjs:
    raise SystemExit('page composition view name must match the navigation label')
def assert_page_overview_css(candidate):
    # Ignore narrow-screen overrides when evaluating the desktop board. A raw
    # "last occurrence" check would mistake the intentional 760px single-column
    # rule for the 1366px result.
    desktop_parts = []
    cursor = 0
    # A responsive query may combine max-width with min-width. Treat the whole
    # block as non-desktop too; stopping immediately after the first closing
    # parenthesis leaves e.g. `and (min-width:801px)` in desktop_css and makes
    # its grid-template-only override look like the final desktop rule.
    for match in re.finditer(r'@media\s*[^\{]*\(\s*max-width\s*:[^)]+\)[^\{]*\{', candidate):
        if match.start() < cursor:
            continue
        desktop_parts.append(candidate[cursor:match.start()])
        depth = 1
        index = match.end()
        while index < len(candidate) and depth:
            if candidate[index] == '{': depth += 1
            elif candidate[index] == '}': depth -= 1
            index += 1
        cursor = index
    desktop_parts.append(candidate[cursor:])
    desktop_css = ''.join(desktop_parts)
    declarations = re.findall(r'\.overview-board\.thumbnail-board\s*\{([^}]*)\}', desktop_css)
    if not declarations:
        raise AssertionError('overview board rule is missing')
    display_values = re.findall(r'(?:^|;)\s*display\s*:\s*([^;}]*)', declarations[-1])
    if not display_values or display_values[-1].strip() != 'grid':
        raise AssertionError('the last desktop overview declaration must use display:grid')
    column_values = re.findall(r'(?:^|;)\s*grid-template-columns\s*:\s*([^;}]*)', declarations[-1])
    if not column_values or re.sub(r'\s+', '', column_values[-1]) != 'repeat(3,minmax(0,1fr))':
        raise AssertionError('three desktop lanes must consume the full board width')
    if re.search(r'\.overview-board[^{}]*\.inactive-volume\s*\{[^}]*display\s*:\s*none', desktop_css):
        raise AssertionError('overview lanes must not be hidden')
try:
    assert_page_overview_css(css)
except AssertionError as error:
    raise SystemExit(f'page overview layout regression: {error}')
# Prove that this regression guard is not another dead substring test: a later
# override must defeat the intended rule and make the guard fail.
try:
    assert_page_overview_css(css + '\n.overview-board.thumbnail-board{display:block}\n')
except AssertionError:
    pass
else:
    raise SystemExit('page overview regression guard does not catch a later display override')
# A full-width banner makes auto-fit retain empty tracks. Prove that the guard
# rejects the exact rule that previously left the right half of the board blank.
try:
    assert_page_overview_css(css + '\n.overview-board.thumbnail-board{display:grid;grid-template-columns:repeat(auto-fit,minmax(300px,1fr))}\n')
except AssertionError:
    pass
else:
    raise SystemExit('page overview regression guard does not catch empty auto-fit tracks')
for needed in ["sessionStorage.getItem('ReportBinderActivePageVolume') || 'all'", "data-page-volume-tab=\"all\"",
               "!row.closest('.volume-panel.inactive-volume')", "String(tab.dataset.pageVolumeTab||'')!=='all'",
               "setPageSaveStatus('saving','保存中')", "setPageSaveStatus('saved','保存済み')",
               'class="page-board-empty"', '1. 原稿をそろえる へ']:
    if needed not in appjs + html:
        raise SystemExit(f'commercial-quality page organizer behavior missing: {needed}')
for needed in ['boardSavePromise=boardSavePromise.then(persist,persist)',
               'newerBoardExists=requestRevision!==boardSaveRevision',
               'pendingBoardSaveVolumes=afterVolumes',
               'undo?.afterVolumes||collectBoardVolumes()',
               'rememberPageLayoutUndo(undo.label,undo.volumes,afterVolumes)',
               'void saveBoardOrder()',
               'savedBeforeHistory=await awaitBoardSave()',
               'beforeVolumes=JSON.parse(beforeSignature)',
               'afterVolumes=JSON.parse(drag.previewSignature||afterSignature)']:
    if needed not in appjs:
        raise SystemExit(f'page movement save serialization missing: {needed}')
_save_board = appjs.split('function saveBoardOrder()', 1)[1].split('\nasync function savePageFromRow', 1)[0]
if _save_board.find('rememberPageMutationFingerprint(response)') > _save_board.find("if(!newerBoardExists){applyPageMutationResult(response)"):
    raise SystemExit('queued page saves do not advance the layout fingerprint before the next request')
_persist_start = _save_board.find('const persist=async()=>')
if _persist_start < 0 or _save_board.find('activeLayoutFingerprint(requestPackId)', _persist_start) < 0:
    raise SystemExit('serialized page saves freeze the pack id but not the latest per-pack fingerprint')
_pack_switch = appjs.split('async function applyPresetSelection', 1)[1].split('\nasync function registerSelected', 1)[0]
if 'const saved=await awaitBoardSave()' not in _pack_switch or "if(!saved){showMessage('warn','一式を切り替えられません'" not in _pack_switch:
    raise SystemExit('pack switching can race with an in-flight page-layout save')
_render_pages = appjs.split('function renderPages()', 1)[1].split('\nfunction dynamicVolumePanelHtml', 1)[0]
if 'cs=changeSummaryFor(p.workbookId)' not in _render_pages or 'p.changeSummary' in _render_pages:
    raise SystemExit('page organizer render signature does not track workbook change summaries')


# 2026-08-06 page-preview organizer controls -------------------------------
for needed in ['id="preview-page-tools"', 'id="preview-prev-page"',
               'id="preview-next-page"', 'id="preview-page-position"',
               'id="preview-target-buttons"', 'id="preview-move-none"']:
    if needed not in html:
        raise SystemExit(f'page-preview organizer markup missing: {needed}')
for needed in ['function previewOrganizerPageIds', 'function syncPreviewOrganizerControls',
               'function navigatePreviewPage', 'function moveCurrentPreviewPageToVolume',
               "['ArrowLeft','ArrowRight'].includes(e.key)", 'originalFocus?.isConnected',
               "currentCard?.querySelector('[data-preview-page]')"]:
    if needed not in appjs:
        raise SystemExit(f'page-preview organizer behavior missing: {needed}')
for needed in ['.preview-page-tools', '.preview-page-assign', '.notice{z-index:180}']:
    if needed not in css:
        raise SystemExit(f'page-preview organizer styling missing: {needed}')


# 2026-08-06 multi-step page layout undo/redo ------------------------------
for needed in ['id="page-layout-undo-btn"', 'id="page-layout-redo-btn"',
               'aria-label="ページ構成の操作履歴"', 'id="i-undo"', 'id="i-redo"']:
    if needed not in html:
        raise SystemExit(f'page layout history markup missing: {needed}')
for needed in ['pageLayoutUndoStack', 'pageLayoutRedoStack', 'PAGE_LAYOUT_HISTORY_LIMIT = 20',
               'function clonePageVolumes', 'function pageVolumeSnapshotsEqual',
               'function clearPageLayoutHistory', 'async function applyPageLayoutHistory',
               'async function redoLastPageLayout', "shortcutKey==='z'", "shortcutKey==='y'",
               'pageLayoutRedoStack=[]', 'syncPageSelectionUi();']:
    if needed not in appjs:
        raise SystemExit(f'multi-step page layout history behavior missing: {needed}')
for needed in ['.page-history-actions', '.page-history-actions .btn']:
    if needed not in css:
        raise SystemExit(f'page layout history styling missing: {needed}')


# 2026-08-06 keyboard-first page board ------------------------------------
for needed in ['class="page-keyboard-hint"', '<kbd>Space</kbd>', '<kbd>F2</kbd>', '<kbd>Ctrl+A</kbd>',
               '<kbd>Alt+矢印</kbd>']:
    if needed not in html:
        raise SystemExit(f'page keyboard guide missing: {needed}')
for needed in ['focusPageId', 'function visiblePageRowsForKeyboard',
               'function pageRowKeyboardTarget', 'function handlePageRowNavigation',
               'function syncPageRovingTabIndex', "e.key==='F2'",
               "e.key==='Spacebar'", "shortcutKey==='a'", "row.setAttribute('aria-keyshortcuts'",
               "row.setAttribute('aria-label',`${n}ページ目 ${title}。クリックで選択、Ctrl/Cmdで追加・解除、Shiftで範囲選択。ダブルクリックまたはEnterでプレビュー、F2で設定`)"]:
    if needed not in appjs:
        raise SystemExit(f'page keyboard behavior missing: {needed}')
for needed in ['.page-keyboard-hint', '.page-row:focus-visible']:
    if needed not in css:
        raise SystemExit(f'page keyboard styling missing: {needed}')
if "const focusTarget=row.offsetParent!==null?row:visiblePageRowsForKeyboard().find" not in appjs:
    raise SystemExit('keyboard volume movement can leave focus inside a hidden lane')
if "else $('page-volume-tabs')?.querySelector('.page-volume-tab.active')?.focus()" not in appjs:
    raise SystemExit('moving every focused-lane card leaves no keyboard focus fallback')
for selector,needed in [('.workspace-top','position:relative'),('.step-bar','position:static'),
                        ('.progress-panel.global-progress','position:static')]:
    declaration = css.rsplit(selector + '{', 1)[1].split('}', 1)[0]
    if needed not in declaration:
        raise SystemExit(f'zoomed page composition can obscure focus: {selector}')


# Browser startup must not be interrupted before navigation handlers and the
# initial state load are registered. A duplicate async prefix is valid syntax as
# two statements, but raises ReferenceError at runtime in the browser.
if re.search(r'\basync\s+async\s+function\b', appjs):
    raise SystemExit('app.js contains a duplicated async function prefix')
for needed in ['function saveBoardOrder()', 'async function sortPagesBySheet(btn=null)']:
    if needed not in appjs:
        raise SystemExit(f'page-board async function is missing: {needed}')
if "if(data.state)state=normalizeStatePayload(data.state)" in appjs:
    raise SystemExit('source registration incorrectly applies the V2 domain state to the legacy UI view')
if "selectedFiles.clear();lastFileRangeAnchor='';await refresh();" not in appjs:
    raise SystemExit('source registration does not refresh the compatibility UI state')
# pageApiBody は packId を必ず載せる。楽観ロックの baseLayout も同じ関数で付ける。
_page_body = appjs.split('function pageApiBody(', 1)[1].split('\nfunction ', 1)[0]
if "const packId=String(pack?.packId||activePackId||'')" not in _page_body or 'Object.assign({packId}' not in _page_body:
    raise SystemExit('page V2 requests do not consistently identify the active document pack')
for needed in [
    "packId=[string](Get-DataProperty $body 'packId' (Get-DataProperty $body 'category' '')); volumes=$volumes",
    "packId=[string](Get-DataProperty $body 'packId' (Get-DataProperty $body 'category' '')); pageId=$itemId",
]:
    if needed not in server:
        raise SystemExit(f'page V2 route compatibility is missing: {needed}')
_v2_reorder_route = server.split("$path -eq '/api/v2/items/reorder'", 1)[1].split("$path -match '^/api/v2/items/([^/]+)$'", 1)[0]
for needed in ["Test-ConfigHasKey $body 'baseLayout'", "Set-NoteProperty $request 'baseLayout'", "Get-DataProperty $body 'baseLayout'"]:
    if needed not in _v2_reorder_route:
        raise SystemExit(f'page V2 reorder drops the optimistic-lock fingerprint: {needed}')
for needed in ["$excelStartupError = ''", 'Excel原稿をエラーとして記録し、他形式の処理を続けます。', 'if ($KeepHostOpen -and $null -eq $SharedHost)']:
    if needed not in server:
        raise SystemExit(f'mixed-source render isolation is missing: {needed}')


# 2026-08-06 Word source adapter -------------------------------------------
for needed in ["sourceType = 'word'", "adapterId = 'word-com-v1'",
               'function Inspect-WordSourceFile', 'function Register-WordSource',
               'function Render-WordSource', 'function Render-WordSnapshotForComparison',
               'function Invoke-WordDocumentToPdf', '$Script:WordRenderTimeoutSeconds = 120',
               'wordRenderProfileVersion = $Script:WordRenderProfileVersion',
               "Get-SourceCandidates @('excel','word','pdf','powerpoint')"]:
    if needed not in server:
        raise SystemExit(f'Word source adapter behavior missing: {needed}')
for needed in ["id=\"i-file-word\"", 'Excel・Word・PowerPoint・PDFを、']:
    if needed not in html:
        raise SystemExit(f'Word source UI markup missing: {needed}')
for needed in ['CURRENT_WORD_RENDER_PROFILE_VERSION', "word:'i-file-word'",
               "sourceTypeValue(source) === 'word'", "['excel','word','powerpoint','pdf']"]:
    if needed not in appjs:
        raise SystemExit(f'Word source UI behavior missing: {needed}')
for needed in ['ConvertTo-Win32ExtendedPath', "return '\\\\?\\UNC\\'", 'Write-Utf8NoBomFileShared']:
    if needed not in server:
        raise SystemExit(f'long comparison path support missing: {needed}')


# 2026-08-07 PowerPoint source adapter ------------------------------------
for needed in ["sourceType = 'powerpoint'", "adapterId = 'powerpoint-com-v1'",
               'function Inspect-PowerPointSourceFile', 'function Register-PowerPointSource',
               'function Render-PowerPointSource', 'function Render-PowerPointSnapshotForComparison',
               'function Convert-PowerPointSplitPages', '(Get-WorksheetStorageStem $name)',
               'function Invoke-PowerPointToPdf', '$Script:PowerPointRenderTimeoutSeconds = 120',
               'powerPointRenderProfileVersion = $Script:PowerPointRenderProfileVersion',
               "Get-OfficeApplicationDiagnostic 'PowerPoint.Application' 'Microsoft PowerPoint'"]:
    if needed not in server:
        raise SystemExit(f'PowerPoint source adapter behavior missing: {needed}')
for needed in ['id="i-file-powerpoint"', 'id="template-source-powerpoint"']:
    if needed not in html:
        raise SystemExit(f'PowerPoint source UI markup missing: {needed}')
for needed in ['CURRENT_POWERPOINT_RENDER_PROFILE_VERSION', "powerpoint:'i-file-powerpoint'",
               "sourceTypeValue(source) === 'powerpoint'", 'office.powerPoint']:
    if needed not in appjs:
        raise SystemExit(f'PowerPoint source UI behavior missing: {needed}')
for needed in ['New-Object -ComObject PowerPoint.Application', '$powerPoint.AutomationSecurity = 3',
               '$presentations.Open($inputPath, -1, 0, 0)', 'Get-Process POWERPNT']:
    if needed not in (root/'app/tools/powerpoint-render-worker.ps1').read_text(encoding='utf-8'):
        raise SystemExit(f'PowerPoint render worker safety missing: {needed}')


# 2026-08-07 safe render job cancellation ---------------------------------
for needed in ['function Request-RenderJobCancellation', 'function Test-RenderJobCancellationRequested',
               'function Set-RenderJobCancelledStatus', "status' 'cancelled'", "'/api/jobs/cancel'"]:
    if needed not in server:
        raise SystemExit(f'render job cancellation behavior missing: {needed}')
for needed in ['id="progress-cancel"', 'PDF作成を中止']:
    if needed not in html:
        raise SystemExit(f'render job cancellation UI markup missing: {needed}')
for needed in ['activeRenderJobId', 'cancelActiveRenderJob', "'/api/jobs/cancel'",
               "['completed','completed-with-errors','failed','cancelled']"]:
    if needed not in appjs:
        raise SystemExit(f'render job cancellation UI behavior missing: {needed}')

# 2026-08-07 cross-department deadline progress -----------------------------
for needed in ["$state='overdue-source'", 'overdueRequiredSourceCount=$overdueRequired',
               'dueSoonRequiredSourceCount=$dueSoonRequired', 'overdueRequiredCount=',
               'dueSoonRequiredCount=']:
    if needed not in server:
        raise SystemExit(f'cross-pack deadline progress missing: {needed}')
for needed in ["'overdue-source':['期限超過','danger']", 'overdueRequiredCount',
               'dueSoonRequiredCount', 'nearestRequiredDueDate']:
    if needed not in appjs:
        raise SystemExit(f'cross-pack deadline UI missing: {needed}')


# 2026-08-06 generalized history comparison --------------------------------
for needed in ['function Get-ComparisonUnitMappings', 'function Set-ComparisonUnitMappingResult',
               "'exact-hash-sequence'", "'ambiguous-sequence'", 'unitMappings = @()',
               'beforeSheetName = $beforeName', 'afterSheetName = $afterName',
               '$Script:DiffDetailAlgorithmVersion = 23']:
    if needed not in server:
        raise SystemExit(f'generalized history comparison missing: {needed}')
for needed in ['function diffUnitDisplayName', 'function diffMatchConfidenceLabel',
               'sheet?.beforeSheetName', 'sheet?.afterSheetName', '対応不確実', '対応推定']:
    if needed not in appjs:
        raise SystemExit(f'generalized history UI missing: {needed}')


# 2026-08-07 deployment and operational readiness ---------------------------
for needed in ['function Get-OfficeApplicationDiagnostic', 'function Get-SystemDiagnostics',
               "'windows-session-unavailable'", 'minimumSupportedMajor=16',
               "status=$overall", "PDF原稿は処理できます"]:
    if needed not in server:
        raise SystemExit(f'environment diagnostics missing: {needed}')
for needed in ['id="run-diagnostics-btn"', 'id="diagnostics-result"', '動作環境を診断']:
    if needed not in html:
        raise SystemExit(f'environment diagnostics markup missing: {needed}')
for needed in ['function renderDiagnosticsResult', 'async function runSystemDiagnostics',
               "api('/api/diagnostics/run'", 'diagnosticsResult']:
    if needed not in appjs:
        raise SystemExit(f'environment diagnostics behavior missing: {needed}')
for needed in ['.diagnostic-list', '.diagnostic-row', '.diagnostics-summary']:
    if needed not in css:
        raise SystemExit(f'environment diagnostics styling missing: {needed}')


# 2026-08-09 error panel actions and dismissal ------------------------------
for needed in ['id="error-actions"', 'id="error-close"', 'class="error-panel-body"']:
    if needed not in html:
        raise SystemExit(f'error panel action/dismiss markup missing: {needed}')
for needed in ['function showErrorPanel(title, summary, detail, actions=[])',
               'showErrorPanel(title, message, detail || message, actions)',
               "const actionBox = $('error-actions')",
               "bind('error-close','click',()=>hideErrorPanel(true))"]:
    if needed not in appjs:
        raise SystemExit(f'error panel action/dismiss behavior missing: {needed}')
for needed in ['.error-actions{', '.error-panel-body{']:
    if needed not in css:
        raise SystemExit(f'error panel action/dismiss styling missing: {needed}')


# 2026-08-09 multi-perspective audit fixes ----------------------------------
# 更新検知: ハッシュを取得できなかった回に更新時刻/サイズを保存すると、次回スキャンが
# 再ハッシュを省略して更新済み原稿を最新と誤判定し、古い内容で提出用PDFが出る。
_scan_updates = server.split('function Scan-Updates', 1)[1].split('\nfunction ', 1)[0]
for needed in ["if (-not [string]::IsNullOrWhiteSpace($hash)) {", "Set-NotePropertyIfChanged $w 'currentExcelLastWriteUtcTicks' $obs.ticks"]:
    if needed not in _scan_updates:
        raise SystemExit(f'scan-updates must not persist metadata without a hash: {needed}')
if "Set-NoteProperty $w 'currentExcelModifiedAt' $modified\n            Set-NoteProperty $w 'currentExcelLastWriteUtcTicks'" in _scan_updates:
    raise SystemExit('scan-updates still writes ticks unconditionally after a failed hash')
# 2026-10-30 更新スキャンの書き込み集約: 原稿ごとにロック・保存すると、変更が無くても
# 原稿数だけ structure.json を書き直す。ファイル確認とハッシュはロック外で先に済ませ、
# 保存は1回、値が変わったときだけにする。
if _scan_updates.count('Update-StructureLocked') != 1:
    raise SystemExit('scan-updates must apply all results in a single Update-StructureLocked call')
_scan_collect = _scan_updates.split('$applied = Update-StructureLocked', 1)[0]
if 'New-StableHash' not in _scan_collect or 'Test-Path -LiteralPath $full' not in _scan_collect:
    raise SystemExit('scan-updates must stat/hash files before taking the structure lock')
_scan_apply = _scan_updates.split('$applied = Update-StructureLocked', 1)[1]
if 'New-StableHash' in _scan_apply or 'Get-Item' in _scan_apply:
    raise SystemExit('scan-updates must not touch source files inside the structure lock')
for needed in ['__noStructureWrite = (-not $dirty)', 'if (-not $workbooksById.ContainsKey($id)) { continue }']:
    if needed not in _scan_apply:
        raise SystemExit(f'scan-updates must skip unchanged writes / vanished workbooks: {needed}')
if re.search(r"Set-NoteProperty \$(w|page) ", _scan_apply):
    raise SystemExit('scan-updates must use Set-NotePropertyIfChanged so unchanged scans do not write')
for needed in ["$result.Contains('__noStructureWrite')", "$result.Remove('__noStructureWrite')"]:
    if needed not in _update_structure:
        raise SystemExit(f'Update-StructureLocked no-write opt-out missing: {needed}')
if _update_structure.find("__noStructureWrite") > _update_structure.find('Write-StructureUnlocked $Language $structure'):
    raise SystemExit('Update-StructureLocked must decide the no-write opt-out before writing')
_final_preflight_refresh = appjs.split('async function refreshFinalPreflight', 1)[1].split('\nasync function ', 1)[0].split('\nfunction ', 1)[0]
if "body:{force:false}" not in _final_preflight_refresh or 'body:{force:true}' in _final_preflight_refresh:
    raise SystemExit('final preflight refresh must scan with force:false (full rehash stays in scanAndRefresh)')
_scan_and_refresh = appjs.split('async function scanAndRefresh', 1)[1].split('\nfunction ', 1)[0]
if "body:{force:true}" not in _scan_and_refresh:
    raise SystemExit('scanAndRefresh must keep the forced full rehash')

def _ps_function(text, name, where):
    # 引数のない関数は `function Name {`、あるものは `function Name(` と書かれる。
    start = -1
    for marker in (f'function {name}(', f'function {name} {{', f'function {name}\n'):
        start = text.find(marker)
        if start >= 0:
            break
    if start < 0:
        raise SystemExit(f'{name} is missing from {where}')
    depth, brace = 0, text.index('{', start)
    for index in range(brace, len(text)):
        if text[index] == '{':
            depth += 1
        elif text[index] == '}':
            depth -= 1
            if depth == 0:
                return text[start:index+1]
    raise SystemExit(f'{name} is unterminated in {where}')

# 2026-10-30 提出用PDFの出力まわりの性能 -----------------------------------------
# 出力ジョブの進捗は700msごとにポーリングされる。応答に全体の state を付けると、そのたびに
# structure 全体と全出力先の readiness を組み立て直す。画面は job しか見ない。
_build_status_route = server.split("$path -eq '/api/v2/outputs/build/status') {", 1)[1].split('if ($method', 1)[0]
if 'Get-V2StatePayload' in _build_status_route or 'Get-StatePayload' in _build_status_route or 'state=' in _build_status_route:
    raise SystemExit('/api/v2/outputs/build/status must not return the full state payload')
if 'Read-FinalJobStatus' not in _build_status_route:
    raise SystemExit('/api/v2/outputs/build/status must still return the job status')
_run_final_job = appjs.split('async function runFinalBuildJob', 1)[1].split('\nfunction ', 1)[0]
if re.search(r'polled\??\.state', _run_final_job):
    raise SystemExit('runFinalBuildJob must not depend on a state payload in the build status response')
# 記録済みの頁数（artifact.pageCount／unit.physicalPageCount）があれば変換PDFを開いて数えない。
_final_snapshot = _ps_function(server, 'Get-FinalBuildInputSnapshot', 'server.ps1')
if 'if($recordedPageCount -le 0){$sourcePageCount=Get-PdfPageCount $full}' not in _final_snapshot:
    raise SystemExit('Get-FinalBuildInputSnapshot must skip Get-PdfPageCount when a page count is recorded')
if _final_snapshot.count('Get-PdfPageCount') != 1:
    raise SystemExit('Get-FinalBuildInputSnapshot must count PDF pages only when no page count is recorded')
if _final_snapshot.find('$recordedPageCount=Get-IntDataProperty') > _final_snapshot.find('Get-PdfPageCount'):
    raise SystemExit('Get-FinalBuildInputSnapshot must look up the recorded page count before counting PDF pages')
# 入力スナップショットは要求（ジョブ）スコープで structure の版ごとに使い回す。
for needed in ['function Get-CachedFinalBuildInputSnapshot', 'function Test-FinalSnapshotContentUnchanged',
               'function Get-StructureWithStamp', 'function Get-StructureFileStamp', '$Script:FinalSnapshotCache = $null']:
    if needed not in server:
        raise SystemExit(f'final input snapshot cache missing: {needed}')
_cached_snapshot = _ps_function(server, 'Get-CachedFinalBuildInputSnapshot', 'server.ps1')
for needed in ['[string]::IsNullOrWhiteSpace($StructureStamp)', 'Test-FinalSnapshotContentUnchanged', '$copy = [ordered]@{}']:
    if needed not in _cached_snapshot:
        raise SystemExit(f'the snapshot cache must be keyed by the structure version, check content PDFs and return copies: {needed}')
if '$Script:FinalSnapshotCache.Clear()' not in _update_structure:
    raise SystemExit('Update-StructureLocked must drop cached snapshots after saving structure.json')
_readiness_fn = _ps_function(server, 'Get-FinalBuildReadiness', 'server.ps1')
if 'Get-CachedFinalBuildInputSnapshot' not in _readiness_fn or '$Snapshot = $null' not in _readiness_fn:
    raise SystemExit('Get-FinalBuildReadiness must use the snapshot cache and accept a precomputed snapshot')
_job_runner_perf = _ps_function(server, 'Invoke-FinalBuildJobFromFile', 'server.ps1')
if '$Script:FinalSnapshotCache = @{}' not in _job_runner_perf:
    raise SystemExit('the final build job must enable the snapshot cache for its run')
if 'Get-StructureWithStamp' not in _job_runner_perf:
    raise SystemExit('the final build job must pass the structure version to its readiness check')
_server_loop = server.split("if ($path.StartsWith('/api/')) { Handle-Api $context }", 1)
if len(_server_loop) != 2 or '$Script:FinalSnapshotCache = @{}' not in _server_loop[0][-400:] or '$Script:FinalSnapshotCache = $null' not in _server_loop[1][:2000]:
    raise SystemExit('each HTTP request must get its own snapshot cache that is dropped afterwards')
for fn in ('Get-StatePayload', 'Get-V2StatePayload'):
    if 'Get-StructureWithStamp' not in _ps_function(server, fn, 'server.ps1'):
        raise SystemExit(f'{fn} must pass the structure version so readiness is not rebuilt per view')
_readiness_route = server.split("$path -eq '/api/v2/outputs/readiness') {", 1)[1].split('if ($method', 1)[0]
if 'Get-StructureWithStamp' not in _readiness_route:
    raise SystemExit('/api/v2/outputs/readiness must pass the structure version to readiness')
# 出力後の「入力が変わっていないか」の確認はキャッシュを使わず読み直す。
_pack_build = _ps_function(server, 'Build-DocumentPackPdf', 'server.ps1')
_pack_commit = _pack_build.split('$commit = Update-StructureLocked', 1)[1]
if '$after = Get-FinalBuildInputSnapshot $st' not in _pack_commit or 'Get-CachedFinalBuildInputSnapshot' in _pack_commit:
    raise SystemExit('the post-compose fingerprint check of Build-DocumentPackPdf must recompute the snapshot')
if "$true '' $after)" not in _pack_commit:
    raise SystemExit('Build-DocumentPackPdf must reuse the just-verified snapshot for the returned readiness')
_tx_build = _ps_function(server, 'Invoke-FinalBuildTransaction', 'server.ps1')
_tx_after_compose = _tx_build.split('# 12. structure 更新', 1)[1]
if 'Get-CachedFinalBuildInputSnapshot' in _tx_after_compose or '$after = Get-FinalBuildInputSnapshot $st' not in _tx_after_compose:
    raise SystemExit('the post-compose fingerprint check of the final build transaction must recompute the snapshot')
# 作成中に原稿・入力が変わっても途中で失敗させない。開始時に確定した変換PDFの写しで組み、
# 完了時に入力が変わっていれば出力は確定したうえで needs-rebuild と理由を残す。
# 振る舞いは output-publish-selfcheck.ps1 が実物の Build-DocumentPackPdf で確かめる。
_changed_mid_build = 'PDF作成中にページ構成またはPDF入力が変更されました'
if _changed_mid_build in server:
    raise SystemExit('a final build must not fail because the inputs changed while it was being composed')
for needed in ['function Copy-FinalBuildInputPdfs', 'function Set-FinalBuildChangedDuringBuild', 'function New-FinalBuildInputCopyDir',
               "$Script:FinalBuildChangedDuringBuildReason = 'changed-during-build'"]:
    if needed not in server:
        raise SystemExit(f'build-from-start-snapshot helper is missing: {needed}')
_copy_inputs = _ps_function(server, 'Copy-FinalBuildInputPdfs', 'server.ps1')
for needed in ['Get-ContentPdfMaintenanceLockPath', "'contentPdfSize'", "'contentPdfLastWriteUtcTicks'", 'Copy-FileSharedRead', '$info.Refresh()']:
    if needed not in _copy_inputs:
        raise SystemExit(f'the start-of-build copy of converted PDFs must be pinned and verified: {needed}')
_mark_changed = _ps_function(server, 'Set-FinalBuildChangedDuringBuild', 'server.ps1')
if "'needs-rebuild'" not in _mark_changed or 'Add-StaleReason' not in _mark_changed or 'Test-StaleReasonSince' not in _mark_changed:
    raise SystemExit('a build whose inputs changed must be recorded as needs-rebuild with a stale reason')
for _name, _body in (('Build-DocumentPackPdf', _pack_build), ('Invoke-FinalBuildTransaction', _tx_build)):
    _copy_at = _body.find('Copy-FinalBuildInputPdfs')
    if _copy_at < 0 or _copy_at > _body.find('Resolve-JavaExe'):
        raise SystemExit(f'{_name} must copy the converted PDFs before composing')
    for needed in ['$composeManifest', 'Remove-FinalBuildInputCopyDir $inputCopyDir', '$buildStartedAt = New-NowIso',
                   'Set-FinalBuildChangedDuringBuild', 'inputChangedDuringBuild']:
        if needed not in _body:
            raise SystemExit(f'{_name} must build from the start snapshot and flag inputs changed mid-build: {needed}')
# 組版に渡すのは写しを指す manifest。保存する manifest は元の変換PDFを指したまま。
if "'--manifest',$composeManifestPath" not in _pack_build:
    raise SystemExit('Build-DocumentPackPdf must compose from the copied converted PDFs')
if 'Write-JsonFile $manifestPath $composeManifest' not in _tx_build:
    raise SystemExit('Invoke-FinalBuildTransaction must compose from the copied converted PDFs')
_pack_commit_body = _pack_build.split('$commit = Update-StructureLocked', 1)[1]
if 'return [ordered]@{ changed=$true }' in _pack_commit_body or 'Move-Item -LiteralPath $tempPath' not in _pack_commit_body:
    raise SystemExit('Build-DocumentPackPdf must commit the composed PDF even if the inputs changed meanwhile')
if 'changedDuringBuildCount' not in _ps_function(server, 'Invoke-FinalBuildJobFromFile', 'server.ps1'):
    raise SystemExit('the output job status must report how many outputs need a rebuild because inputs changed')
_changed_ui = appjs.split('function showChangedDuringBuildWarning', 1)
if len(_changed_ui) != 2 or 'inputChangedDuringBuild' not in _changed_ui[1].split('\nfunction ', 1)[0]:
    raise SystemExit('the UI must tell the user to rebuild when the inputs changed during the build')
for _fn in ('async function buildVolume', 'async function buildAllVolumes'):
    if 'showChangedDuringBuildWarning(job)' not in appjs.split(_fn, 1)[1].split('\nasync function ', 1)[0]:
        raise SystemExit(f'{_fn} must show the changed-during-build guidance')
# 出力前の既定番号で何も変わらなければ structure.json を書き直さない。
_numbering = _ps_function(server, 'Update-DefaultNumberingPerVolume', 'server.ps1')
if 'return $changed' not in _numbering or re.search(r'\bSet-NoteProperty \$p ', _numbering):
    raise SystemExit('Update-DefaultNumberingPerVolume must report changes and write only changed values')
_pack_prepare = _pack_build.split('$locked = Update-StructureLocked', 1)[1].split('$snapshotBefore = $locked.snapshot', 1)[0]
for needed in ['Update-DefaultNumberingPerVolume', '__noStructureWrite = (-not $numberingChanged)', 'Get-CachedFinalBuildInputSnapshot']:
    if needed not in _pack_prepare:
        raise SystemExit(f'Build-DocumentPackPdf must skip unchanged structure writes before composing: {needed}')
_tx_prepare = _tx_build.split('$initialSnapshots = Update-StructureLocked', 1)[1].split('\n        foreach ($v in $requested) {\n            $snap', 1)[0]
for needed in ['Update-DefaultNumberingPerVolume', "$all['__noStructureWrite'] = (-not $numberingChanged)", 'Get-CachedFinalBuildInputSnapshot']:
    if needed not in _tx_prepare:
        raise SystemExit(f'Invoke-FinalBuildTransaction must skip unchanged structure writes before composing: {needed}')
# 同じ原稿の全体ハッシュを繰り返さない。ロック内の比較とコピー直後の検証は読み直す。
for needed in ['function Get-Sha256Reusing', 'function Get-RecentFileHash', 'function Register-RecentFileHash']:
    if needed not in server:
        raise SystemExit(f'recent file hash reuse missing: {needed}')
_capture_detected = _ps_function(server, 'Capture-DetectedSnapshot', 'server.ps1')
if '$capturedHash = Normalize-FileHash (Get-Sha256Reusing $sourcePath)' not in _capture_detected:
    raise SystemExit('Capture-DetectedSnapshot must reuse the scan hash for the captured source')
if '$liveHash = Normalize-FileHash (New-Sha256 $sourcePath)' not in _capture_detected.split('Update-StructureLocked', 1)[1]:
    raise SystemExit('the compare-and-set inside the structure lock must still rehash the live source')
_save_source = _ps_function(server, 'Save-SnapshotSourceFile', 'server.ps1')
for needed in ['$copyHash = Normalize-FileHash (New-Sha256 $tmp)', '$finalHash = Normalize-FileHash (New-Sha256 $dest)', 'Register-RecentFileHash $dest $finalHash']:
    if needed not in _save_source:
        raise SystemExit(f'Save-SnapshotSourceFile must keep verifying copies and remember the verified hash: {needed}')
if 'Get-Sha256Reusing ([string]$state.sourcePath)' not in _ps_function(server, 'Capture-RenderInput', 'server.ps1'):
    raise SystemExit('Capture-RenderInput must not rehash a retained source verified moments ago')
if server.count('$sourceHash = Normalize-FileHash (Get-Sha256Reusing $inputPath)') != 3:
    raise SystemExit('Word/PDF/PowerPoint conversion must reuse the verified input hash')
# 描画環境の指紋は原稿×版ごとに持つ。一括変換の解析は全原稿の変換後なので、今の値は最後の原稿のもの。
for needed in ['function Register-RenderEnvironment', 'function Get-RenderEnvironmentFor', '$Script:RenderEnvironmentByVersion = @{}']:
    if needed not in server:
        raise SystemExit(f'per-source render environment missing: {needed}')
if server.count('Register-RenderEnvironment $') != 4:
    raise SystemExit('every converter must register its render environment before queuing the analysis')
for fn in ('Write-RenderRecord', 'Invoke-PostRenderAnalysis'):
    _body = _ps_function(server, fn, 'server.ps1')
    if 'CurrentRenderEnvFingerprint' in _body or 'Get-RenderEnvironmentFor' not in _body:
        raise SystemExit(f'{fn} must use the render environment of the analysed version')
# ローカルAPIのオリジン検証（別ポートのローカルページからのトークン悪用を防ぐ）
for needed in ['function Test-RequestOrigin', "Test-RequestOrigin $Context.Request", "invalid origin"]:
    if needed not in server:
        raise SystemExit(f'local API origin check missing: {needed}')
# 変換PDFのページ数メモ化（/api/state ごとの全PDF読み込みを防ぐ）
for needed in ['$Script:PdfPageCountCache', 'LastWriteTimeUtc.Ticks)"']:
    if needed not in server:
        raise SystemExit(f'pdf page count memoization missing: {needed}')
for needed in ['DIFF_TEXT_ROW_ITEM_LIMIT', 'const unique=[],buckets=new Map()',
               'function announceProgressMilestone', "history.replaceState(null, '', location.pathname)",
               "const stale=()=>serial!==diffDetailOpenSerial||!isDiffModalOpen()||diffViewState.workbookId!==id||diffDetailRequestPath()!==requestPath;",
               "catch(error){if(stale())return;renderDiffDetail({status:'failed'",
               'if(!activePackRecord())', 'let scanError = null']:
    if needed not in appjs:
        raise SystemExit(f'audit fix behavior missing: {needed}')
if 'if (hasJapanese && !isTechnical) return raw;' in appjs:
    raise SystemExit('userFriendlyError must reach the hint table for Japanese OS errors')
for needed in ['id="progress-announce"', 'role="progressbar"']:
    if needed not in html:
        raise SystemExit(f'progress accessibility markup missing: {needed}')
if 'id="progress-panel" class="progress-panel hidden" aria-live' in html:
    raise SystemExit('the progress panel must not be a live region (850ms polling floods the queue)')
if '.page-thumb-card.selected-row::after' not in css:
    raise SystemExit('thumbnail selection needs a non-color cue')


# 2026-08-09 distribution integrity manifest --------------------------------
launcher = (root/'app/launch.ps1').read_text(encoding='utf-8-sig')
packager = (root/'app/tools/package-release.ps1').read_text(encoding='utf-8-sig')

# 除外規則が片方だけ変わると、検証対象から外れたファイルが素通りする。
_excl_launcher = _ps_function(launcher, 'Test-IntegrityExcludedPath', 'launch.ps1')
_excl_packager = _ps_function(packager, 'Test-IntegrityExcludedPath', 'package-release.ps1')
if _excl_launcher.split() != _excl_packager.split():
    raise SystemExit('Test-IntegrityExcludedPath must stay identical in launch.ps1 and package-release.ps1')
for needed in ['function Test-StagedTreeIntegrity', "'hash-mismatch'", "'size-mismatch'",
               "'missing-file'", "'unexpected-file'", "'no-manifest'",
               'Test-StagedTreeIntegrity $stageApp', '$script:IntegrityFailure']:
    if needed not in launcher:
        raise SystemExit(f'staged tree integrity verification missing: {needed}')
# 完全性の不一致で共有コピーへフォールバックすると、改変されたツリーをそのまま実行する。
_catch = launcher.split('# Availability wins over speed', 1)[1].split('} finally {', 1)[0]
if 'exit 1' not in _catch or '$script:IntegrityFailure' not in _catch:
    raise SystemExit('integrity failure must abort the launch instead of falling back to the shared copy')
for needed in ['function Write-IntegrityManifest', 'integrity-manifest.json', 'Write-IntegrityManifest $stage']:
    if needed not in packager:
        raise SystemExit(f'integrity manifest generation missing: {needed}')
# マニフェストは削除処理の後に作らないと、削除済みファイルを記録して必ず検証が失敗する。
for flavor in ('New-SharedFolderRelease', 'New-ReleaseZip'):
    _body = _ps_function(packager, flavor, 'package-release.ps1')
    if 'Write-IntegrityManifest' not in _body:
        raise SystemExit(f'{flavor} must write an integrity manifest')
    if _body.index('Write-IntegrityManifest') < _body.index('Remove-ReleaseDevelopmentFiles'):
        raise SystemExit(f'{flavor} must write the manifest after the removal steps')
if '配布用の共有フォルダーは、発行者以外に対して読み取り専用' not in (root/'README.md').read_text(encoding='utf-8-sig'):
    raise SystemExit('README must state the read-only share requirement (the manifest cannot stop a full-share writer)')


# 2026-08-09 sheet rename / hide must not drop page settings ----------------
_sync = _ps_function(server, 'Update-WorkbookPagesFromInspection', 'server.ps1')
if '$PresentSheetNames = $null' not in _sync:
    raise SystemExit('page sync must accept the hidden-inclusive sheet list')
for needed in ["Set-NoteProperty $page 'sheetHidden' $true", '$renameBySheetKey',
               "Set-NoteProperty $page 'renamedFromSheetName' $previousSheet",
               "Save-LayoutSnapshot $Language $packId 'source-sheets-changed' $Structure"]:
    if needed not in _sync:
        raise SystemExit(f'sheet rename/hide handling missing: {needed}')
# 復元ポイントは pages を差し替える前に取らないと、消えた状態が保存される。
if _sync.index('Save-LayoutSnapshot') > _sync.index('$Structure.pages = $pages'):
    raise SystemExit('the layout snapshot must be taken before the removal is committed')
# 位置もA1見出しも一致しない新規シートを引き継ぎ扱いにすると、無関係なページへ
# 配置と使用ページ範囲が移る。手掛かりなしの1対1対応付けを許さない。
if '$pool.Count -eq 1 -and $newSheets.Count -eq 1' in _sync:
    raise SystemExit('rename re-matching must require a sheetIndex or detectedTitle match')
# Excel経路の呼び出しは、非表示を含む全シート名を渡すこと。
_excel_calls = [line for line in server.splitlines() if 'Update-WorkbookPagesFromInspection' in line and 'function ' not in line]
for line in _excel_calls:
    if '$inspected' in line or '$wb @()' in line or '$x[0] @()' in line:
        if '$allSheetNames' not in line:
            raise SystemExit(f'Excel page sync must pass the hidden-inclusive sheet list: {line.strip()[:90]}')


# 2026-08-09 optimistic locking for the page board --------------------------
for needed in ['function Get-PageLayoutFingerprint', 'function New-StructureConflictError',
               'function Test-StructureConflictError', 'function Get-RequestedBaseLayout',
               "'reportBinderConflict'", 'layoutFingerprints = $layoutFingerprints']:
    if needed not in server:
        raise SystemExit(f'page layout optimistic locking missing: {needed}')
_locked = _ps_function(server, 'Update-StructureLocked', 'server.ps1')
for needed in ['$BaseLayout', '$LayoutScope', "$result['layoutFingerprint']"]:
    if needed not in _locked:
        raise SystemExit(f'Update-StructureLocked must support layout-scoped conflicts: {needed}')
# 配置を変えない書き込み（更新スキャン等）で指紋が動くと、衝突していない操作まで拒否する。
_fingerprint = _ps_function(server, 'Get-PageLayoutFingerprint', 'server.ps1')
for forbidden in ("'status'", "'title'", "'contentPdf'", 'updatedAt'):
    if forbidden in _fingerprint:
        raise SystemExit(f'the layout fingerprint must not depend on {forbidden} (background writes would false-conflict)')
for needed in ("'volume'", "'order'", "'enabled'", 'Resolve-PageId'):
    if needed not in _fingerprint:
        raise SystemExit(f'the layout fingerprint must cover {needed}')
for flavor in ('Reorder-Pages', 'Update-Page'):
    _body = _ps_function(server, flavor, 'server.ps1')
    if 'Get-RequestedBaseLayout' not in _body or '$baseLayout $requestedScope' not in _body:
        raise SystemExit(f'{flavor} must forward the caller layout fingerprint')
# 見開きの試算は保存しない。検証は確定（Reorder-Pages）と同じ関数を通す。
_spread_preview = _ps_function(server, 'Get-SpreadPreview', 'server.ps1')
for forbidden in ('Update-StructureLocked', 'Write-StructureUnlocked', 'Save-LayoutSnapshot', 'Mark-VolumeNeedsRebuild', 'Get-Structure '):
    if forbidden in _spread_preview:
        raise SystemExit(f'the spread preview must not save or touch the shared structure cache: {forbidden}')
for needed in ('Read-StructureUnlocked', 'Assert-PageReorderRequest', 'Set-PageReorderPlacement', 'Get-PageLayoutFingerprint', 'New-StructureConflictError', 'Get-RequestedBaseLayout'):
    if needed not in _spread_preview:
        raise SystemExit(f'the spread preview is missing {needed}')
if 'Assert-PageReorderRequest' not in _ps_function(server, 'Reorder-Pages', 'server.ps1'):
    raise SystemExit('Reorder-Pages must share the reorder validation with the spread preview')
# ,@() で返すと呼び出し側の @(...) が配列を1要素に包み、2出力先以上の並べ替えで
# Mark-VolumeNeedsRebuild に連結された出力先名が渡る。
if 'return ,@($affected)' in _ps_function(server, 'Set-PageReorderPlacement', 'server.ps1'):
    raise SystemExit('Set-PageReorderPlacement must stream the affected volumes, not wrap them with ,@()')
# 変換PDFが見つからないページを manifest に入れると、頁数1の物理ページとして数えられ、
# 試算の unknownPageIds から漏れる。catch で $full を空に戻す。
if "catch{$full='';$blockers.Add([ordered]@{code='content-file-missing'" not in _ps_function(server, 'Get-FinalBuildInputSnapshot', 'server.ps1'):
    raise SystemExit('Get-FinalBuildInputSnapshot must not add pages whose content PDF is missing to the manifest')
_spread_route = server.split("$path -eq '/api/v2/outputs/spread-preview'", 1)[1].split('\n        if ($method', 1)[0]
for needed in ('ConvertTo-PageReorderVolumes', "Test-ConfigHasKey $body 'baseLayout'", 'Get-SpreadPreview $language $request'):
    if needed not in _spread_route:
        raise SystemExit(f'the spread preview route is missing {needed}')
if '409' not in server or "code = 'structure-conflict'" not in server:
    raise SystemExit('a layout conflict must answer 409 with a structure-conflict code')
for needed in ['function activeLayoutFingerprint', 'function rememberLayoutFingerprint',
               'function handlePageLayoutConflict', 'function handlePageSettingsConflict',
               "err.code = String(data.code || '')", 'body.baseLayout=base']:
    if needed not in appjs:
        raise SystemExit(f'client-side conflict handling missing: {needed}')
# 保存成功後に指紋を進めないと、自分の直前の変更を他タブの変更と誤認して2回目が必ず失敗する。
_apply = appjs.split('function applyPageMutationResult', 1)[1].split('\nfunction ', 1)[0]
if 'rememberLayoutFingerprint' not in _apply:
    raise SystemExit('applyPageMutationResult must advance the stored layout fingerprint')
for needed in ['advanceFinalReadinessEpoch()', 'state.packProgress=mutationState.packProgress',
               'state.finalReadiness=Object.assign', 'renderDashboardOverview()',
               'renderFinalOverview()', 'renderVolumeLinks()']:
    if needed not in _apply:
        raise SystemExit(f'page mutation must synchronize dashboard/final state: {needed}')
_readiness_loader = appjs.split('async function loadFinalReadiness', 1)[1].split('\nfunction ', 1)[0]
for needed in ['finalReadinessInFlight.get(key)', 'finalReadinessInFlight.set(requestKey',
               'requestEpoch!==finalReadinessEpoch', 'finalReadinessKey()!==requestKey']:
    if needed not in _readiness_loader:
        raise SystemExit(f'final readiness request isolation missing: {needed}')
if 'const finalReadinessInFlight = new Map()' not in appjs:
    raise SystemExit('final readiness requests must be keyed by pack')
_refresh_state = appjs.split('async function refresh(', 1)[1].split('\nasync function ', 1)[0]
for needed in ['authoritativeReadiness', 'delete retained[carriedKey]', 'await loadFinalReadiness({render:false})']:
    if needed not in _refresh_state:
        raise SystemExit(f'authoritative custom-pack refresh missing: {needed}')
for conflict_name, end_marker in [('handlePageLayoutConflict','\nfunction saveBoardOrder'),('handlePageSettingsConflict','\nfunction pageSettingsBody')]:
    conflict_block = appjs.split(f'async function {conflict_name}',1)[1].split(end_marker,1)[0]
    if 'authoritativeReadiness:true' not in conflict_block:
        raise SystemExit(f'{conflict_name} must refresh custom-pack readiness')
_restore_layout = appjs.split('async function previewLayoutRestore',1)[1].split('\nfunction volumeLabel',1)[0]
for needed in ['applyPageMutationResult(res)', 'authoritativeReadiness:true']:
    if needed not in _restore_layout:
        raise SystemExit(f'layout restore state synchronization missing: {needed}')

_v2_state = server.split('function Get-V2StatePayload',1)[1].split('\nfunction ',1)[0]
for needed in ['Get-FinalBuildReadiness', '$finalReadiness $packId']:
    if needed not in _v2_state:
        raise SystemExit(f'custom pack readiness missing from V2 mutation state: {needed}')
for route_marker in ["$path -eq '/api/pages/reorder'", "$path -in @('/api/pages/sort-by-numeric-sheet','/api/pages/sort-by-sheet')", "$path -eq '/api/pages/update'"]:
    route_block = server.split(route_marker,1)[1].split('\n        if ',1)[0]
    if 'Get-V2StatePayload $language' not in route_block:
        raise SystemExit(f'page mutation route must return synchronized state: {route_marker}')
if appjs.count("e.code==='structure-conflict'") + appjs.count("error.code==='structure-conflict'") < 4:
    raise SystemExit('every page-mutating call site must handle the conflict response')


# 2026-08-09 changing the source folder is a workspace switch ---------------
_choose = appjs.split('async function chooseSubmissionFolder(', 1)[1].split('\nasync function ', 1)[0]
for needed in ['confirmAction({', '資料フォルダーを変更しますか？', 'danger:true', 'if(!accepted)return;',
               'const previousFolder=', '前のフォルダーに戻す']:
    if needed not in _choose:
        raise SystemExit(f'source folder change guard missing: {needed}')
# 初回設定は既存の一式が無いので、確認を挟むと最初の一歩が増えるだけになる。
if 'if (replacingExistingFolder) {' not in _choose:
    raise SystemExit('the confirmation must apply only when an existing folder is being replaced')
if 'function restorePreviousSubmissionFolder' not in appjs:
    raise SystemExit('the previous source folder must remain reachable after the switch')


# 2026-08-09 final PDF output runs as a cancellable job ---------------------
for needed in ['function Start-FinalBuildJob', 'function Invoke-FinalBuildJobFromFile',
               'function Read-FinalJobStatus', 'function Request-FinalJobCancellation',
               'function Get-ActiveFinalJobStatus', 'function Report-FinalBuildPhase',
               "'/api/v2/outputs/build/status'", "'/api/v2/outputs/build/cancel'",
               '[string]$FinalJobPath', 'Invoke-FinalBuildJobFromFile $FinalJobPath']:
    if needed not in server:
        raise SystemExit(f'final build job plumbing missing: {needed}')
# 出力を要求の中で完結させると、直列処理のサーバーでは進捗も中止も受け取れない。
_build_route = server.split("$path -eq '/api/v2/outputs/build') {", 1)[1].split('if ($method', 1)[0]
if 'Start-FinalBuildJob' not in _build_route or 'Build-DocumentPackPdf' in _build_route:
    raise SystemExit('/api/v2/outputs/build must hand off to a background job, not build inline')
# 組み込みパックの一括出力は準トランザクションのまま。1冊ずつのループに落とすと
# 「本体だけ成功する」状態が復活する。
_job_runner = _ps_function(server, 'Invoke-FinalBuildJobFromFile', 'server.ps1')
if 'Invoke-FinalBuildTransaction' not in _job_runner or '$isTransactionalAll' not in _job_runner:
    raise SystemExit('the built-in all-targets build must stay transactional inside the job')
if 'Test-FinalJobCancellationRequested' not in _job_runner:
    raise SystemExit('the job runner must honour a cancellation request')
for needed in ['async function runFinalBuildJob', 'function updateFinalProgressPanel',
               'async function cancelActiveFinalJob', 'let activeFinalJobId',
               '/api/v2/outputs/build/status?jobId=']:
    if needed not in appjs:
        raise SystemExit(f'final build progress UI missing: {needed}')
if 'if(activeFinalJobId)return void cancelActiveFinalJob();' not in appjs:
    raise SystemExit('the shared cancel button must route to whichever job is running')
# 進捗パネルを出す以上、runBusy の4秒で消えるトーストと二重に出さない。
for fn in ('buildVolume', 'buildAllVolumes'):
    _body = appjs.split(f'async function {fn}(', 1)[1].split('\nasync function ', 1)[0]
    if 'runFinalBuildJob' not in _body:
        raise SystemExit(f'{fn} must go through the job flow')
    if '}, false);' not in _body and '},false);' not in _body:
        raise SystemExit(f'{fn} must suppress the generic processing toast while the progress panel is shown')
if '/api/v2/outputs/build/status' not in (root/'docs/API.md').read_text(encoding='utf-8-sig'):
    raise SystemExit('the new output job endpoints must be documented')


# 2026-08-09 page board delegation / render cost ----------------------------
_attach = appjs.split('function attachBoardEvents() {', 1)[1].split('\n}', 1)[0]
# 行ごとにリスナーを張り直すと、174ページで1描画あたり約1,400個のクロージャになる。
for forbidden in ("addEventListener('pointerdown'", "addEventListener('keydown'", "addEventListener('click'"):
    if forbidden in _attach:
        raise SystemExit(f'attachBoardEvents must not bind per row/element: {forbidden}')
for needed in ['function delegateBoardEvents', 'let boardEventsDelegated', 'function handleBoardRowKeydown']:
    if needed not in appjs:
        raise SystemExit(f'page board event delegation missing: {needed}')
# blur は伝播しないので、委譲では focusout を使う必要がある。
if "box.addEventListener('focusout'" not in appjs:
    raise SystemExit('delegated page-title saving must use focusout (blur does not bubble)')
# 検索のたびに盤面を作り直すと、描画キューごと捨てて進行中のPDF描画を巻き戻す。
if 'pageSearchDebounceTimer' not in appjs:
    raise SystemExit('the page search input must be debounced')
# 絞り込みで隠れるページも data-page-id は DOM に残す。collectBoardVolumes が
# 並び順をDOMから絶対値で読むため、消すと隠れたページを欠いた並びを保存してしまう。
for needed in ['function filteredOutPageHtml', 'if(filteredOut)return filteredOutPageHtml(resolvedPageId(p),true);',
               'if(filteredOut)return filteredOutPageHtml(resolvedPageId(p),false);']:
    if needed not in appjs:
        raise SystemExit(f'filtered-out pages must collapse to an id-only carrier: {needed}')
if 'data-page-id="${escapeAttr(pid)}"' not in appjs.split('function filteredOutPageHtml', 1)[1].split('\n}', 1)[0]:
    raise SystemExit('the filtered-out carrier must keep data-page-id so the saved order stays complete')
# ドラッグ中の pointermove は1フレーム1回に束ねる。
_drag = appjs.split('function beginPointerPageDrag(', 1)[1].split('\nfunction ', 1)[0]
for needed in ['requestAnimationFrame(applyMove)', 'cancelAnimationFrame(moveFrame)']:
    if needed not in _drag:
        raise SystemExit(f'the drag move handler must be rAF-throttled: {needed}')
# 画面外のサムネイルcanvasを解放する（A4縦1枚で約1.09MB）。
if 'function releasePageThumbnailCanvas' not in appjs:
    raise SystemExit('off-screen thumbnail canvases must be released')
_release = appjs.split('function releasePageThumbnailCanvas(', 1)[1].split('\n}', 1)[0]
if "!=='ready'" not in _release:
    raise SystemExit('an in-flight thumbnail render must not be discarded by the release path')
if 'pageThumbnailObserver.unobserve' in appjs:
    raise SystemExit('the thumbnail observer must keep watching so re-entry redraws released canvases')
# サムネイルは変換PDFの文書をキャッシュから借りて描く。描くたびに getDocument/destroy しない。
_build_thumbnail = appjs.split('async function buildPageThumbnail(', 1)[1].split('\nfunction ', 1)[0]
for needed in ['acquirePageDocument(page)', 'release();']:
    if needed not in _build_thumbnail:
        raise SystemExit(f'page thumbnails must share the cached converted PDF document: {needed}')
for banned in ['getDocument(', 'destroy']:
    if banned in _build_thumbnail:
        raise SystemExit(f'page thumbnails must not fetch or destroy the document per page: {banned}')
if 'if(!canvas.dataset.thumbnailState){dequeuePageThumbnail(canvas);return;}' not in _release:
    raise SystemExit('an off-screen thumbnail that has not started must leave the render queue')
for needed in ['clearPageLayoutHistory();clearPageDocumentCache();', 'clearDiffBrowserResources(true); clearPageDocumentCache();']:
    if needed not in appjs:
        raise SystemExit(f'cached page documents must be released on pack switch and page hide: {needed}')
# サムネイルは使用ページ範囲の先頭ページを描く（1枚目固定にしない）。複数ページの項目は「全N枚」。
_thumb_card = appjs.split('function pageThumbnailHtml(', 1)[1].split('\nfunction ', 1)[0]
for needed in ['data-thumbnail-page="${escapeAttr(pageFirstSourcePage(p))}"', 'page-thumb-parts']:
    if needed not in _thumb_card:
        raise SystemExit(f'thumbnails must draw the first page of the used range and show the part count: {needed}')
if '.page-thumb-parts{' not in css:
    raise SystemExit('the thumbnail part count badge needs its style')
# 見開きの頁・左右は今までどおりサーバー値（buildSpreadLayout）。枚数のバッジは頁・左右を使わない。
_part_counts = appjs.split('function pagePartCountsFromPhysicalPages(', 1)[1].split('\nfunction ', 1)[0]
for banned in ['outputPageNumber', 'side', 'spreadIndex']:
    if banned in _part_counts:
        raise SystemExit(f'the thumbnail part count must not depend on page numbers or sides: {banned}')
# PDFイメージ表示の頁数表と並び（UIなし）。頁・左右は持たず、見開きの buildSpreadLayout は
# 今までどおりサーバー値（physicalPages）だけで頁・左右を決める。
for _name in ['collectPdfImagePageCounts', 'buildPdfImageLayout']:
    _body = appjs.split(f'function {_name}(', 1)[1].split('\nfunction ', 1)[0]
    for banned in ['outputPageNumber', 'side', 'spreadIndex']:
        if banned in _body:
            raise SystemExit(f'{_name} must not depend on page numbers or sides: {banned}')
_pdf_image_counts = appjs.split('function collectPdfImagePageCounts(', 1)[1].split('\nfunction ', 1)[0]
for needed in ["'server'", "'observed'", "'unknown'", 'isLatestPdfWorkbook(workbook)', 'pageFirstSourcePage(page)', 'pageLastSourcePage(page)']:
    if needed not in _pdf_image_counts:
        raise SystemExit(f'the PDF image page count table is incomplete: {needed}')
if 'PdfImage' in appjs.split('function buildSpreadLayout(', 1)[1].split('\nfunction ', 1)[0]:
    raise SystemExit('buildSpreadLayout must keep using only the server physicalPages')
# PDFイメージ表示（見るだけ）。表示切替は4つ。見るだけの判定は isReadOnlyBoardView に共通化し、
# ドラッグ・Alt+矢印・Undo の before・readiness 読み直し時の描き直しで見開きと同じ扱いにする。
_view_switch = html.split('class="segmented page-view-switch"', 1)[1].split('</div>', 1)[0]
for needed in ['id="page-view-thumbnail-btn"', 'id="page-view-detail-btn"', 'id="page-view-spread-btn"', 'id="page-view-pdf-btn"']:
    if needed not in _view_switch:
        raise SystemExit(f'the page view switch must have four buttons: {needed}')
if _view_switch.count('<button ') != 4:
    raise SystemExit('the page view switch must have exactly four buttons')
if '<symbol id="i-pdf-pages"' not in html or 'page-keyboard-hint-pdf' not in html:
    raise SystemExit('the PDF image view needs its icon and keyboard hint')
if "bind('page-view-pdf-btn','click',()=>setPageBoardView('pdf'))" not in appjs:
    raise SystemExit('the PDF image button must switch the board view')
if "function isReadOnlyBoardView(view=pageBoardView){return view==='spread'||view==='pdf';}" not in appjs:
    raise SystemExit('the read-only board view check must cover spread and pdf')
for _name, needed in [('beginPointerPageDrag', 'if (isReadOnlyBoardView()) return;'),
                      ('handleBoardRowKeydown', 'isReadOnlyBoardView()&&e.altKey'),
                      ('movePageIdsToVolume', 'isReadOnlyBoardView()?pageVolumesFromState():collectBoardVolumes()'),
                      ('renderSpreadBoardIfVisible', 'isReadOnlyBoardView()')]:
    if needed not in appjs.split(f'function {_name}(', 1)[1].split('\nfunction ', 1)[0]:
        raise SystemExit(f'{_name} must use the shared read-only board check: {needed}')
if "pageBoardView === 'spread') return;" in appjs or "pageBoardView==='spread'&&e.altKey" in appjs:
    raise SystemExit('drag/Alt+arrow must not be stopped only in the spread view (PDF image is read-only too)')
for needed in ["saved === 'pdf'", "view === 'pdf'"]:
    if needed not in appjs:
        raise SystemExit(f'the PDF image view must be restorable and selectable: {needed}')
_pdf_volume = appjs.split('function pdfImageVolumeContentHtml(', 1)[1].split('\nfunction ', 1)[0]
for needed in ['spread-lane-index', 'buildPdfImageLayout(laneIds,pdfImagePageCounts', 'pdf-image-list', 'data-set-page-board-view="spread"']:
    if needed not in _pdf_volume:
        raise SystemExit(f'the PDF image volume is incomplete: {needed}')
_pdf_sheet = appjs.split('function pdfImageSheetHtml(', 1)[1].split('\nfunction ', 1)[0]
for needed in ['data-page-thumbnail=', 'data-thumbnail-page="${escapeAttr(entry.sourcePdfPageNumber)}"', 'data-thumbnail-allow-stale="1"']:
    if needed not in _pdf_sheet:
        raise SystemExit(f'PDF image sheets must draw the used page and allow stale PDFs: {needed}')
for banned in ['outputPageNumber', 'side', 'spreadIndex', 'data-volume', 'page-row']:
    if banned in _pdf_sheet.replace('new-page-row', '') or banned in _pdf_volume.replace('data-volume="${escapeAttr(volume)}" hidden', ''):
        raise SystemExit(f'PDF image sheets must not show page numbers/sides or act as reorderable cards: {banned}')
_pump = appjs.split('function pumpPageThumbnailQueue(', 1)[1].split('\nfunction ', 1)[0]
if '(pagePreviewAvailable(page)||(canvas.dataset.thumbnailAllowStale&&page.contentPdf))' not in _pump:
    raise SystemExit('only canvases marked allow-stale may draw an outdated converted PDF')
if 'schedulePdfImageCountRefresh()' not in _pump:
    raise SystemExit('a newly learned page count must redraw the PDF image view')
_render_pages = appjs.split('function renderPages() {', 1)[1].split('\nfunction ', 1)[0]
for needed in ["pageBoardView==='pdf'?collectPdfImagePageCounts(", 'pdfImageCountsSignature(pdfImagePageCounts)', "'pdf-image-board'", 'isReadOnlyBoardView()?spreadReadinessSignature():null']:
    if needed not in _render_pages:
        raise SystemExit(f'renderPages must build and track the PDF image page counts: {needed}')
for needed in ['.pdf-image-board{', '.pdf-image-list{', '.pdf-image-sheet{', '.pdf-image-stale', '.pdf-image-unknown', '.pdf-image-paper-missing', '.pdf-image-file-break{', 'content-visibility:auto']:
    if needed not in css:
        raise SystemExit(f'the PDF image view needs its style: {needed}')
if 'three' in appjs.split('// ---- PDFイメージ（見るだけ） ----', 1)[1].split('\n// 位置を指定した移動の before/after', 1)[0].lower() or 'webgl' in appjs.lower():
    raise SystemExit('the PDF image view must stay on canvas 2D / DOM (no three.js / WebGL)')
# 横パネル「PDFイメージを横に表示」（操作しながら見る）。並びは盤面のDOMから読み、ドラッグ・キー操作の
# 直後（保存前）・描き直し・選択・readiness の到着・頁数が分かったときに rAF で組み直す。
for _name, needed in [('scheduleBoardSave', 'schedulePdfImagePaneRefresh(collectBoardVolumes());'),
                      ('renderPages', 'schedulePdfImagePaneRefresh();'),
                      ('syncPageSelectionUi', 'schedulePdfImagePaneRefresh();'),
                      ('renderSpreadBoardIfVisible', 'schedulePdfImagePaneRefresh();'),
                      ('pumpPageThumbnailQueue', 'schedulePdfImagePaneRefresh();'),
                      ('syncPageBoardViewControls', 'syncPdfImagePaneControls();')]:
    if needed not in appjs.split(f'function {_name}(', 1)[1].split('\nfunction ', 1)[0]:
        raise SystemExit(f'{_name} must keep the PDF image side pane in step: {needed}')
_save_head = appjs.split('function scheduleBoardSave(', 1)[1].split('\nfunction ', 1)[0]
if _save_head.index('schedulePdfImagePaneRefresh(') > _save_head.index('saveBoardOrder()'):
    raise SystemExit('the side pane must follow the board order before the save request starts')
_pane_schedule = appjs.split('function schedulePdfImagePaneRefresh(', 1)[1].split('\nfunction ', 1)[0]
if 'requestAnimationFrame(' not in _pane_schedule or 'collectBoardVolumes()' not in _pane_schedule:
    raise SystemExit('the side pane refresh must be rAF-batched and read the board DOM order')
_pane_render = appjs.split('function renderPdfImagePane(', 1)[1].split('\nfunction ', 1)[0]
for needed in ['pdfImagePaneTargetVolume(volumes)', 'collectPdfImagePageCounts(', 'buildPdfImageLayout(laneIds,counts']:
    if needed not in _pane_render:
        raise SystemExit(f'the side pane must build the physical page order like the PDF image view: {needed}')
_pane_sheet = appjs.split('function pdfImagePaneSheetHtml(', 1)[1].split('\nfunction ', 1)[0]
for banned in ['data-volume', 'page-row', 'data-page-id', 'outputPageNumber', 'side', 'spreadIndex']:
    if banned in _pane_sheet.replace('data-pane-page-id', '') or banned in _pane_render:
        raise SystemExit(f'side pane sheets must not be read as board lanes or show page numbers/sides: {banned}')
_pane_observe = appjs.split('function observePdfImagePaneThumbnails(', 1)[1].split('\nfunction ', 1)[0]
if 'root:pane' not in _pane_observe or 'unobserve' in _pane_observe:
    raise SystemExit('the side pane needs its own thumbnail observer rooted at the pane')
_prepare = appjs.split('function preparePageThumbnails(', 1)[1].split('\nfunction ', 1)[0]
for needed in ["!canvas.closest('#page-pdf-image-pane')", 'pdfImagePaneObserveDirty=true']:
    if needed not in _prepare:
        raise SystemExit(f'board thumbnails and side pane thumbnails must be observed separately: {needed}')
_pane_markup = html.split('id="page-board-layout"', 1)[1].split('</section>', 1)[0]
for needed in ['<div id="page-board"></div>', '<aside id="page-pdf-image-pane"', ' hidden></aside>']:
    if needed not in _pane_markup:
        raise SystemExit(f'the side pane must sit next to #page-board, outside it: {needed}')
if 'id="page-pdf-pane-toggle"' not in html.split('id="page-command-bar"', 1)[1].split('id="page-volume-tabs"', 1)[0]:
    raise SystemExit('the side pane toggle belongs to the page command bar')
if 'id="page-pdf-pane-toggle"' in html.split('class="toolbar page-filter-tools"', 1)[1].split('class="toolbar page-selection-tools"', 1)[0]:
    raise SystemExit('the side pane toggle must stay visible while pages are selected')
if "sessionStorage.getItem('ReportBinderPdfImagePane')" not in appjs or 'PDF_IMAGE_PANE_MIN_WIDTH = 1100' not in appjs:
    raise SystemExit('the side pane toggle must persist per session and stay off on narrow screens')
# 2026-10-30 既定で表示する。'0'（利用者が閉じた）ときだけ閉じたまま、読めなければ表示する。
_pane_default = appjs.split('function readPdfImagePaneEnabled(', 1)[1].split('\nfunction ', 1)[0] if 'function readPdfImagePaneEnabled(' in appjs else ''
if "!=='0'" not in _pane_default or 'catch{return true;}' not in _pane_default or 'let pdfImagePaneEnabled = readPdfImagePaneEnabled();' not in appjs:
    raise SystemExit("the side pane must be on by default and off only when '0' is saved")
for needed in ['.page-board-layout.with-pdf-pane{', '.page-pdf-image-pane{', '#page-pdf-image-pane[hidden]{display:none}', '@media(max-width:1099px){.page-pdf-image-pane{display:none}']:
    if needed not in css:
        raise SystemExit(f'the side pane needs its two-column style: {needed}')

# --- はじめて開いた人が最初に見る画面で見つかった欠陥 (2026-08-15) ---

# .modal-card は width:min(1100px,92vw);height:88vh を持つ。個別ダイアログの寸法を
# 単一クラスで書くと、CSSの後勝ちで .modal-card が勝ってしまう。実際に
# .pack-editor-dialog がこれで無効化され、名前を1つ入れるだけの一式作成が
# 1100x88vh の箱で開き、ボタンの下に空白が370px残っていた。順序に依存しない
# 書き方(.modal-card との2クラス)を強制する。
_modal_variants = sorted({m for m in re.findall(r'class="modal-card ([a-z0-9-]+)"', html)})
if not _modal_variants:
    raise SystemExit('modal-card variants must exist for the dialog sizing check to mean anything')
for _variant in _modal_variants:
    if not re.search(r'\.' + re.escape(_variant) + r'\{[^}]*(?:width|height)\s*:', css):
        continue  # 寸法を上書きしていないダイアログ(.modal-card の既定で開く)は対象外
    if not re.search(r'\.modal-card\.' + re.escape(_variant) + r'\{', css):
        raise SystemExit(f'.{_variant} sizes a modal but is not written as .modal-card.{_variant}, so .modal-card wins by source order')

# 一度もPDF化していない原稿に「原稿更新あり／再作成」と出していた。登録直後の全件が
# これになるため、はじめて使う人は身に覚えのない更新を告げられる。
_pdf_cell = appjs.split('function workbookPdfStatusCell(', 1)[1].split('\nfunction ', 1)[0]
if "badge('未変換'" not in _pdf_cell:
    raise SystemExit('a source that was never rendered must not be reported as an update to re-apply')
# 説明の文中にも同じ語が出るので、実際に描く badge() の位置どうしで順序を見る。
if _pdf_cell.index("badge('未変換'") > _pdf_cell.index("badge('原稿更新あり'"):
    raise SystemExit('the never-rendered branch must come before the stale-render branch')

# ページを動かしたあとに上のステップ表示だけが取り残され、全ページを出力先へ移しても
# 「!」、全ページを未振り分けへ戻しても「✓」のままだった。
_mutation = appjs.split('function applyPageMutationResult(', 1)[1].split('\nfunction ', 1)[0]
if 'renderStepBar()' not in _mutation:
    raise SystemExit('moving pages must refresh the step bar, not only the nav badges')

# 空配列を式のまま JSON へ渡すと PowerShell が $null へ展開し "files":{} になる。
# 画面は asArray() で1件と数え、0件のときだけ出る案内へ到達できなくなる。
_files_route = server.split("$path -eq '/api/submission-files'", 1)[1].split('return', 1)[0]
if 'Get-SourceCandidates' in _files_route and '$null -eq' not in _files_route:
    raise SystemExit('/api/submission-files must guard the empty list so it serializes as [] and not {}')
# ガードを書いてあることだけを見ていると、応答側が別の式へ戻された改変を素通りする。
# 実際に files へ渡している値が、ガードを通った変数そのものであることまで固定する。
if 'files = $sourceFiles }' not in _files_route:
    raise SystemExit('/api/submission-files must return the guarded variable, not a fresh expression')

# 同じ展開が「フォルダーを選ぶ」の経路にも残っていた。こちらが利用者の主経路で、
# 1件と数えられると app.js の `if (!availableFiles.length) await loadFilesSilently()`
# が偽になり、取り直しもされないまま存在しない1件が並ぶ。
# 取り消し分岐の return より後ろにあるため、次の経路までを範囲にする。
_select_route = server.split("$path -eq '/api/submission/select-and-start'", 1)[1].split(
    "$path -eq '/api/dialog/folder'", 1)[0]
if 'Get-SourceCandidates' not in _select_route:
    raise SystemExit('/api/submission/select-and-start must list the folder it just selected')
if '$null -eq $selectedFiles' not in _select_route:
    raise SystemExit('/api/submission/select-and-start must guard the empty list so it serializes as [] and not {}')
if 'files = $selectedFiles }' not in _select_route:
    raise SystemExit('/api/submission/select-and-start must return the guarded variable, not a fresh expression')

# 診断の容量は AvailableFreeSpace(空き容量)。「使用容量」と書くと逆の意味になる。
if '使用容量' in appjs:
    raise SystemExit('free disk space must not be labelled as used capacity')

# --- Excel strict numeric-sheet selection / page organizer (2026-08-17) ---
# The feature intentionally has two independent, explicit paths: a persisted
# per-source render mode and a one-shot page-layout organizer. Keep both paths
# visible in the static gate so a future refactor cannot silently make numeric
# mode global, trim names, or bypass the existing optimistic-lock reorder API.
for needed in [
    'function Normalize-ExcelSheetSelection',
    "function Test-StrictNumericSheetName",
    "^[0-9]+$",
    "lastRenderedSheetSelectionMode",
    "excelSheetSelectionMode",
    "sheetSelectionByWorkbook",
    'Remove-SheetSelectionExcludedPages',
    'Remove-SheetSelectionResiduePages',
    "PDFやページ構成は変更していません",
    "sheetSelectionExcluded",
    "noNumericTarget",
    "function collectNumericSheets",
    "function compareNumericSheetPages",
    "function compareAsciiNumericText",
    "/api/v2/items/reorder",
    "confirmAction({",
    "pageVolumeSnapshotsEqual(normalizedBefore,normalizedAfter)",
    "page?.sheetHidden!==true",
    "sourceTypeValue(workbook)!=='excel'"
]:
    if needed not in server and needed not in appjs:
        raise SystemExit(f'numeric-sheet selection regression coverage missing: {needed}')
_numeric_render = server.split('function Render-Workbook(', 1)[1].split('\nfunction ', 1)[0]
for needed in ["$ExcelSheetSelection -eq 'numeric-only'", 'targetSheetNames.Count -eq 0', 'Update-WorkbookPagesFromInspection', 'Remove-SheetSelectionExcludedPages']:
    if needed not in _numeric_render:
        raise SystemExit(f'numeric-only render safety missing: {needed}')
# 対象外になったシートのページは未振り分けへ戻さずページ構成から外す。戻すと
# PDF化済みだったシートだけが「出力しない」ページとして残り続けた。
_numeric_excluded = server.split('function Remove-SheetSelectionExcludedPages', 1)[1].split('\nfunction ', 1)[0]
if '$Structure.pages = @($kept)' not in _numeric_excluded or "volume' 'none" in _numeric_excluded:
    raise SystemExit('excluded sheet pages must be removed, not parked in the unassigned lane')
if "Remove-SheetSelectionResiduePages $Language $structure" not in server.split('function Initialize-Or-MigrateStructure', 1)[1].split('\nfunction ', 1)[0]:
    raise SystemExit('leftover excluded pages from older builds must be cleaned when the workspace is opened')
_numeric_job = server.split('function Invoke-RenderJobFromFile', 1)[1].split('\nfunction ', 1)[0]
if 'sheetSelectionByWorkbook' not in _numeric_job or 'Render-Source $language $id $excel $true $callback' not in _numeric_job:
    raise SystemExit('render jobs must pin and pass sheet selection mode through Render-Source')
_numeric_ui = appjs.split('async function collectNumericSheets', 1)[1].split('\n\n\nasync function sortPagesBySheet', 1)[0]
if 'numeric.sort(compareNumericSheetPages)' not in _numeric_ui or 'desired.none=' not in _numeric_ui:
    raise SystemExit('numeric page organizer must sort numeric pages and move excluded Excel pages to none')
for needed in ['requestBaseLayout=activeLayoutFingerprint(requestPackId)',
               'if(requestBaseLayout)body.baseLayout=requestBaseLayout']:
    if needed not in _numeric_ui:
        raise SystemExit(f'numeric organizer proposal/baseLayout capture is unsafe: {needed}')
if 'latestBaseLayout' in _numeric_ui:
    raise SystemExit('numeric organizer must not pair an old confirmed proposal with a newer fingerprint')
if 'collect-numeric-sheets-btn' not in html or 'data-source-sheet-selection' not in appjs:
    raise SystemExit('numeric-sheet UI controls are missing')
numeric_regression = subprocess.run([sys.executable, str(root / 'tests/numeric-sheet-selection-regression.py')], capture_output=True, text=True)
if numeric_regression.returncode != 0:
    raise SystemExit('numeric-sheet selection regression failed: ' + (numeric_regression.stdout + numeric_regression.stderr).strip())

# ページ構成のレーン以外が data-volume を持つと、並べ替えが保存されずPDFが変更前の構成で
# 作られる。実物の関数を偽のDOMで動かして確かめる。
_node = shutil.which('node')
if _node is None:
    raise SystemExit('node is required for the page-board lanes regression')
lanes_regression = subprocess.run([_node, str(root / 'tests/page-board-lanes-regression.mjs')], capture_output=True, text=True, encoding='utf-8')
if lanes_regression.returncode != 0:
    raise SystemExit('page-board lanes regression failed: ' + (lanes_regression.stdout + lanes_regression.stderr).strip())
# 並べ替えの保存に1回失敗しただけで、元に戻す・並べ替え・一式の切り替えが止まり続けない
# こと（H-4）。実物の saveBoardOrder() を、api() を差し替えて動かす。
save_queue_regression = subprocess.run([_node, str(root / 'tests/page-board-save-queue-regression.mjs')], capture_output=True, text=True, encoding='utf-8')
if save_queue_regression.returncode != 0:
    raise SystemExit('page-board save queue regression failed: ' + (save_queue_regression.stdout + save_queue_regression.stderr).strip())
# 位置を指定した移動の before/after: 差分の種類（とくに左右の反転と頁だけのずれ）、取消で
# 何も保存しないこと、確定が試算の指紋で reorder へ送り Undo に積むこと、楽観ロック。
spread_diff_regression = subprocess.run([_node, str(root / 'tests/spread-diff-regression.mjs')], capture_output=True, text=True, encoding='utf-8')
if spread_diff_regression.returncode != 0:
    raise SystemExit('spread diff regression failed: ' + (spread_diff_regression.stdout + spread_diff_regression.stderr).strip())
# 変換PDFの文書キャッシュ: 同じ版の変換PDFは何ページ描いても1回だけ取得し、使用中の文書は
# 追い出さず、失敗した文書は残さない。画面外へ出た未着手のサムネイルはキューから外す。
page_document_cache_regression = subprocess.run([_node, str(root / 'tests/page-document-cache-regression.mjs')], capture_output=True, text=True, encoding='utf-8')
if page_document_cache_regression.returncode != 0:
    raise SystemExit('page document cache regression failed: ' + (page_document_cache_regression.stdout + page_document_cache_regression.stderr).strip())
# PDFイメージ表示の土台: 頁数表（server 優先・observed で補完・範囲反映・古い版・範囲外の頭打ち）と
# 物理ページの並び（未知は1枚分で「約」、並べ替えは頁数表を引き直すだけで即時に反映）。
pdf_image_layout_regression = subprocess.run([_node, str(root / 'tests/pdf-image-layout-regression.mjs')], capture_output=True, text=True, encoding='utf-8')
if pdf_image_layout_regression.returncode != 0:
    raise SystemExit('pdf image layout regression failed: ' + (pdf_image_layout_regression.stdout + pdf_image_layout_regression.stderr).strip())
# 出力前チェックの「出力先」は振り分け件数（itemCount）で空かどうかを見る。物理出力頁数
# （pageCount）で見ると、変換PDF未作成の出力先を「ページがありません」と誤判定した。
# readiness 未取得のあいだは確認中で、出力を止める問題に数えない。
# 出力完了後の loadFinalPanels({force:true}) は出力前に始まった readiness 要求を使い回さず、
# 世代ずれで捨てた応答は1回だけ取り直す（「再出力が必要」が再起動まで残った不具合）。
final_target_regression = subprocess.run([_node, str(root / 'tests/final-target-readiness-regression.mjs')], capture_output=True, text=True, encoding='utf-8')
if final_target_regression.returncode != 0:
    raise SystemExit('final target readiness regression failed: ' + (final_target_regression.stdout + final_target_regression.stderr).strip())
# 未登録原稿の一覧は表示名のふつうの名前順（ja・数字は数として）。サーバーの文字列順では
# 「資料10」が「資料2」より前に来た。画面・検索の結果・Shift の範囲選択が同じ並びを使う。
unregistered_sort_regression = subprocess.run([_node, str(root / 'tests/unregistered-file-sort-regression.mjs')], capture_output=True, text=True, encoding='utf-8')
if unregistered_sort_regression.returncode != 0:
    raise SystemExit('unregistered file sort regression failed: ' + (unregistered_sort_regression.stdout + unregistered_sort_regression.stderr).strip())
# 2026-11-02 変更履歴・比較のレビュー指摘（H1〜H3・M3）--------------------------
# 登録画面の比較要約は今の変換PDFの比較だけを出す。比較ペアを切り替えた後の古い応答で
# 差分画面と「確認済み」を上書きしない。ready 以外の差分詳細はキャッシュに残さない。
history_compare_regression = subprocess.run([_node, str(root / 'tests/history-compare-review-regression.mjs')], capture_output=True, text=True, encoding='utf-8')
if history_compare_regression.returncode != 0:
    raise SystemExit('history compare review regression failed: ' + (history_compare_regression.stdout + history_compare_regression.stderr).strip())
_summary_fn = server.split('function Publish-LatestComparisonSummary', 1)[1].split('\nfunction ', 1)[0]
for needed in ['currentSnapshotId = $currentSnapshotId', 'currentVersionId = $currentVersionId',
               "'lastRenderedSnapshotId'", "'lastRenderedVersionId'", '__noStructureWrite = $true']:
    if needed not in _summary_fn:
        raise SystemExit(f'latest comparison summary must be tied to the rendered version: {needed}')
_post_render = server.split('function Invoke-PostRenderAnalysis', 1)[1].split('\nfunction ', 1)[0]
if 'Publish-LatestComparisonSummary' not in _post_render:
    raise SystemExit('post-render analysis must rewrite the comparison summary even when not complete')
_manual_pin = server.split('function Set-ManualSnapshotPin', 1)[1].split('\nfunction ', 1)[0]
for needed in ['Get-RenderVersionIds', "New-ContentPdfPin $workspace $safeWorkbookId $versionId 'manual'",
               "Remove-ContentPdfPin $workspace $safeWorkbookId $versionId 'manual'", 'Get-ContentPdfMaintenanceLockPath']:
    if needed not in _manual_pin:
        raise SystemExit(f'manual history pin must also protect content PDFs: {needed}')
_ci = (root/'app/tools/ci-selfcheck.ps1').read_text(encoding='utf-8-sig')
for needed in ["'web\\app.js'", "'web\\diff-worker.js'"]:
    if _ci.count(needed) < 2:
        raise SystemExit(f'CI fast/full gates must syntax-check {needed}')
# 1つの出力先の readiness で例外が出ても、/api/v2/outputs/readiness 全体を失敗させない。
_readiness_route = server.split("$path -eq '/api/v2/outputs/readiness'", 1)[1].split('Write-JsonResponse', 1)[0]
for needed in ['try {', '} catch {', 'readinessError=$true', "code='readiness-failed'"]:
    if needed not in _readiness_route:
        raise SystemExit(f'outputs readiness must isolate per-target failures: {needed}')

# 提出用PDF一式の変更点の画面（PR3）------------------------------------------------
# 古い応答で新しい比較を上書きしない・「くわしく見る」が正しい版で原稿単位の比較を開く・
# 頁と左右はサーバーの値だけで出す、を実物の関数で確かめる。
pack_change_view_regression = subprocess.run([_node, str(root / 'tests/pack-change-view-regression.mjs')], capture_output=True, text=True, encoding='utf-8')
if pack_change_view_regression.returncode != 0:
    raise SystemExit('pack change view regression failed: ' + (pack_change_view_regression.stdout + pack_change_view_regression.stderr).strip())
_pack_js = (root/'app/web/app.js').read_text(encoding='utf-8-sig')
for needed in ['id="pack-change-modal"', 'id="pack-change-list"', 'id="pack-change-summary"', 'id="pack-change-from"', 'id="pack-change-to"', 'id="pack-change-compare"']:
    if needed not in html:
        raise SystemExit(f'pack change modal markup is missing: {needed}')
for needed in ['data-final-changes', 'data-final-changes-note', 'data-archive-compare', "/api/v2/outputs/changes?"]:
    if needed not in _pack_js:
        raise SystemExit(f'pack change entry points are missing: {needed}')
_pack_load = _pack_js.split('async function loadPackChanges(', 1)[1].split('\nfunction ', 1)[0]
for needed in ['++packChangeOpenSerial', 'serial!==packChangeOpenSerial', 'packChangeState.requestPath!==requestPath', 'if(stale())return;\n    renderPackChanges(', 'if(stale())return;renderPackChangeError(']:
    if needed not in _pack_load:
        raise SystemExit(f'pack change view must ignore stale responses: {needed}')
_pack_page_label = _pack_js.split('function packChangePageLabel(', 1)[1].split('\n}', 1)[0]
if '%2' in _pack_page_label or 'spreadIndex' in _pack_page_label:
    raise SystemExit('pack change view must show recorded sides only (no client-side side inference)')
# 差分詳細（z-index 110）は変更点の画面（.modal 100）の上に開く。Escape も上から閉じる。
_escape = _pack_js.split("if(e.key==='Escape'){\n", 1)[1].split('return;\n  }', 1)[0]
if _escape.find('closeDiffDetail()') < 0 or _escape.find('closePackChanges()') < _escape.find('closeDiffDetail()'):
    raise SystemExit('Escape must close the diff detail before the pack change modal')

# 提出用PDF一式の変更点PDF（PR4）--------------------------------------------------
# 振る舞い（エスケープ・行のまとめ方・ページ割り・Edge の時間切れ・作成済みの判定）は
# pack-change-selfcheck.ps1 と pack-change-view-regression.mjs が見る。ここでは経路と、
# 作成を要求の中でしないこと、Edge に専用プロファイルを渡すこと、左右を推定しないことを見る。
for needed in ["$path -eq '/api/v2/outputs/changes/report')", "$path -eq '/api/v2/outputs/changes/report/status')",
               "$path -eq '/api/v2/outputs/changes/report/file')", 'Start-PackChangeReportJob $language',
               'Resolve-PackChangeReportFile $language', '[string]$ChangeReportJobPath',
               'Invoke-PackChangeReportJobFromFile $ChangeReportJobPath']:
    if needed not in server:
        raise SystemExit(f'change report plumbing missing: {needed}')
_report_route = server.split("$path -eq '/api/v2/outputs/changes/report') {", 1)[1].split('if ($method', 1)[0]
if 'Start-PackChangeReportJob' not in _report_route or 'Invoke-EdgePrintToPdf' in _report_route or 'New-PackChangeReportHtml' in _report_route:
    raise SystemExit('POST /api/v2/outputs/changes/report must hand off to a background job, not print inline')
_status_route = server.split("$path -eq '/api/v2/outputs/changes/report/status') {", 1)[1].split('if ($method', 1)[0]
if 'Read-RenderJobStatus' not in _status_route:
    raise SystemExit('the change report status must be read with Read-RenderJobStatus')
_edge_args = _publish_server_function('Get-EdgePrintToPdfArguments')
for needed in ["'--headless'", "'--user-data-dir='", "'--no-pdf-header-footer'", "'--print-to-pdf='", 'throw']:
    if needed not in _edge_args:
        raise SystemExit(f'Edge must print headless with its own profile: {needed}')
_edge_print = _publish_server_function('Invoke-EdgePrintToPdf')
for needed in ['Get-EdgeExecutablePath', 'Invoke-NativeCapture', '$capture.timedOut', "'timeout'", "'no-pdf'", "'edge-missing'", 'Test-PdfMagic', 'Get-EdgePrintToPdfArguments', "'rb-chg-edge-'", 'GetTempPath()']:
    if needed not in _edge_print:
        raise SystemExit(f'the Edge print must read timedOut and check the PDF itself: {needed}')
_report_html = _publish_server_function('New-PackChangeReportHtml')
for needed in ['ConvertTo-PackChangeHtmlText', 'Get-PackChangeReportEntries', '確認用', '提出物ではありません', '変更点 {0} / {1}', '@page{size:A4 landscape', '<meta charset="utf-8">', 'PackChangeReportRowsPerPage']:
    if needed not in _report_html:
        raise SystemExit(f'the change report HTML is missing a part: {needed}')
for forbidden in ['Read-JsonFile', 'Write-JsonFile', 'Write-Utf8NoBomFile', 'Test-Path', 'spreadIndex', '% 2', '%2']:
    if forbidden in _report_html or forbidden in _publish_server_function('Get-PackChangeReportPageLabel'):
        raise SystemExit(f'the change report HTML must be a pure function that never decides sides itself: {forbidden}')
if 'HtmlEncode' not in _publish_server_function('ConvertTo-PackChangeHtmlText'):
    raise SystemExit('names in the change report must be HTML-escaped')
_report_core = _publish_server_function('Invoke-PackChangeReportJobCore')
for needed in ['Get-PackChangeReportTimeoutSeconds', 'Invoke-EdgePrintToPdf', 'Write-Utf8NoBomFile $workHtml', 'reportSha256', 'GetTempPath()', "'rb-chg-'", 'Move-FileAtomicCompat $tmpPdf']:
    if needed not in _report_core:
        raise SystemExit(f'the change report job is missing a safeguard: {needed}')
if _report_core.find('Move-FileAtomicCompat $tmpPdf') > _report_core.find('Write-JsonFile $metaPath'):
    raise SystemExit('meta.json must be written after report.pdf is in place')
if 'outputDir' in _report_core or 'Get-Paths' in _report_core:
    raise SystemExit('the change report must not be copied into the local output folder')
_report_state = _publish_server_function('Get-PackChangeReportState')
for needed in ['reportSha256', 'New-Sha256', "'fromOutputPdfSha256'", "'toOutputPdfSha256'", 'PackChangeReportVersion', "'complete'", 'publishable = $false']:
    if needed not in _report_state:
        raise SystemExit(f'a made change report must match its record and both versions: {needed}')
if 'Get-PackChangeReportState' not in _publish_server_function('Get-PackChangeSummary'):
    raise SystemExit('the changes response must report whether the change report was made')
if "'\\s-changereportjobpath\\b'" not in launch:
    raise SystemExit('relaunching the UI must not stop a change report child process')
for needed in ['id="pack-change-report"', 'id="pack-change-report-create"', 'id="pack-change-report-open"', 'id="pack-change-report-reveal"', 'id="pack-change-report-status"', 'id="pack-change-report-progress"']:
    if needed not in html:
        raise SystemExit(f'change report markup is missing: {needed}')
_report_create = _pack_js.split('async function createPackChangeReport(', 1)[1].split('\nasync function ', 1)[0]
for needed in ["'/api/v2/outputs/changes/report'", '/api/v2/outputs/changes/report/status?jobId=', 'packChangeReportBody(packChangeState.changes', 'serial!==packChangeOpenSerial', 'packChangeState.requestPath!==requestPath']:
    if needed not in _report_create:
        raise SystemExit(f'the change report button must follow the shown pair and ignore stale jobs: {needed}')
if "path === '/api/v2/outputs/changes/report/file'" not in _pack_js:
    raise SystemExit('the change report must be opened with a POST like the submission PDF')

# 提出用PDF一式の変更点PDFの共有コピーへの同梱（PR5）---------------------------------------
# 振る舞い（§7.2 の4条件、M-2 で何もコピーしないこと、隠し属性、イベント）は
# output-publish-selfcheck.ps1 と pack-change-selfcheck.ps1、画面は pack-change-view-regression.mjs が見る。
# ここでは経路が1本のままであること、同梱を既定で行わないこと、コピーの中で作らないことを見る。
_publish_locked = _publish_server_function('Publish-DocumentPackPdfToSharedLocked')
for needed in ['[bool]$IncludeChangeReports = $false', 'Resolve-PublishableChangeReport', "kind = 'change-report'", "kind = 'submission'",
               "'final.change-report.published'", 'changeReport = $changeReportInfo', 'changeReportsSkipped', '$usedFileNames.ContainsKey($reportFileName']:
    if needed not in _publish_locked:
        raise SystemExit(f'the shared copy must attach change reports through the one publish path: {needed}')
for forbidden in ['Start-PackChangeReportJob', 'Invoke-PackChangeReportJobCore', 'Invoke-EdgePrintToPdf', 'New-PackChangeReportHtml']:
    if forbidden in _publish_locked:
        raise SystemExit(f'the shared copy must not make change reports while holding the output lock: {forbidden}')
# 変更点PDFは提出用PDFの確認がすべて通った後で足す。
if _publish_locked.find('Resolve-PublishableChangeReport') < _publish_locked.find('Get-OutputPdfIntegrityProblem'):
    raise SystemExit('change reports must be attached only after every submission PDF passed its checks')
if "Where-Object { [string]$_.kind -eq 'submission' }" not in _publish_locked:
    raise SystemExit('publish events and records must be written per submission PDF, not per attachment')
for name in ['Publish-DocumentPackPdfToShared', 'Publish-DocumentPackAllPdfsToShared']:
    if '[bool]$IncludeChangeReports = $false' not in _publish_server_function(name):
        raise SystemExit(f'{name} must default to not attaching change reports')
_publishable = _publish_server_function('Resolve-PublishableChangeReport')
for needed in ['Get-LastPublishedBuildId', "'toBuildId'", "'fromBuildId'", "'toOutputPdfSha256'", "'reportSha256'", 'New-Sha256', 'PackChangeReportVersion', "'exports\\change-reports'", 'StartsWith($root']:
    if needed not in _publishable:
        raise SystemExit(f'a change report must meet every copy condition: {needed}')
for route in ["$path -eq '/api/v2/outputs/publish')", "$path -eq '/api/v2/outputs/publish-all')"]:
    _route = server.split(route + ' {', 1)[1].split('if ($method', 1)[0]
    if "(Get-DataProperty $body 'includeChangeReports' $false) -eq $true" not in _route or '$includeChangeReports' not in _route:
        raise SystemExit(f'{route} must read includeChangeReports (default false)')
if 'Resolve-PublishableChangeReport' not in _publish_server_function('Get-PackChangeSummary') or "'not-attachable'" not in _publish_server_function('Get-PackChangeSummary'):
    raise SystemExit('the changes response must say whether the report can be copied, with the same check as the copy')
for needed in ['id="confirm-check-wrap"', 'id="confirm-check"', 'id="confirm-check-label"']:
    if needed not in html:
        raise SystemExit(f'the copy confirmation is missing the change report box: {needed}')
_confirm_publish = _pack_js.split('async function confirmPublishChangeReports(', 1)[1].split('\nasync function ', 1)[0]
for needed in ["'変更点PDFもいっしょにコピーする'", 'checked:false', "'変更点PDFを作ってからコピーする'", 'confirmCheckState()']:
    if needed not in _confirm_publish:
        raise SystemExit(f'the copy confirmation must offer the change report unchecked by default: {needed}')
if 'checked:true' in _confirm_publish:
    raise SystemExit('the change report must not be copied unless the box is checked (default off)')
for name in ['publishFinalVolume', 'publishAllFinalVolumes']:
    _body = _pack_js.split(f'async function {name}(', 1)[1].split('\nasync function ', 1)[0]
    if 'preparePublishChangeReports(' not in _body or 'includeChangeReports' not in _body:
        raise SystemExit(f'{name} must ask about and send includeChangeReports')

# 「くわしく見る」の計算を画面から切り離し、変更点PDF用に集める（PR-B1）------------------------
# 振る舞い（buildDiffBrowserPage と同じ結果・古くなったら捨てる・行 → シート・ページの引き方・200件の上限・
# 版の固定）は diff-regression.mjs・pack-change-view-regression.mjs・history-compare-review-regression.mjs・
# pack-change-selfcheck.ps1 が見る。ここでは計算が画面に触らないこと、版を別の版に代えないことを見る。
def _js_function(name):
    marker = f'async function {name}(' if f'async function {name}(' in _pack_js else f'function {name}('
    if marker not in _pack_js: raise SystemExit(f'app.js function is missing: {name}')
    return re.split(r'\n(?:async )?function ', _pack_js.split(marker, 1)[1], maxsplit=1)[0]
_compute_page = _js_function('computeDiffPageResult')
for needed in ['isStale()', 'onProgress', 'source.analyze(', "renderDiffPdfPage('before',sheet,beforePageNumber,isStale,source)",
               "extractDiffPdfDocumentTextPages('before',sheet,source)", 'selectDiffSemanticResult(', 'analysisFailed']:
    if needed not in _compute_page:
        raise SystemExit(f'the detail computation must take its inputs from the caller: {needed}')
for forbidden in ['$(', 'setDiffBrowserProgress', 'diffBrowserRenderSerial', 'diffViewState', 'diffBrowserPageCache', 'document.getElementById']:
    if forbidden in _compute_page:
        raise SystemExit(f'the detail computation must not touch the diff screen: {forbidden}')
_build_page = _js_function('buildDiffBrowserPage')
if 'computeDiffPageResult(' not in _build_page or 'serial!==diffBrowserRenderSerial' not in _build_page or 'setDiffBrowserProgress' not in _build_page:
    raise SystemExit('buildDiffBrowserPage must only wrap computeDiffPageResult with the screen serial and progress band')
for name in ['renderDiffPdfPage', 'extractDiffPdfTextItems']:
    if 'diffBrowserRenderSerial' in _js_function(name):
        raise SystemExit(f'{name} must use the caller isStale(), not the diff screen serial')
for needed in ['beforeText:diffRegionText(pair.before?.text)', 'beforeText:diffRegionText(a.text),afterText:diffRegionText(b.text)', 'const DIFF_REGION_TEXT_LIMIT = 200;']:
    if needed not in _pack_js:
        raise SystemExit(f'diff regions must carry the changed text for the change report: {needed}')
_analysis_session = _js_function('createDiffAnalysisSession')
if "new Worker(new URL('diff-worker.js?v=20260808_v23'" not in _analysis_session or 'diffAnalysisPending' in _analysis_session:
    raise SystemExit('the change report collection must use its own diff worker, not the diff screen one')
_collect = _js_function('collectPackChangeReportDetails')
for needed in ['packChangeDetailTargets(changes)', 'packChangeDetailMatchesRow(detail,rows[0])', 'packChangeDetailPage(detail,row)',
               'createDiffAnalysisSession()', 'session?.close()', 'diffDetailPath(row.sourceId,packChangeDetailRange(row))',
               '!result.page.analysisFailed', 'packChangeDetailsWithinBudget(details)', 'return null']:
    if needed not in _collect:
        raise SystemExit(f'the change report collection is missing a safeguard: {needed}')
# 行の組（前回 fromSheetName の fromSourcePageNumber ↔ 今回 toSourcePageNumber）どうしを内容の変更として比べる
# （シートの対応表が unknown だとページ全体の枠だけになり、前後のページ番号が違う行はサーバーに捨てられていた）。
# 文字の付かない枠にも、枠の中で前後の違う文字を添える（振る舞いは pack-change-view-regression.mjs・diff-regression.mjs）。
if 'compute(packChangeDetailRowSheet(found.sheet,row,found.pageIndex)' not in _collect:
    raise SystemExit('the change report collection must compare the row pair, not the sheet-level mapping')
for needed in ['fromSourcePageNumber', 'fromSheetName', "kind:'modified'", 'unchangedPageNumbers:[]']:
    if needed not in _js_function('packChangeDetailRowSheet'):
        raise SystemExit(f'the row pair comparison is missing: {needed}')
if 'regions=attachDiffRegionChangedText(regions,textPair[0],textPair[1],width,height)' not in _js_function('computeDiffPageResult'):
    raise SystemExit('boxes without text must get the text that changed inside them')
if 'toSourcePageNumber' not in _js_function('packChangeDetailPage') or 'toPage' in _js_function('packChangeDetailPage'):
    raise SystemExit('rows must be matched to pages by their page number inside the source PDF, not the output page number')
if 'PACK_CHANGE_DETAIL_LIMIT' not in _js_function('packChangeDetailTargets') or 'const PACK_CHANGE_DETAIL_LIMIT = 200;' not in _pack_js:
    raise SystemExit('the change report collection must stop at 200 pages')
if not re.search(r'const PACK_CHANGE_DETAIL_BYTES_LIMIT = (\d+);', _pack_js) or int(re.search(r'const PACK_CHANGE_DETAIL_BYTES_LIMIT = (\d+);', _pack_js).group(1)) >= 1048576:
    raise SystemExit('the collected details must stay below the 1MB request body limit of the server')
_create_report = _js_function('createPackChangeReport')
if 'collectPackChangeReportDetails(packChangeState.changes' not in _create_report or 'isStale:stale' not in _create_report or 'body:{...body,details}' not in _create_report:
    raise SystemExit('the change report button must collect details for the shown pair and drop them when it changes')
if _create_report.find('collectPackChangeReportDetails(') > _create_report.find("'/api/v2/outputs/changes/report'"):
    raise SystemExit('details must be collected before the change report job starts')
if 'collectPackChangeReportDetails(item.changes' not in _js_function('createPublishChangeReports') or '{...body,details}' not in _js_function('createPublishChangeReports'):
    raise SystemExit('the shared copy flow must collect details like the change report button')
for needed in ['fromVersionId', 'toVersionId']:
    if needed not in _js_function('packChangeDetailRange') or needed not in _js_function('diffDetailPath'):
        raise SystemExit(f'the pack change detail must pin the archived versions: {needed}')
if 'packChangeDetailRange(row)' not in _js_function('openPackChangeDetail'):
    raise SystemExit('「くわしく見る」 from the pack changes must open the archived versions')
if 'fromVersionId:diffViewState.fromVersionId' not in _js_function('toggleDiffSheetReviewed'):
    raise SystemExit('saving a review must use the same pinned versions as the shown comparison')
_resolve_version = _publish_server_function('Resolve-DiffHistoryVersionId')
for needed in ['Get-PreferredHistoryRenderVersion', 'Get-RenderVersionIds', 'Get-HistoryRenderVersionAvailability', "return ''"]:
    if needed not in _resolve_version:
        raise SystemExit(f'a requested version must be used exactly or not at all: {needed}')
if _resolve_version.find('Get-PreferredHistoryRenderVersion') > _resolve_version.find('Assert-SafeStorageSegment $RequestedVersionId'):
    raise SystemExit('the newest version may be used only when no version was requested')
_diff_context_b1 = _publish_server_function('Get-DiffDetailContext')
if _diff_context_b1.count('Resolve-DiffHistoryVersionId') != 2 or 'Get-PreferredHistoryRenderVersion' in _diff_context_b1:
    raise SystemExit('Get-DiffDetailContext must resolve both versions through Resolve-DiffHistoryVersionId')
if 'Resolve-DiffHistoryVersionId' not in _publish_server_function('Get-LocalDiffDetailCacheIdentity'):
    raise SystemExit('the local diff detail cache must be keyed by the same exact versions')
_diff_route = server.split("$path -eq '/api/history/diff-detail') {", 1)[1].split('if ($method', 1)[0]
for needed in ["QueryString['fromVersionId']", "QueryString['toVersionId']", 'Get-DiffDetail $language $wbId $fromId $toId $fromVersion $toVersion']:
    if needed not in _diff_route:
        raise SystemExit(f'GET /api/history/diff-detail must accept the exact versions: {needed}')
_page_maps = _publish_server_function('Compare-PackArchivePageMaps')
for needed in ["rowKey = ([string]$k + '#' + [string]($i + 1))", 'rowKey = [string]$pair.rowKey', 'toSourcePageNumber = ', 'fromSourcePageNumber = ']:
    if needed not in _page_maps:
        raise SystemExit(f'pack change rows must carry a stable key and source page numbers: {needed}')
if '$Script:PackChangeAlgorithmVersion = 2' not in server:
    raise SystemExit('PackChangeAlgorithmVersion must be raised so cached summaries without row keys are rebuilt')

# 変更点PDFに「ページごとの詳細」を載せる（PR-B2）-------------------------------------------
# 振る舞い（details の検証・座標の換算・枠の番号と文字・エスケープ・200件の上限・詳細ページの番号・続きのページ・
# 予備の枠・lease・待ち時間・作成済みの判定）は pack-change-selfcheck.ps1、画面の表示は pack-change-view-regression.mjs が見る。
# ここでは、受け取り手が実行できない案内を書かないこと、HTML が純粋なままであること、要求の中で画像化しないこと、
# 画像の版を別の版に代えないことを見る。
if 'アプリの「くわしく見る」で確認できます' in server:
    raise SystemExit('the change report must not tell recipients (who do not have the app) to use 「くわしく見る」')
if '$Script:PackChangeReportVersion = 2' not in server:
    raise SystemExit('PackChangeReportVersion must be raised so reports without detail pages are made again')
if 'line-clamp' in _report_html or 'class="clip"' in _report_html:
    raise SystemExit('the change report list must not silently clip cells')
for needed in ['Get-PackChangeReportDetailTargets', 'Split-PackChangeReportPages', 'Get-PackChangeReportDetailLines', 'Get-PackChangeReportVisualText $row $cells.detail $detailNumber',
               '$DetailPages', '(& $h ([string]$line.text))', '(& $h ([string]$image.src))', '(& $h $tag)', 'Format-PackChangeReportPercent']:
    if needed not in _report_html:
        raise SystemExit(f'the change report detail pages are missing a part: {needed}')
for forbidden in ['Get-PngImageSize', 'Invoke-DiffImageBatchGeneration', 'Resolve-DiffContentPdfPath', 'Get-Content', '[IO.File]']:
    if forbidden in _report_html:
        raise SystemExit(f'the change report HTML must stay a pure function (pictures are prepared by the job): {forbidden}')
_detail_text = _publish_server_function('ConvertTo-PackChangeReportDetailText')
if 'PackChangeReportTextLimit' not in _detail_text or '$Script:PackChangeReportTextLimit = 200' not in server:
    raise SystemExit('changed text in the change report must be cut to 200 characters')
_details_check = _publish_server_function('ConvertTo-PackChangeReportDetails')
for needed in ["'rowKey'", "'fromVersionId'", "'toVersionId'", "'toSourcePageNumber'", "'fromSourcePageNumber'", '-cnotcontains $kind',
               'ConvertTo-PackChangeReportBox', 'ConvertTo-PackChangeReportDetailText', 'PackChangeReportRegionLimit', 'PackChangeReportDetailsMaxBytes', '[StringComparer]::Ordinal']:
    if needed not in _details_check:
        raise SystemExit(f'details from the browser must be checked against the recompared rows: {needed}')
if 'ConvertTo-PackChangeReportUnit' not in _publish_server_function('ConvertTo-PackChangeReportBox'):
    raise SystemExit('detail coordinates must be clamped to 0..1')
if 'ConvertTo-PackChangeReportDetails $Details $summary' not in _publish_server_function('Start-PackChangeReportJob') or 'details = @($validDetails.Values)' not in _publish_server_function('Start-PackChangeReportJob'):
    raise SystemExit('the change report job must only receive details checked against the summary')
for forbidden in ['Invoke-PackChangeReportImages', 'Invoke-DiffImageBatchGeneration', 'New-PackChangeReportHtml', 'New-PackChangeReportLeases']:
    if forbidden in _report_route or forbidden in _publish_server_function('Start-PackChangeReportJob'):
        raise SystemExit(f'details must not be turned into pictures inside the request: {forbidden}')
if "(Get-DataProperty $body 'details' $null)" not in _report_route:
    raise SystemExit('POST /api/v2/outputs/changes/report must pass the details to the job')
for needed in ["ConvertTo-PackChangeReportDetails (Get-DataProperty $Job 'details' $null) $summary", 'Invoke-PackChangeReportImages $language',
               'New-PackChangeReportDetailPage', 'Get-PackChangeReportDetailSource', 'detailSource = $detailSource',
               'Get-PackChangeReportTimeoutSeconds (@(Get-Array $summary.pages).Count) $imageCount']:
    if needed not in _report_core:
        raise SystemExit(f'the change report job must build the detail pages from checked details: {needed}')
_report_images = _publish_server_function('Invoke-PackChangeReportImages')
for needed in ['New-PackChangeReportLeases', 'Remove-PackChangeReportLeases', 'Resolve-DiffContentPdfPath', 'Invoke-DiffImageBatchGeneration @($items) ([int]$Script:PackChangeReportImageDpi)',
               'pagePairs', 'Get-PackChangeReportRasterCache $Language $plan.before', "'beforePageNumber'", "'afterPageNumber'", 'finally']:
    if needed not in _report_images:
        raise SystemExit(f'the detail pictures must come from the archived versions under a lease: {needed}')
# 速さ: 行の組（pagePairs）だけを比べ、版の解析が保存したページ画像は、同じ描き方のときだけ読む
# （振る舞いは pack-change-selfcheck.ps1 と pdf-diff-corpus-selfcheck.ps1 が見る）。組を指定したバッチは、
# 使う画像を必ず作業フォルダーへ複製する（report.html は作業フォルダーからの相対パスで読む）。
_raster_cache = _publish_server_function('Get-PackChangeReportRasterCache')
for needed in ['Get-VisualHashes', '$Script:PackChangeReportImageDpi', "'colorMode'", "'pdfBoxVersion'", "'status'", "'pageCount'", 'Get-RenderRasterSheetDir', '-PathType Container']:
    if needed not in _raster_cache:
        raise SystemExit(f'saved page pictures may only be reused when they were drawn the same way: {needed}')
for needed in ['function Get-RequestedPageMappings', '$copyBefore = $pairsRequested -or', '$copyAfter = $pairsRequested -or']:
    if needed not in batch_script:
        raise SystemExit(f'requested page pairs must skip the full alignment and copy the pictures they use: {needed}')
if 'Get-PreferredHistoryRenderVersion' in _report_images or 'Get-PreferredHistoryRenderVersion' in _publish_server_function('Get-PackChangeReportImageSides'):
    raise SystemExit('the detail pictures must not fall back to the newest render version')
if _report_images.find('Remove-PackChangeReportLeases') < _report_images.find('finally'):
    raise SystemExit('the detail picture leases must be released in finally')
_report_leases = _publish_server_function('New-PackChangeReportLeases')
for needed in ['history-cleanup.lock', 'Get-ContentPdfMaintenanceLockPath', 'Get-HistoryRenderVersionAvailability', 'New-SnapshotLease', 'New-ContentPdfLease']:
    if needed not in _report_leases:
        raise SystemExit(f'the detail pictures must lease their versions like the diff job: {needed}')
if "'^[0-9]{4}-[ab]\\.png$'" not in _publish_server_function('Get-PackChangeReportImageFile'):
    raise SystemExit('only the copied comparison PNGs may be referenced from the report HTML')
_image_box = _publish_server_function('ConvertTo-PackChangeReportImageBox')
for needed in ['$CanvasWidth / $ImageWidth', '$CanvasHeight / $ImageHeight']:
    if needed not in _image_box:
        raise SystemExit(f'detail frames must be converted to the size of each picture: {needed}')
if 'detailSource' not in _report_state or 'packChangeReportDetailNote(report)' not in _js_function('packChangeReportView'):
    raise SystemExit('the screen must say when the detail frames were detected by the server')
for name in ['fromSourceId = ', 'fromSheetName = ']:
    if name not in _page_maps:
        raise SystemExit(f'pack change rows must carry the previous source and sheet for the previous picture: {name}')

# 変更点PDFの詳細ページの画像を大きくする（PR-A）------------------------------------------
# 寸法は PackChangeReport*Mm の変数1か所で決め、CSS とページ割りの見積もりの両方がそこから作る
# （片方だけ直すと .sheet{overflow:hidden} で文字の一覧が黙って切れる）。振る舞い（見積もりの合計が
# 186mm を超えないこと・縦長／横長の画像の mm）は pack-change-selfcheck.ps1 が見る。
if '$Script:PackChangeReportImageDpi = 120' not in server:
    raise SystemExit('the change report pictures must be rendered at the diff screen resolution (120dpi)')
if '$Script:PackChangeReportVersion = 2' not in server:
    raise SystemExit('PackChangeReportVersion must stay 2: the bigger pictures alone must not make existing reports outdated')
_pack_mm = {}
for _name in ['BodyWidthMm', 'BodyHeightMm', 'MarkMm', 'SideHeadMm', 'PairGapMm', 'PairMarginMm', 'DetailSlackMm', 'LegendWidthMm',
              'HeadingCharMm', 'HeadingLineMm', 'HeadingMarginMm', 'PicMaxMm', 'PicMinMm']:
    _m = re.search(r'^\$Script:PackChangeReport' + _name + r' = ([0-9.]+)\r?$', server, re.M)
    if not _m:
        raise SystemExit(f'the change report detail size must be a named variable: PackChangeReport{_name}')
    _pack_mm[_name] = float(_m.group(1))
if _pack_mm['BodyWidthMm'] != 273.0 or _pack_mm['BodyHeightMm'] != 186.0 or 'width:297mm;height:209mm;padding:9mm 12mm 14mm' not in _report_html:
    raise SystemExit('the change report body size must match the .sheet box (A4 landscape minus its padding)')
if not (_pack_mm['PicMinMm'] < _pack_mm['PicMaxMm'] <= 158.0):
    raise SystemExit('the change report picture height must range up to 158mm')
# 見出しが2行でも、最小の画像の下に文字の一覧を 10mm 以上入れられること。
if _pack_mm['MarkMm'] + 2 * _pack_mm['HeadingLineMm'] + _pack_mm['HeadingMarginMm'] + _pack_mm['SideHeadMm'] + _pack_mm['PicMinMm'] + _pack_mm['PairMarginMm'] + _pack_mm['DetailSlackMm'] + 10.0 > _pack_mm['BodyHeightMm']:
    raise SystemExit('the minimum picture height leaves no room for the changed text')
_detail_layout = _publish_server_function('Get-PackChangeReportDetailLayout')
for needed in ['PackChangeReportBodyHeightMm', 'PackChangeReportMarkMm', 'PackChangeReportSideHeadMm', 'PackChangeReportPairMarginMm', 'PackChangeReportDetailSlackMm',
               'PackChangeReportPicMaxMm', 'PackChangeReportPicMinMm', 'PackChangeReportLegendWidthMm', 'PackChangeReportHeadingCharMm', 'firstBudget', 'moreBudget', 'picHeight']:
    if needed not in _detail_layout:
        raise SystemExit(f'the detail page size must be computed from the shared variables: {needed}')
if re.search(r'\b(186|104|96|95|133|134|158|110)(\.0)?\b', _detail_layout):
    raise SystemExit('the detail page size must not use hand-written millimetres')
for needed in ['Get-PackChangeReportDetailLayout $heading $lineHeights', 'Split-PackChangeReportPages $lineHeights $size.firstBudget $size.moreBudget 0',
               'Get-PackChangeReportImageMm', '$layout.picHeight', '<div class="dhr"><h2 class="dh">', 'PackChangeReportPicMaxMm', 'Get-PackChangeReportPicWidthMm',
               "<img src=\"' + (& $h ([string]$image.src)) + '\" alt=\"\" style=\"' + $imgStyle + '\">'"]:
    if needed not in _report_html:
        raise SystemExit(f'the detail page CSS and page split must share one size: {needed}')
for forbidden in ['104.0', '186.0', 'height:96mm', 'max-height:95mm', 'max-width:133mm', '.legend{display:flex;flex-wrap:wrap']:
    if forbidden in _report_html:
        raise SystemExit(f'the detail page must not keep hand-written sizes: {forbidden}')
if "width = [int](Get-DataProperty $BeforeImage 'width' 0)" not in _publish_server_function('New-PackChangeReportDetailPage'):
    raise SystemExit('the detail page must carry the picture size so the HTML can fit it without reading files')
if '* 2.5)' not in _publish_server_function('Get-PackChangeReportTimeoutSeconds') or '$Script:EdgePrintMaxTimeoutSeconds = 900' not in server:
    raise SystemExit('the change report timeout must account for the 120dpi pictures')

# ---- 高速化: readiness の応答・入力スナップショットの固定費・出力ジャーナル・一式だけの更新確認・読み込みバッファ ----
# 振る舞い（指紋が変更前の実装と1文字も違わないこと、応答の形、ハッシュの値、一式だけの更新確認）は
# tests/speed-regression.ps1、ジャーナルと出力結果は output-publish-selfcheck.ps1 が実物の関数で見る。
# ここでは経路と形を見る。
_speed_bytes = (root/'tests/speed-regression.ps1').read_bytes()
if not _speed_bytes.startswith(b'\xef\xbb\xbf'):
    raise SystemExit('tests/speed-regression.ps1 must be UTF-8 BOM (PowerShell 5.1 reads it as ANSI otherwise)')
if 'tests\\speed-regression.ps1' not in _fast:
    raise SystemExit('the fast gate must run the speed regression (a changed fingerprint makes every output "needs rebuild")')
_speed_text = _speed_bytes.decode('utf-8-sig')
# 指紋は形を変えない。指紋を作る行と指紋のページの形が、今の server.ps1 と回帰テストの基準（変更前の写し）で同じ。
_fp_line = ("$fpDocument=[ordered]@{};foreach($fpKey in @($document.Keys)){$fpDocument[$fpKey]=$document[$fpKey]};"
            "$fpDocument.outputFileName=[string]$naming.outputFileNameKey;$input=[ordered]@{composerProfileVersion=$Script:FinalPdfComposerProfileVersion;"
            "language=$Language;packId=$packId;category=$cat;volume=$Volume;document=$fpDocument;pages=$fpPages};"
            "$json=ConvertTo-Json $input -Depth 20 -Compress;$fingerprint=Get-Sha256Text $json")
_fp_page = ("[ordered]@{pageId=$pageId;itemId=[string](Get-DataProperty $item 'itemId' $pageId);order=[double]$p.order;enabled=[bool]$p.enabled;"
            "volume=[string]$p.volume;title=$title;pageRange=$range;numberingMode=[string]$p.numberingMode;contentPdf=$normalized;"
            "contentPdfSize=$size;contentPdfLastWriteUtcTicks=$ticks;lastRenderedVersionId=[string]$wb.lastRenderedVersionId}")
_snapshot_now = _ps_function(server, 'Get-FinalBuildInputSnapshot', 'server.ps1')
_snapshot_base = _ps_function(_speed_text, 'Get-FinalBuildInputSnapshotBaseline', 'tests/speed-regression.ps1')
if _fp_line not in _snapshot_now or '$fpPages.Add(' + _fp_page + ')' not in _snapshot_now:
    raise SystemExit('the final build fingerprint must keep its exact shape (existing builtFingerprint values would all go stale)')
if _fp_line not in _snapshot_base or '$fpPages+=' + _fp_page not in _snapshot_base:
    raise SystemExit('tests/speed-regression.ps1 must keep the pre-change snapshot as its fingerprint baseline')
if 'Get-FinalBuildInputSnapshotBaseline $structure' not in _speed_text or 'Assert-SnapshotSame' not in _speed_text:
    raise SystemExit('tests/speed-regression.ps1 must compare the current snapshot with the baseline')
# 固定費: 配列への += をしない。変換PDFは FileInfo 1回で見る。返すときは配列に戻してから指紋を作る。
if re.search(r'\$(blockers|manifest|fpPages|physicalPages)\s*\+=', _snapshot_now):
    raise SystemExit('Get-FinalBuildInputSnapshot must not grow arrays with += (quadratic in the page count)')
if '$it=New-Object IO.FileInfo $full;if(-not $it.Exists -or ($it.Attributes -band [IO.FileAttributes]::Hidden)){throw' not in _snapshot_now or 'Get-Item -LiteralPath $full' in _snapshot_now or 'Test-Path -LiteralPath $full' in _snapshot_now:
    raise SystemExit('Get-FinalBuildInputSnapshot must read each converted PDF with one FileInfo and keep treating hidden files as missing (as Get-Item without -Force did)')
_to_array = '$manifest=$manifest.ToArray();$fpPages=$fpPages.ToArray();$blockers=$blockers.ToArray()'
if _to_array not in _snapshot_now or '$physicalPages=$physicalPages.ToArray()' not in _snapshot_now or _snapshot_now.find(_to_array) > _snapshot_now.find(_fp_line):
    raise SystemExit('Get-FinalBuildInputSnapshot must turn its lists back into arrays before fingerprinting and returning')
# 応答: snapshot は画面が読む3つだけ。元の readiness は書き換えない。
_readiness_response = _ps_function(server, 'ConvertTo-FinalReadinessResponse', 'server.ps1')
for needed in ['$view = [ordered]@{}', 'itemCount = ', 'outputFileName = ', 'physicalPages = ', "$view['snapshot'] = $slim"]:
    if needed not in _readiness_response:
        raise SystemExit(f'ConvertTo-FinalReadinessResponse must copy the readiness and keep only the fields the screen reads: {needed}')
for forbidden in ['manifestPages', 'fingerprintInput', 'Set-NoteProperty $Readiness', "$Readiness['snapshot'] ="]:
    if forbidden in _readiness_response:
        raise SystemExit(f'ConvertTo-FinalReadinessResponse must not return or modify the full snapshot: {forbidden}')
_wrapped = 'ConvertTo-FinalReadinessResponse (Get-FinalBuildReadiness '
for _fn in ('Get-AllFinalReadiness', 'Get-V2StatePayload'):
    if _wrapped not in _ps_function(server, _fn, 'server.ps1'):
        raise SystemExit(f'{_fn} must return the slim readiness')
_handle_api = _ps_function(server, 'Handle-Api', 'server.ps1')
if _handle_api.count('Get-FinalBuildReadiness ') != _handle_api.count(_wrapped) or _handle_api.count(_wrapped) < 2:
    raise SystemExit('every readiness written by an API route must go through ConvertTo-FinalReadinessResponse')
if 'readiness=(ConvertTo-FinalReadinessResponse $commit.readiness)' not in _pack_build:
    raise SystemExit('the build result (job status file) must carry the slim readiness')
# 画面は snapshot の itemCount・outputFileName・physicalPages だけを読む。ほかを読むなら応答を広げること。
_ui_snapshot_fields = {m.group(2) for m in re.finditer(r'(\w*\.)?snapshot\??\.([A-Za-z]+)', appjs) if (m.group(1) or '') != 'input.'}
if not _ui_snapshot_fields or not _ui_snapshot_fields <= {'itemCount', 'outputFileName', 'physicalPages'}:
    raise SystemExit(f'the screen reads readiness snapshot fields the response no longer carries: {sorted(_ui_snapshot_fields)}')
# /api/v2/state は旧形式の state と同じ structure・版を使い回す（要求の中で読み直さない）。
if "$StructureViewSink['view'] = $structureView" not in _ps_function(server, 'Get-StatePayload', 'server.ps1'):
    raise SystemExit('Get-StatePayload must hand its structure version to /api/v2/state')
_v2_state = _ps_function(server, 'Get-V2StatePayload', 'server.ps1')
if '$legacy = Get-StatePayload $Language $legacyView' not in _v2_state or "$legacyView['view']" not in _v2_state:
    raise SystemExit('/api/v2/state must reuse the structure version read for the legacy state')
# まとめて出力のジャーナルは manifest を持たない（書き直しのたびに全ページを JSON にしない）。復旧も読まない。
if "Set-NoteProperty $t 'manifest'" in _tx_build or '$manifests[$v] = $manifest' not in _tx_build or '$savedManifest = $manifests[$v]' not in _tx_build:
    raise SystemExit('the final build transaction must keep manifests outside its journal')
for _fn in ('Restore-FinalTransaction', 'Recover-FinalTransactions'):
    if "'manifest'" in _ps_function(server, _fn, 'server.ps1'):
        raise SystemExit(f'{_fn} must not depend on a manifest in the journal')
_tx_ws = _tx_build.split('Set-NoteProperty $t \'newPdfHash\'', 1)[1].split("Set-JournalPhase $Language $journal 'backups-created'", 1)[0]
if 'Write-FinalJournal' in _tx_ws:
    raise SystemExit('the journal write right before backups-created is redundant (the phase write records the same state)')
# 独自一式の出力前の更新確認は、その一式の原稿だけ。判定の規則は Scan-Updates のまま。
_scan_now = _ps_function(server, 'Scan-Updates', 'server.ps1')
if "[string]$PackId = ''" not in _scan_now or 'Test-WorkbookPack $wb $PackId' not in _scan_now:
    raise SystemExit('Scan-Updates must be able to check only the sources of one pack')
if 'Scan-Updates $Language $null $false ([string]$scope.packId)' not in _pack_build or 'Scan-Updates $Language $null $false)' in _pack_build:
    raise SystemExit('Build-DocumentPackPdf must check only the sources of the pack it builds')
# 原稿ごとに全ブックを Where-Object で探さない。配列への += をしない。
if 'Get-WorkbookByIdMap' not in _ps_function(server, 'Add-FinalSnapshotSourceWorkbooks', 'server.ps1') or '| Where-Object' in _ps_function(server, 'Add-FinalSnapshotSourceWorkbooks', 'server.ps1'):
    raise SystemExit('Add-FinalSnapshotSourceWorkbooks must look workbooks up by id')
if 'Get-WorkbookByIdMap $st' not in _tx_prepare or 'Where-Object { [string]$_.workbookId -eq $wid }' in _tx_prepare:
    raise SystemExit('the final build transaction must look workbooks up by id')
if '$pages += $page' in _copy_inputs:
    raise SystemExit('Copy-FinalBuildInputPdfs must not grow arrays with +=')
# New-Object で作った List は PSObject に包まれ、Windows PowerShell 5.1 では @($list) が
# 'Argument types do not match' で落ちる（@() の List<object> 用の近道が包みを外さない）。
# 同じ関数内では ToArray() で配列へ戻す。
for _ps_name, _ps_text in (('server.ps1', server),):
    for _chunk in re.split(r'(?m)^function ', _ps_text):
        for _list_var in set(re.findall(r'\$([A-Za-z_]\w*)\s*=\s*New-Object\s+\'?System\.Collections\.Generic\.List\[', _chunk)):
            if re.search(r'\$' + _list_var + r'\s*=\s*\$' + _list_var + r'\.ToArray\(\)', _chunk):
                continue
            if re.search(r'@\(\s*\$' + _list_var + r'\s*\)', _chunk):
                raise SystemExit(f'{_ps_name}: @(${_list_var}) on a New-Object generic collection fails on Windows PowerShell 5.1; use ToArray()')
# ハッシュとコピーは大きな読み込みバッファで、共有モード（Excel で開いていても読める）は変えない。
_buffer_at = server.find('$Script:FileReadBufferSize = 1MB')
if _buffer_at < 0 or _buffer_at > server.find('function New-Sha256('):
    raise SystemExit('the file read buffer must be defined before New-Sha256')
_open_shared = _ps_function(server, 'Open-FileSharedRead', 'server.ps1')
for needed in ['[IO.FileAccess]::Read', '([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete)', '$Script:FileReadBufferSize', '[IO.FileOptions]::SequentialScan']:
    if needed not in _open_shared:
        raise SystemExit(f'Open-FileSharedRead must keep shared read access with a large buffer: {needed}')
if '$fs = Open-FileSharedRead $Path' not in _ps_function(server, 'New-Sha256', 'server.ps1'):
    raise SystemExit('New-Sha256 must read through the large shared-read buffer')
_copy_shared = _ps_function(server, 'Copy-FileSharedRead', 'server.ps1')
if '$inStream = Open-FileSharedRead $Source' not in _copy_shared or '$inStream.CopyTo($outStream, $Script:FileReadBufferSize)' not in _copy_shared:
    raise SystemExit('Copy-FileSharedRead must copy through the large shared-read buffer')

# 2026-12-25 一本道3ステップへの組み直し -------------------------------------
# 工程の呼び名は、進行バー・画面名・案内で1つだけにする。別名が戻ると同じ工程か分からなくなる。
_step_names = {'excel': '1. 原稿をそろえる', 'pages': '2. 順番とページを整える', 'final': '3. 提出用PDFをつくる'}
_step_bar = html.split('class="step-bar"', 1)[1].split('</nav>', 1)[0]
for _view, _name in _step_names.items():
    if f'data-view-nav="{_view}"' not in _step_bar or _name not in _step_bar:
        raise SystemExit(f'the step bar must carry the shared step name: {_name}')
    if f"{_view}: '{_name}'" not in appjs:
        raise SystemExit(f'VIEW_NAMES must match the step bar: {_name}')
    if html.count(f'data-view-nav="{_view}"') != 1:
        raise SystemExit(f'{_view} must have exactly one navigation entry')
# 最初の画面は、目的・主ボタン・対応形式だけ。手順の説明図や番号つきの小見出しを戻さない。
_first_run = html.split('id="source-first-run"', 1)[1].split('</section>', 1)[0]
if _first_run.count('class="btn primary') != 1 or 'id="welcome-start-btn"' not in _first_run:
    raise SystemExit('the first-run screen must have exactly one primary button')
for _ornament in ['welcome-steps', 'welcome-figure', 'onboarding-guide', 'class="eyebrow"', 'class="stats-grid"', '手順 1 / 3', '提出用PDF作成ツール']:
    if _ornament in html or _ornament in appjs:
        raise SystemExit(f'decorative label or duplicated onboarding must not return: {_ornament}')
# 左端の色帯は、border-left・inset の影・疑似要素のどの書き方でも使わない。
_bands = re.findall(r'border-(?:left|inline-start)(?:-width)?:\s*(?:[3-9]|\d{2,})(?:\.\d+)?px[^;}]*', css) \
    + re.findall(r'inset\s+-?[1-9]\d*(?:\.\d+)?px\s+0(?:px)?\s+0(?:px)?\s[^;},]*', css)
if _bands:
    raise SystemExit(f'colored left bands must not be used: {_bands[:3]}')
# 読み込み中の形は .ui-skeleton の1種類だけ。回転する印は使わない。
if '.ui-skeleton{' not in css or 'rotate(360deg)' in css or 'spinner' in css or 'spinner' in html:
    raise SystemExit('loading states must use the single .ui-skeleton component')
# 窓は1枚だけ見せる。確認・位置を指定した移動・差分を開いている間、背後の窓を退避する。
for _stash in ['body:has(#confirm-modal:not(.hidden)) :is(.modal,.diff-modal):not(#confirm-modal)', 'body:has(#spread-move-modal:not(.hidden)) #preview-modal', 'body:has(#diff-modal:not(.hidden)) :is(#pack-change-modal,#preview-modal)']:
    if _stash not in css:
        raise SystemExit(f'only one dialog may be visible at a time: {_stash}')
# 正常な状態に札を付けない。
for _pill in ["badge('変換PDFは最新'", "badge('準備完了'", "complete:['完了'"]:
    if _pill in appjs:
        raise SystemExit(f'badges are for exceptions only: {_pill}')
for _stale in ['class="sidebar', 'id="sidebar', '原稿を登録・PDF化', '未登録原稿', '登録済み原稿']:
    if _stale in html:
        raise SystemExit(f'the replaced navigation or wording must not return: {_stale}')
if '.sidebar' in css or '--sidebar-w' in css:
    raise SystemExit('the fixed sidebar must not return to the stylesheet')
if 'id="manage-pack-templates-btn"' not in html.split('id="app-menu-popover"', 1)[1].split('</header>', 1)[0]:
    raise SystemExit('template management belongs to the settings menu')

# 初回は、主ボタン1つでフォルダー選択が開き、一式の名前を聞いて足止めしない。
if '資料フォルダーを選んで始める</button>' not in html or "bind('welcome-start-btn','click',()=>chooseSubmissionFolder(" not in appjs:
    raise SystemExit('the welcome button must open the folder picker directly')
_quick_start = appjs.split('async function quickStartFolder(', 1)[1].split('\nasync function ', 1)[0]
for needed in ["'/api/v2/quick-start-folder'", 'openDialog:true', 'autoCreatePack:true', 'isUnknownApiRoute(error)', "'/api/submission/select-and-start'"]:
    if needed not in _quick_start:
        raise SystemExit(f'quick start must create the set and keep the older API as fallback: {needed}')
_first_run = appjs.split('async function continueFirstRunAfterFolderSelection(', 1)[1].split('\nasync function ', 1)[0]
if "openPackEditor('create')" in _first_run:
    raise SystemExit('the first run must not stop at the naming dialog')

# 取り込みは1操作でPDF化まで進む。配置先は出力先の設定に任せ、画面側で main に固定しない。
_register = appjs.split('async function registerSelected(', 1)[1].split('\nasync function ', 1)[0]
for needed in ['autoFallbackToFirstTarget:true', 'autoStartRender:true', 'excelSheetSelectionMode:']:
    if needed not in _register:
        raise SystemExit(f'one-step import must send: {needed}')
if re.search(r"""['"]main['"]""", _register):
    raise SystemExit('one-step import must not hard-code the destination')
for needed in ['id="register-sheet-mode-field"', '数字名のシートのみ', '表示中のすべてのシート']:
    if needed not in html:
        raise SystemExit(f'the Excel sheet choice must be visible before import: {needed}')
for needed in ["'/api/v2/sources/switch-sheet-mode'", '表示中の全シートで取り込む', '全シートを含める', "'no-numeric-sheets'"]:
    if needed not in appjs:
        raise SystemExit(f'the one-click sheet recovery is missing: {needed}')

# 未振り分けの救済は、本人が外したページを混ぜない。提出用PDFの画面には置かない。
_rescue = appjs.split('async function assignUndecidedPages(', 1)[1].split('\nasync function ', 1)[0]
if 'includeExcludedByUser:false' not in _rescue or 'includeExcludedByUser:true' in appjs:
    raise SystemExit('the rescue action must never pull back pages the user excluded')
if 'snapshotId' not in _rescue or '元に戻す' not in _rescue:
    raise SystemExit('the rescue action must offer undo from its snapshot')
if 'data-assign-unassigned' in html.split('data-view-panel="final"', 1)[1].split('data-view-panel="history"', 1)[0] or 'id="pages-rescue"' not in html:
    raise SystemExit('the rescue banner belongs to the page step only')

# 番号の印は、実際の出力と同じ計算（physicalPages）だけから出す。再計算中は番号を見せない。
_badges = _js_function('buildPageNumberBadges')
if 'physicalPages' not in _badges or 'numberingMode' not in _badges or "'更新中'" not in _badges:
    raise SystemExit('page number badges must come from the server page table')
if 'snapshot?.physicalPages' not in _js_function('refreshPageNumberBadges'):
    raise SystemExit('page number badges must read the readiness snapshot of each destination')

# どの小窓にも、右上に見える「閉じる」を置く。
_modals = re.findall(r'id="([a-z-]+-modal)"', html)
if len(_modals) != 10:
    raise SystemExit(f'expected ten dialogs, found {len(_modals)}')
for _modal in _modals:
    _head = re.split(r'class="(?:modal-head|diff-header)"', html.split(f'id="{_modal}"', 1)[1], maxsplit=1)[1][:1600]
    _head = re.split(r'</header>|class="[a-z-]*(?:body|list|tools|viewers|versions|controls)\b', _head, maxsplit=1)[0]
    if not re.search(r'>\s*閉じる\s*</button>', _head):
        raise SystemExit(f'dialog has no visible close button in its head: {_modal}')
for _target in re.findall(r'data-modal-close="([^"]+)"', html):
    if f'id="{_target}"' not in html:
        raise SystemExit(f'dialog close button points at a missing control: {_target}')
if 'id="error-detail"' not in html or 'id="error-detail-text"' not in html:
    raise SystemExit('technical error detail must be folded, not mixed into the message')
if 'デスクトップ' in html.split('id="shutdown-screen"', 1)[1].split('id="relink-bulk-modal"', 1)[0]:
    raise SystemExit('the closing screen must not assume where the launcher is')

# 綴じ代の2つ穴は表紙とステップ2のページカードに残す。
if 'class="bind-mark"' not in html:
    raise SystemExit('the binding mark is missing from the header')
for needed in ['.bind-mark>i', '.page-thumb-card::before{']:
    if needed not in css:
        raise SystemExit(f'binding mark style missing: {needed}')

print('selfcheck ok' + (' (static only)' if STATIC_ONLY else ''))
