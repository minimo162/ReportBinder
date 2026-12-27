param(
    [Parameter(Mandatory=$false)]
    [string]$OutputDir = (Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'ReportBinder\release'),
    [Parameter(Mandatory=$false)]
    [switch]$SharedFolderOnly,
    [Parameter(Mandatory=$false)]
    [switch]$NoOpen,
    [switch]$SkipEvidenceGate
)

$ErrorActionPreference = 'Stop'
$root = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\..'))
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$OutputDir = [IO.Path]::GetFullPath($OutputDir)
if ($SkipEvidenceGate) {
    $skipError = 'SkipEvidenceGate is restricted to verify-run temporary directories.'
    $separator = [IO.Path]::DirectorySeparatorChar
    $tempRoot = [IO.Path]::GetFullPath([IO.Path]::GetTempPath()).TrimEnd($separator)
    $tempPrefix = $tempRoot + $separator
    if (-not $OutputDir.StartsWith($tempPrefix, [StringComparison]::OrdinalIgnoreCase) -or
        $OutputDir.Substring($tempRoot.Length) -notmatch '(?i)[\\/]verify-run-[a-z0-9_-]+([\\/]|$)') {
        throw $skipError
    }

    # A junction or symlink below TEMP could redirect the build outside it.
    for ($path = $OutputDir.TrimEnd($separator); $path.Length -gt $tempRoot.Length; $path = [IO.Path]::GetDirectoryName($path)) {
        try {
            $attributes = [IO.File]::GetAttributes($path)
        } catch [IO.FileNotFoundException], [IO.DirectoryNotFoundException] {
            continue
        }
        if ($attributes -band [IO.FileAttributes]::ReparsePoint) { throw $skipError }
    }
}
$rootPrefix = $root
if (-not $rootPrefix.EndsWith([IO.Path]::DirectorySeparatorChar)) {
    $rootPrefix += [IO.Path]::DirectorySeparatorChar
}
if ($OutputDir -eq $root -or $OutputDir.StartsWith($rootPrefix, [StringComparison]::OrdinalIgnoreCase)) {
    throw '出力先にはReportBinderの元フォルダー配下を指定できません。'
}

function Invoke-SelfCheck {
    $script = Join-Path $root 'app\tools\selfcheck.py'
    $python = Get-Command python -ErrorAction SilentlyContinue
    if ($python) { & $python.Source $script; if ($LASTEXITCODE -ne 0) { throw 'selfcheckに失敗しました。' }; return }
    $python = Get-Command py -ErrorAction SilentlyContinue
    if ($python) { & $python.Source -3 $script; if ($LASTEXITCODE -ne 0) { throw 'selfcheckに失敗しました。' }; return }
    throw 'Pythonが見つかりません。先に app\tools\selfcheck.py を実行してください。'
}

function Invoke-ThirdPartyCheck([bool]$RequirePortableJava) {
    $script = Join-Path $root 'app\tools\verify-thirdparty.ps1'
    if (-not (Test-Path -LiteralPath $script)) {
        throw "依存物検証スクリプトが見つかりません: $script"
    }
    if ($RequirePortableJava) {
        & $script -RequirePdfJs -RequirePortableJava
    } else {
        & $script -RequirePdfJs
    }
    if ($LASTEXITCODE -ne 0) {
        throw '第三者依存物の検証に失敗しました。app\tools\install-thirdparty.cmd を実行してください。'
    }
}

function Assert-StagedDependencies([string]$StageRoot, [bool]$IncludeJava) {
    $required = @(
        (Join-Path $StageRoot 'app\lib\pdfbox\pdfbox-app.jar'),
        (Join-Path $StageRoot 'app\lib\pdfbox\ReportPdfComposer.jar'),
        (Join-Path $StageRoot 'app\web\pdfjs\pdf.min.mjs'),
        (Join-Path $StageRoot 'app\web\pdfjs\pdf.worker.min.mjs'),
        (Join-Path $StageRoot 'app\web\pdfjs\LICENSE')
    )
    if ($IncludeJava) {
        $required += (Join-Path $StageRoot 'app\lib\java\bin\java.exe')
        $required += (Join-Path $StageRoot 'app\lib\java\release')
        $required += (Join-Path $StageRoot 'app\lib\java\NOTICE')
        $required += (Join-Path $StageRoot 'app\lib\java\JAVA_VERSION.txt')
    }
    $missing = @($required | Where-Object { -not (Test-Path -LiteralPath $_ -PathType Leaf) })
    $maps = Join-Path $StageRoot 'app\web\pdfjs\cmaps'
    $fonts = Join-Path $StageRoot 'app\web\pdfjs\standard_fonts'
    if (-not (Get-ChildItem -LiteralPath $maps -File -Filter '*.bcmap' | Where-Object { $_.Length -gt 0 })) {
        $missing += "$maps\*.bcmap"
    }
    if (-not (Get-ChildItem -LiteralPath $fonts -File | Where-Object { $_.Extension -in '.pfb', '.ttf' -and $_.Length -gt 0 })) {
        $missing += "$fonts\*.pfb or *.ttf"
    }
    if ($missing.Count -gt 0) {
        throw ("配布物に必要な依存ファイルがありません:`n" + ($missing -join "`n"))
    }
    Add-Type -AssemblyName System.IO.Compression.FileSystem | Out-Null
    $composer = [IO.Compression.ZipFile]::OpenRead((Join-Path $StageRoot 'app\lib\pdfbox\ReportPdfComposer.jar'))
    try {
        foreach ($entry in @('ReportPdfComposer.class','ReportPdfComposer$ContentSpec.class','BatchPdfSplitter.class','PdfPageAnalyzer.class','PdfBatchRasterizer.class')) {
            if ($null -eq $composer.GetEntry($entry)) { throw "配布物のPDF組版jarに必要なクラスがありません: $entry" }
        }
    } finally { $composer.Dispose() }
}

function Remove-PathIfExists([string]$Path) {
    if (Test-Path -LiteralPath $Path) {
        Remove-Item -LiteralPath $Path -Recurse -Force
    }
}

function Remove-RuntimeFiles([string]$StageRoot) {
    foreach ($path in @(
        (Join-Path $StageRoot 'app\config.json'),
        (Join-Path $StageRoot 'app\thirdparty-cache'),
        (Join-Path $StageRoot 'app\logs'),
        (Join-Path $StageRoot 'app\lib\pdfbox\classes')
    )) {
        Remove-PathIfExists $path
    }
    New-Item -ItemType Directory -Path (Join-Path $StageRoot 'app\logs') -Force | Out-Null
    New-Item -ItemType File -Path (Join-Path $StageRoot 'app\logs\.gitkeep') -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $StageRoot 'app\thirdparty-cache') -Force | Out-Null
    Get-ChildItem -LiteralPath $StageRoot -Recurse -Force -File | Where-Object {
        $_.Name -like 'job_*.json' -or $_.Name -like '~building_*.pdf' -or
        $_.Name -like '*.tmp' -or $_.Name -like '*.pyc'
    } | Remove-Item -Force -ErrorAction SilentlyContinue
    Get-ChildItem -LiteralPath $StageRoot -Recurse -Force -Directory |
        Where-Object { $_.Name -eq '__pycache__' } |
        Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
    Get-ChildItem -LiteralPath $StageRoot -Recurse -Force -Directory |
        Where-Object { $_.Name -eq '_reportbinder' -or $_.Name -eq '出力' } |
        Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
}

function Remove-ReleaseDevelopmentFiles([string]$StageRoot) {
    foreach ($relativePath in @(
        '.git', '.github', '.agents', '.codex', '.gitignore', '.claude', '.verify-evidence', 'AGENTS.md', 'CLAUDE.md',
        'app\lib\pdfbox\src', 'app\lib\pdfbox\build.ps1',
        'app\tools\fixtures', 'app\tools\selfcheck.py',
        'app\tools\schema-v3-selfcheck.ps1', 'app\tools\source-adapter-selfcheck.ps1',
        'app\tools\pdf-source-adapter-selfcheck.ps1', 'app\tools\word-source-adapter-selfcheck.ps1',
        'app\tools\history-generalization-selfcheck.ps1', 'app\tools\final-composition-selfcheck.py',
        'app\tools\create-word-adapter-fixtures.py', 'app\tools\operational-readiness-selfcheck.ps1',
        'app\tools\create-scale-benchmark-fixtures.py', 'app\tools\create-scale-benchmark-workbooks.mjs',
        'app\tools\scale-benchmark.ps1', 'docs\SCALE_BENCHMARK.md', 'docs\benchmarks',
        'app\tools\ci-selfcheck.ps1', 'app\tools\history-logic-selfcheck.ps1',
        'app\tools\create-pdf-diff-corpus.py', 'app\tools\pdf-diff-corpus-selfcheck.ps1',
        'docs\PDF_DIFF_CORPUS.md',
        'app\tools\ci-requirements.txt',
        # tests は丸ごと開発専用。ファイルを1本ずつ並べていたため
        # tests\diff-regression.mjs が漏れて配布物に入っていた。追加のたびに
        # ここへ書き足す形だと同じ取りこぼしが繰り返される。
        'tests',
        # ci-selfcheck.ps1 からしか呼ばれない開発専用。配布物へ混入していたうえ、
        # 版番号の門から見ると「配布対象が変わった」と判定され、利用者の挙動が
        # 1バイトも変わらない変更にまで版番号の更新を強いていた。
        'app\tools\pack-lifecycle-selfcheck.ps1', 'app\tools\custom-pack-workflow-selfcheck.ps1',
        'app\tools\output-publish-selfcheck.ps1', 'app\tools\pack-change-selfcheck.ps1',
        'app\tools\package-release.ps1'
    )) { Remove-PathIfExists (Join-Path $StageRoot $relativePath) }
}

# 完全性マニフェストの除外規則。launch.ps1 に同じ関数があり、両者が一致していることを
# selfcheck.py が検査する。片方だけを変えると検証が素通りするため、必ず同時に直すこと。
function Test-IntegrityExcludedPath([string]$RelativePath) {
    if ($RelativePath -eq 'integrity-manifest.json') { return $true }
    if ($RelativePath -eq 'config.json') { return $true }
    $top = ($RelativePath -split '/')[0]
    return ($top -in @('logs', 'thirdparty-cache'))
}

# 共有フォルダーの配布ツリーは、各利用者のPCへそのままコピーされてから実行される。
# コピー前に照合できるよう、app配下の全ファイルのSHA-256とサイズを記録する。
# launch.ps1 側の検証と対になっているため、除外規則を両者で一致させること。
function Write-IntegrityManifest([string]$StageRoot) {
    $appRoot = Join-Path $StageRoot 'app'
    $prefix = [IO.Path]::GetFullPath($appRoot).TrimEnd([IO.Path]::DirectorySeparatorChar) + [IO.Path]::DirectorySeparatorChar
    $manifestPath = Join-Path $appRoot 'integrity-manifest.json'
    Remove-PathIfExists $manifestPath
    $runtimeVersion = 'legacy'
    try { $runtimeVersion = [string]((Get-Content -LiteralPath (Join-Path $appRoot 'runtime-version.json') -Raw -Encoding UTF8 | ConvertFrom-Json).version) } catch { }
    $files = [ordered]@{}
    $count = 0
    foreach ($file in @(Get-ChildItem -LiteralPath $appRoot -Recurse -File -Force | Sort-Object FullName)) {
        $relative = $file.FullName.Substring($prefix.Length) -replace '\\', '/'
        if (Test-IntegrityExcludedPath $relative) { continue }
        $files[$relative] = [ordered]@{
            sha256 = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
            size = [int64]$file.Length
        }
        $count++
    }
    if ($count -lt 1) { throw '完全性マニフェストの対象ファイルが見つかりません。' }
    $manifest = [ordered]@{
        schemaVersion = 1
        product = 'ReportBinder'
        runtimeVersion = $runtimeVersion
        createdAt = (Get-Date).ToString('o')
        fileCount = $count
        files = $files
    }
    [IO.File]::WriteAllText($manifestPath, ($manifest | ConvertTo-Json -Depth 6), [Text.UTF8Encoding]::new($false))
    # パイプラインへ出力すると呼び出し元の戻り値（作成したフォルダーのパス）へ混ざり、
    # 配列になったパスでエクスプローラーが別の場所を開いていた。表示だけにする。
    Write-Host ("integrity manifest: {0} files" -f $count)
}

function Write-ReleaseManifest([string]$StageRoot, [string]$Flavor, [bool]$IncludeJava) {
    $runtimeVersion = 'legacy'
    $runtimePath = Join-Path $StageRoot 'app\runtime-version.json'
    if (Test-Path -LiteralPath $runtimePath) {
        try { $runtimeVersion = [string]((Get-Content -LiteralPath $runtimePath -Raw -Encoding UTF8 | ConvertFrom-Json).version) } catch { }
    }
    $composerPath = Join-Path $StageRoot 'app\lib\pdfbox\ReportPdfComposer.jar'
    $pdfboxPath = Join-Path $StageRoot 'app\lib\pdfbox\pdfbox-app.jar'
    $manifest = [ordered]@{
        schemaVersion=1; product='ReportBinder'; flavor=$Flavor; runtimeVersion=$runtimeVersion
        createdAt=(Get-Date).ToString('o'); portableJavaIncluded=$IncludeJava
        sha256=[ordered]@{
            composer=(Get-FileHash -LiteralPath $composerPath -Algorithm SHA256).Hash.ToLowerInvariant()
            pdfbox=(Get-FileHash -LiteralPath $pdfboxPath -Algorithm SHA256).Hash.ToLowerInvariant()
        }
    }
    [IO.File]::WriteAllText((Join-Path $StageRoot 'release-manifest.json'), ($manifest | ConvertTo-Json -Depth 5), [Text.UTF8Encoding]::new($false))
}

function Remove-SharedFolderDevelopmentFiles([string]$StageRoot) {
    foreach ($relativePath in @(
        '.git',
        '.github',
        '.agents',
        '.codex',
        '.gitignore',
        'CHANGELOG_V4.md',
        'CHANGELOG_V5.md',
        '共有フォルダー用フォルダー作成.cmd',
        'docs\API.md',
        'docs\ReportBinder_UIUX改修指示書_V4.md',
        'app\lib\pdfbox\src',
        'app\lib\pdfbox\build.ps1',
        'app\tools\fixtures',
        'app\tools\selfcheck.py',
        'app\tools\create-scale-benchmark-fixtures.py',
        'app\tools\create-scale-benchmark-workbooks.mjs',
        'app\tools\scale-benchmark.ps1',
        'app\tools\ci-selfcheck.ps1',
        'app\tools\history-logic-selfcheck.ps1',
        'app\tools\create-pdf-diff-corpus.py',
        'app\tools\pdf-diff-corpus-selfcheck.ps1',
        'tests\pdf-diff-corpus.mjs',
        'docs\PDF_DIFF_CORPUS.md',
        'app\tools\ci-requirements.txt',
        'docs\SCALE_BENCHMARK.md',
        'docs\benchmarks',
        'app\tools\package-release.ps1'
    )) {
        Remove-PathIfExists (Join-Path $StageRoot $relativePath)
    }
    # 配布先は完成済みのオフライン版なので、空の実行時フォルダーも持ち込まない。
    Remove-PathIfExists (Join-Path $StageRoot 'app\logs')
    Remove-PathIfExists (Join-Path $StageRoot 'app\thirdparty-cache')
}

function Assert-SharedFolderLayout([string]$StageRoot) {
    $required = @(
        '資料をPDFにまとめる.cmd',
        'README.md',
        'THIRD_PARTY_NOTICES.md',
        'release-manifest.json',
        'app\launch.ps1',
        'app\server.ps1',
        'app\default-config.json',
        'app\runtime-version.json',
        'app\web\index.html'
    )
    $missing = @($required | Where-Object {
        -not (Test-Path -LiteralPath (Join-Path $StageRoot $_) -PathType Leaf)
    })
    if ($missing.Count -gt 0) {
        throw ("共有フォルダー用配布物の必須ファイルがありません:`n" + ($missing -join "`n"))
    }

    $forbidden = @(
        '日本語管理.cmd',
        '英語管理.cmd',
        '日本語管理.vbs',
        '英語管理.vbs',
        '共有フォルダー用フォルダー作成.cmd',
        '.git',
        '.github',
        'app\config.json',
        'app\logs',
        'app\thirdparty-cache',
        'app\lib\pdfbox\src',
        'app\lib\pdfbox\build.ps1',
        'app\tools\fixtures',
        'app\tools\selfcheck.py',
        'app\tools\package-release.ps1',
        'app\tools\schema-v3-selfcheck.ps1',
        'app\tools\output-publish-selfcheck.ps1',
        'app\tools\pack-change-selfcheck.ps1',
        'app\tools\source-adapter-selfcheck.ps1',
        'app\tools\pdf-source-adapter-selfcheck.ps1',
        'app\tools\word-source-adapter-selfcheck.ps1',
        'app\tools\history-generalization-selfcheck.ps1',
        'app\tools\final-composition-selfcheck.py',
        'app\tools\create-word-adapter-fixtures.py',
        'app\tools\operational-readiness-selfcheck.ps1',
        'app\tools\create-scale-benchmark-fixtures.py',
        'app\tools\create-scale-benchmark-workbooks.mjs',
        'app\tools\scale-benchmark.ps1',
        'app\tools\ci-selfcheck.ps1',
        'app\tools\history-logic-selfcheck.ps1',
        'app\tools\create-pdf-diff-corpus.py',
        'app\tools\pdf-diff-corpus-selfcheck.ps1',
        'tests\pdf-diff-corpus.mjs',
        'docs\PDF_DIFF_CORPUS.md',
        'app\tools\ci-requirements.txt',
        'docs\SCALE_BENCHMARK.md',
        'docs\benchmarks'
    )
    $remaining = @($forbidden | Where-Object {
        Test-Path -LiteralPath (Join-Path $StageRoot $_)
    })
    if ($remaining.Count -gt 0) {
        throw ("共有フォルダー用配布物に不要なファイルが残っています:`n" + ($remaining -join "`n"))
    }
}

function Copy-ReleaseSource([string]$StageRoot) {
    $excludedTopLevelNames = @('.git', '.github', '.agents', '.codex', '.gitignore', '.claude', '.verify-evidence', 'AGENTS.md', 'CLAUDE.md', 'tmp')
    foreach ($item in (Get-ChildItem -LiteralPath $root -Force)) {
        if ($excludedTopLevelNames -contains $item.Name) { continue }
        Copy-Item -LiteralPath $item.FullName -Destination $StageRoot -Recurse -Force
    }
}

function Get-UniqueReleasePath([string]$BasePath) {
    $candidate = $BasePath
    $index = 2
    while (Test-Path -LiteralPath $candidate) {
        $candidate = $BasePath + '_' + $index
        $index++
    }
    return $candidate
}

function Copy-DirectoryContents([string]$SourceDir, [string]$DestinationDir) {
    New-Item -ItemType Directory -Path $DestinationDir -Force | Out-Null
    foreach ($item in (Get-ChildItem -LiteralPath $SourceDir -Force)) {
        Copy-Item -LiteralPath $item.FullName -Destination $DestinationDir -Recurse -Force
    }
}

function Publish-SharedFolderStage([string]$StageRoot, [string]$TargetRoot) {
    $moveMessage = ''
    $publishedByMove = $false
    try {
        [void](Move-Item -LiteralPath $StageRoot -Destination $TargetRoot)
        $publishedByMove = $true
    } catch {
        $moveMessage = $_.Exception.Message
        # OneDriveやウイルス対策がディレクトリ移動だけを拒否する場合は、
        # 完成済みstageの内容をコピーし、コピー先をもう一度検証する。
        if (-not (Test-Path -LiteralPath $StageRoot) -and (Test-Path -LiteralPath $TargetRoot)) {
            $publishedByMove = $true
        } else {
            if (Test-Path -LiteralPath $TargetRoot) {
                Remove-Item -LiteralPath $TargetRoot -Recurse -Force -ErrorAction SilentlyContinue
            }
            $buildingMarker = Join-Path $TargetRoot '_作成中.txt'
            try {
                New-Item -ItemType Directory -Path $TargetRoot -Force | Out-Null
                New-Item -ItemType File -Path $buildingMarker -Force | Out-Null
                [void](Copy-DirectoryContents -SourceDir $StageRoot -DestinationDir $TargetRoot)
            } catch {
                if (Test-Path -LiteralPath $TargetRoot) {
                    Remove-Item -LiteralPath $TargetRoot -Recurse -Force -ErrorAction SilentlyContinue
                }
                throw ("完成フォルダーをコピーできませんでした。フォルダー移動: {0} / 内容コピー: {1}" -f $moveMessage, $_.Exception.Message)
            }
        }
    }

    try {
        [void](Assert-StagedDependencies -StageRoot $TargetRoot -IncludeJava $true)
        [void](Assert-SharedFolderLayout $TargetRoot)
        $buildingMarker = Join-Path $TargetRoot '_作成中.txt'
        if (Test-Path -LiteralPath $buildingMarker) {
            Remove-Item -LiteralPath $buildingMarker -Force
        }
    } catch {
        if (Test-Path -LiteralPath $TargetRoot) {
            Remove-Item -LiteralPath $TargetRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
        throw
    }

    if (-not $publishedByMove) {
        Write-Warning ("フォルダー移動が拒否されたため、内容コピーで安全に作成しました: {0}" -f $moveMessage)
    }
    # 呼び出し元はこの戻り値をそのまま開くので、作成したフォルダーのパス1つだけを返す。
    return [string]$TargetRoot
}

function Invoke-ReleaseEvidenceGate {
    if ($SkipEvidenceGate) { return }
    $skill = Join-Path $root '.agents\skills\verify-report-binder'
    $verify = Join-Path $skill 'scripts\Invoke-Verify.ps1'
    $gate = Join-Path $env:USERPROFILE '.agents\skills\assert-evidence\scripts\Test-VerifyEvidence.ps1'
    & powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $verify -Tier Fast | Out-Host
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
    & $gate -RepoRoot $root -RequiredTier fast -RequiredFeatureIds @('F-01','F-02','F-03') -ScanPaths (Join-Path $skill 'fixtures') | Out-Host
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}

function New-SharedFolderRelease {
    # OneDrive配下でのstagingは同期処理に掴まれやすいため、OSの一時領域で完成させる。
    $tempBase = Join-Path ([IO.Path]::GetTempPath()) ('ReportBinderShared_' + [guid]::NewGuid().ToString('N'))
    $stage = Join-Path $tempBase 'ReportBinder'
    New-Item -ItemType Directory -Path $stage -Force | Out-Null
    try {
        # 戻り値は作成したフォルダーのパス1つだけにする。途中の処理が何か出力すると
        # 戻り値が配列になり、完了後に別の場所を開いてしまうため、出力は全て捨てる。
        [void](Copy-ReleaseSource $stage)
        [void](Remove-RuntimeFiles $stage)
        [void](Remove-ReleaseDevelopmentFiles $stage)
        [void](Remove-SharedFolderDevelopmentFiles $stage)
        [void](Write-ReleaseManifest $stage 'shared-folder-offline' $true)
        # マニフェストは全ファイル削除が終わった後に作る。順序を変えると、削除済みの
        # ファイルが記録されて利用者側の検証が必ず失敗する。
        [void](Write-IntegrityManifest $stage)
        [void](Assert-StagedDependencies -StageRoot $stage -IncludeJava $true)
        [void](Assert-SharedFolderLayout $stage)

        $targetBase = Join-Path $OutputDir ("ReportBinder_共有フォルダー用_{0}" -f $stamp)
        $target = [string](Get-UniqueReleasePath $targetBase)
        $published = [string](Publish-SharedFolderStage -StageRoot $stage -TargetRoot $target)
        if ($published -ne $target) {
            throw ("作成したフォルダーのパスを正しく受け取れませんでした: {0}" -f $published)
        }
        return $target
    } finally {
        if (Test-Path -LiteralPath $tempBase) {
            Remove-Item -LiteralPath $tempBase -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

function New-ReleaseZip([string]$Suffix, [bool]$IncludeJava) {
    $tempBase = Join-Path ([IO.Path]::GetTempPath()) "ReportBinderPackage_$([guid]::NewGuid().ToString('N'))"
    $stage = Join-Path $tempBase 'ReportBinder'
    New-Item -ItemType Directory -Path $stage -Force | Out-Null
    try {
        Copy-ReleaseSource $stage
        Remove-RuntimeFiles $stage
        Remove-ReleaseDevelopmentFiles $stage
        if (-not $IncludeJava) {
            $java = Join-Path $stage 'app\lib\java'
            if (Test-Path -LiteralPath $java) { Remove-Item -LiteralPath $java -Recurse -Force }
        }
        [void](Write-ReleaseManifest $stage $Suffix $IncludeJava)
        [void](Write-IntegrityManifest $stage)
        [void](Assert-StagedDependencies -StageRoot $stage -IncludeJava $IncludeJava)
        $zip = Join-Path $OutputDir "ReportBinder_V5_${Suffix}_${stamp}.zip"
        if (Test-Path -LiteralPath $zip) { Remove-Item -LiteralPath $zip -Force }
        [void](New-Utf8Zip $stage $zip)
        return [string]$zip
    } finally {
        if (Test-Path -LiteralPath $tempBase) {
            Remove-Item -LiteralPath $tempBase -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

function New-Utf8Zip([string]$SourceDir, [string]$ZipPath) {
    # Compress-Archive does not reliably mark non-ASCII entry names as UTF-8 for Windows Explorer.
    Add-Type -AssemblyName System.IO.Compression | Out-Null
    Add-Type -AssemblyName System.IO.Compression.FileSystem | Out-Null
    $baseParent = Split-Path -Parent $SourceDir
    $fs = [System.IO.File]::Open($ZipPath, [System.IO.FileMode]::Create)
    $archive = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create, $false, [System.Text.Encoding]::UTF8)
    try {
        foreach ($file in (Get-ChildItem -LiteralPath $SourceDir -Recurse -File -Force)) {
            $rel = $file.FullName.Substring($baseParent.Length + 1).Replace([char]92, [char]47)
            [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
                $archive,
                $file.FullName,
                $rel,
                [System.IO.Compression.CompressionLevel]::Optimal
            )
        }
    } finally {
        $archive.Dispose()
        $fs.Dispose()
    }
}

if ($SharedFolderOnly) {
    # 開発リポジトリ全体を対象にするselfcheckは、ローカルのログやキャッシュでも失敗する。
    # 共有配布作成では、実際に配布するstagingの依存物と完成レイアウトだけを検証する。
    # 共有フォルダー版は、ネットワーク接続なしで各PCへローカル展開できる完成版に限定する。
    Invoke-ThirdPartyCheck $true
    Invoke-ReleaseEvidenceGate
    [void][IO.Directory]::CreateDirectory($OutputDir)
    $sharedFolder = New-SharedFolderRelease
    Write-Host "共有フォルダー用の完成フォルダーを作成しました:`n$sharedFolder"
    if (-not $NoOpen) {
        # エクスプローラーへ手組みのクォートで渡すと、パスが崩れたときに既定の場所
        # （ドキュメント等）が開く。作成したフォルダーがあることを確かめてから直接開く。
        if ([string]::IsNullOrWhiteSpace($sharedFolder) -or
            -not (Test-Path -LiteralPath $sharedFolder -PathType Container)) {
            Write-Warning "作成したフォルダーが見つからないため開きませんでした。作成先を手動で開いてください: $sharedFolder"
        } else {
            try {
                Invoke-Item -LiteralPath $sharedFolder
            } catch {
                Write-Warning "エクスプローラーを開けませんでした。作成先を手動で開いてください: $sharedFolder"
            }
        }
    }
    exit 0
}

Invoke-SelfCheck
# PDFBox and PDF.js are included in both ZIP release variants.
Invoke-ThirdPartyCheck $false
# The offline-complete release must contain its own verified portable JRE even if system Java exists.
Invoke-ThirdPartyCheck $true

Invoke-ReleaseEvidenceGate
[void][IO.Directory]::CreateDirectory($OutputDir)
$offline = New-ReleaseZip 'オフライン完結版' $true
$online  = New-ReleaseZip 'オンライン導入版' $false
Write-Host "作成しました:`n$offline`n$online"
