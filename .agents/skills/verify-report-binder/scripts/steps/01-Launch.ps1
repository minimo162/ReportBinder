$output = Join-Path $work '配布 テスト (1)'
& powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $repo 'app\tools\package-release.ps1') -OutputDir $output -SharedFolderOnly -NoOpen -SkipEvidenceGate
if ($LASTEXITCODE -ne 0) { throw 'Offline package build failed' }
$release = @(Get-ChildItem -LiteralPath $output -Directory)
if ($release.Count -ne 1) { throw 'Expected a single release directory' }
foreach ($entry in '.agents','.claude','.verify-evidence','AGENTS.md','CLAUDE.md') {
    if (Test-Path -LiteralPath (Join-Path $release[0].FullName $entry)) { throw "Unexpected release entry: $entry" }
}
$env:REPORTBINDER_LOCAL_CONFIG_ROOT = Join-Path $work 'local'
$env:REPORTBINDER_NO_BROWSER = '1'
$env:RB_NO_PAUSE = '1'
$env:REPORTBINDER_OFFICE_CLAIM_DIR = Join-Path $work 'office'
[void][IO.Directory]::CreateDirectory($env:REPORTBINDER_OFFICE_CLAIM_DIR)
$printer = Get-ItemPropertyValue -LiteralPath 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Devices' -Name 'Microsoft Print to PDF'
if ($printer -notmatch ',(Ne[0-9]+:)$') { throw 'Microsoft Print to PDF device is not available' }
$env:REPORTBINDER_EXCEL_PRINTER = 'Microsoft Print to PDF on ' + $Matches[1]
$scratch = Join-Path $work 'scratch'
[void][IO.Directory]::CreateDirectory($scratch)
$env:TEMP = $scratch
$env:TMP = $scratch
$env:PYTHONDONTWRITEBYTECODE = '1'
$files = @(Get-ChildItem -LiteralPath $release[0].FullName -File -Recurse -Force)
foreach ($file in $files) {
    Set-Content -LiteralPath $file.FullName -Stream Zone.Identifier -Encoding ASCII -Value "[ZoneTransfer]`r`nZoneId=3"
    if ((Get-Content -LiteralPath $file.FullName -Stream Zone.Identifier -Raw) -notmatch '(?m)^ZoneId=3\r?$') {
        throw 'Zone.Identifier could not be verified'
    }
}
Write-Output "Marked $($files.Count) release files with ZoneId=3"
$launcher = Get-Item -LiteralPath (Join-Path $release[0].FullName '資料をPDFにまとめる.cmd')
Push-Location $release[0].FullName
try {
    & '.\資料をPDFにまとめる.cmd'
    if ($LASTEXITCODE -ne 0) { throw 'Distribution launcher failed' }
} finally { Pop-Location }
