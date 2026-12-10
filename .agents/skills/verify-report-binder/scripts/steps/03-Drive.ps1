param([string]$Repo,[string]$Work,[string]$Run,[string]$Edge)
$ErrorActionPreference = 'Stop'
$skill = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path
$started = [DateTime]::UtcNow
try { . (Join-Path $PSScriptRoot '01-Launch.ps1') } catch { Write-Error $_ -ErrorAction Continue; exit 20 }
$env:RB_VERIFY_RELEASE = $release[0].FullName
$env:RB_VERIFY_WORK = $work
$env:RB_VERIFY_EVIDENCE = $run
$env:RB_VERIFY_EDGE = $edge
$env:RB_VERIFY_LAUNCH_MS = [int](([DateTime]::UtcNow - $started).TotalMilliseconds)
& python -u (Join-Path $skill 'fixtures\drive.py')
exit $LASTEXITCODE
