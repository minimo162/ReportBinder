param([ValidateSet('Fast')][string]$Tier='Fast')
$ErrorActionPreference = 'Stop'
$started = [DateTime]::UtcNow
$repo = (Resolve-Path (Join-Path $PSScriptRoot '..\..\..\..')).Path
$skill = Split-Path -Parent $PSScriptRoot
$steps = Join-Path $PSScriptRoot 'steps'
$shared = Join-Path $env:USERPROFILE '.agents\skills\assert-evidence\scripts'
$contract = Get-Content -LiteralPath (Join-Path $skill 'contract.json') -Raw | ConvertFrom-Json
$token = 'verify-run-' + [guid]::NewGuid().ToString('N')
$work = Join-Path ([IO.Path]::GetTempPath()) $token
$evidenceRoot = Join-Path $repo '.verify-evidence'
$runName = $started.ToString('yyyyMMdd_HHmmss_fff') + '_fast_' + $token.Substring(11,8)
$run = Join-Path $evidenceRoot $runName
$code = 10
$doctor = $null
$mutex = [Threading.Mutex]::new($false,'Local\ReportBinder.Verify')
$held = $false
try {
    try { $held = $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $held = $true }
    if (!$held) { throw 'Another ReportBinder verification is running' }
    [void][IO.Directory]::CreateDirectory($work)
    [void][IO.Directory]::CreateDirectory($run)
    . (Join-Path $steps '02-Doctor.ps1')
    $latestSource = Get-ChildItem -LiteralPath $repo -Force | Where-Object Name -NotIn @('.git','.verify-evidence','.claude') | ForEach-Object {
        if ($_.PSIsContainer) { Get-ChildItem -LiteralPath $_.FullName -Recurse -Force -File } else { $_ }
    } | Sort-Object LastWriteTimeUtc -Descending | Select-Object -First 1
    $code = 30
    $argsForDrive = @('-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass','-File',(Join-Path $steps '03-Drive.ps1'),'-Repo',$repo,'-Work',$work,'-Run',$run,'-Edge',$edge[0])
    & (Join-Path $shared 'Invoke-WatchdogProcess.ps1') -FilePath 'powershell.exe' -ArgumentList $argsForDrive -WorkingDirectory $work -LogDirectory $work -RunToken $token -StepName drive -StepTimeoutSec $contract.stepTimeoutSec -StallTimeoutSec $contract.stallTimeoutSec
    $code = $LASTEXITCODE
    if ($code -notin 0,20,30,40,50) { $code = 30 }
} catch {
    Write-Host $_.Exception.Message
} finally {
    try {
        foreach ($name in 'drive.out.log','drive.err.log') {
            $source = Join-Path $work $name
            if (!(Test-Path -LiteralPath $source)) { continue }
            $content = [IO.File]::ReadAllText($source)
            foreach ($pair in @(@($env:TEMP,'%TEMP%'),@($env:LOCALAPPDATA,'%LOCALAPPDATA%'),@($env:USERPROFILE,'%USERPROFILE%'))) {
                $content = $content -ireplace [regex]::Escape($pair[0]), $pair[1]
                $content = $content -ireplace [regex]::Escape($pair[0].Replace(([string][char]92), ([string][char]92 + [char]92))), $pair[1]
            }
            [IO.File]::WriteAllText((Join-Path $run $name), $content)
            if ($code) { Write-Host $content }
        }
        . (Join-Path $steps '05-Cleanup.ps1')
        if (!$code) {
            $code = 60
            . (Join-Path $steps '04-Evidence.ps1')
            $code = 0
        }
    } catch {
        if (!$code) { $code = 50 }
        Write-Host $_.Exception.Message
    } finally {
        if ($held) { $mutex.ReleaseMutex() }
        $mutex.Dispose()
    }
}
Write-Host "verify fast exit=$code"
exit $code
