$owned = Join-Path $work 'office'
if (Test-Path -LiteralPath $owned) {
    foreach ($claim in Get-ChildItem -LiteralPath $owned -File) {
        if ($claim.Name -notmatch '^(EXCEL|WINWORD|POWERPNT)-(\d+)\.txt$') { continue }
        $process = Get-Process -Id ([int]$Matches[2]) -ErrorAction SilentlyContinue
        if ($process -and $process.ProcessName -ieq $Matches[1] -and
                [string]$process.StartTime.ToUniversalTime().Ticks -eq [IO.File]::ReadAllText($claim.FullName)) {
            Stop-Process -InputObject $process -Force
            if (!$process.WaitForExit(5000)) { throw 'Owned Office process could not be reaped' }
            Write-Host "Reaped process from verified COM ownership: $($process.ProcessName)"
            if ($code -eq 0) { $code = 50 }
        }
    }
}
$office = @(Get-Process EXCEL,WINWORD,POWERPNT -ErrorAction SilentlyContinue)
if ($doctor -and $office.Count) {
    Write-Host 'Office is still running after the test. Ownership of these processes could not be established.'
    if ($code -eq 0) { $code = 50 }
}
# The watchdog owns the child tree. Remove only the exact temporary directory created for this run.
$expected = Join-Path ([IO.Path]::GetTempPath()) $token
if ($token -notmatch '^verify-run-[0-9a-f]{32}$' -or $work -cne $expected) { throw 'Unexpected cleanup directory' }
for ($attempt = 1; $attempt -le 4 -and (Test-Path -LiteralPath $work); $attempt++) {
    # Windows PowerShell 5.1 cannot reliably remove the long input-history paths.
    & python -c 'import shutil, sys; shutil.rmtree(sys.argv[1])' ('\\?\' + $work) 2>$null
    if ($LASTEXITCODE -eq 0) { break }
    if ($attempt -eq 4 -and (Test-Path -LiteralPath $work)) { throw 'Could not remove isolated verification files' }
    Start-Sleep -Milliseconds 600
}