$edge = @(${env:ProgramFiles(x86)},$env:ProgramFiles | ForEach-Object { Join-Path $_ 'Microsoft\Edge\Application\msedge.exe' } |
    Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1)
if (!$edge.Count) { throw 'Microsoft Edge is missing' }
$profile = Join-Path $work 'edge'
$free = [IO.DriveInfo]::new([IO.Path]::GetPathRoot($work)).AvailableFreeSpace
if ($free -lt 15GB) { throw 'Insufficient temporary-drive space' }
$edgeLog = Join-Path $work 'edge-seed'
& (Join-Path $shared 'Invoke-WatchdogProcess.ps1') -FilePath $edge[0] -ArgumentList @('--headless=new','--disable-background-networking','--no-first-run','--dump-dom',"--user-data-dir=$profile",'about:blank') -WorkingDirectory $work -LogDirectory $edgeLog -RunToken "$token-edge" -StepName edge-seed -StepTimeoutSec 25 -StallTimeoutSec 20 -DetectModalDialogs $false
if ($LASTEXITCODE) { throw "Edge profile initialization failed ($LASTEXITCODE)" }
$env:HOME_M365_SP_SANDBOX_URL = $null
& (Join-Path $shared 'Test-HomeM365VerifyEnv.ps1') -SkipLiveNetwork -MutexName "Local\ReportBinderVerifyDoctor_$token" -EdgeProfileDir $profile
if ($LASTEXITCODE -ne 0) { throw 'Disk or environment doctor blocked verification' }
$office = @(Get-Process EXCEL,WINWORD,POWERPNT -ErrorAction SilentlyContinue)
if ($office.Count) { throw 'Close Office before running the isolated COM verification' }
foreach ($program in 'Excel.Application','Word.Application','PowerPoint.Application') {
    if (!$([Type]::GetTypeFromProgID($program))) { throw "Office COM registration missing: $program" }
}
& python -c 'import openpyxl, docx, pptx, pypdf, websocket'
if ($LASTEXITCODE -ne 0) { throw 'Python verification modules are missing' }
$drive = [IO.DriveInfo]::new([IO.Path]::GetPathRoot($work))
$doctor = @{ status='ok'; free_disk_gb=[Math]::Round($drive.AvailableFreeSpace / 1GB, 2); home_m365_kmsi=$false }
