# Verified Windows x64 runtime and viewer
param([switch]$PdfJsAssetsOnly, [switch]$Force)
$PdfJsVersion = "5.7.284"
$ErrorActionPreference = "Stop"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$ToolRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$AppRoot = [IO.Path]::GetFullPath((Join-Path $ToolRoot ".."))
$PdfJsDir = Join-Path $AppRoot "web\pdfjs"

$DownloadDir = Join-Path ([IO.Path]::GetTempPath()) ("rb-install-" + [guid]::NewGuid())
New-Item -ItemType Directory -Force -Path $PdfJsDir, $DownloadDir | Out-Null

function Save-Url {
  param(
    [string[]]$Urls,
    [string]$Destination
  )

  $lastError = $null
  $parent = Split-Path -Parent $Destination
  if ($parent) { New-Item -ItemType Directory -Force -Path $parent | Out-Null }

  foreach ($url in $Urls) {
    $temp = "$Destination.download-$([Guid]::NewGuid().ToString('N'))"
    try {
      Write-Host "Downloading: $url"
      Invoke-WebRequest -Uri $url -OutFile $temp -UseBasicParsing -TimeoutSec 180
      $item = Get-Item -LiteralPath $temp -ErrorAction Stop
      if ($item.Length -le 0) {
        throw "Downloaded file is empty: $temp"
      }
      Move-Item -LiteralPath $temp -Destination $Destination -Force
      return
    } catch {
      $lastError = $_
      Write-Warning "Failed: $url"
      Write-Warning $_.Exception.Message
      Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue
    }
  }

  throw "Download failed: $Destination`n$lastError"
}

function Get-Json {
  param([string]$Url)
  Write-Host "Reading metadata: $Url"
  return Invoke-RestMethod -Uri $Url -Method Get -TimeoutSec 180
}

function Verify-ExpectedHash {
  param(
    [string]$File,
    [ValidateSet("SHA256", "SHA512")]
    [string]$Algorithm,
    [string]$Expected
  )

  $expectedValue = ([string]$Expected).Trim().ToLowerInvariant()
  $requiredLength = if ($Algorithm -eq "SHA256") { 64 } else { 128 }
  if ($expectedValue -notmatch ("^[a-f0-9]{" + $requiredLength + "}$")) {
    throw "Invalid $Algorithm value: $Expected"
  }

  $actual = (Get-FileHash -LiteralPath $File -Algorithm $Algorithm).Hash.ToLowerInvariant()
  if ($actual -ne $expectedValue) {
    throw "$Algorithm mismatch for $File`nexpected: $expectedValue`nactual:   $actual"
  }
  Write-Host "$Algorithm OK: $File"
}

function Verify-SriSha512 {
  param(
    [string]$File,
    [string]$Integrity
  )

  $prefix = "sha512-"
  $value = ([string]$Integrity).Trim()
  if (-not $value.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) {
    throw "npm package integrity is not SHA-512: $Integrity"
  }

  $expected = $value.Substring($prefix.Length)
  $sha = [Security.Cryptography.SHA512]::Create()
  try {
    $bytes = [IO.File]::ReadAllBytes($File)
    $actual = [Convert]::ToBase64String($sha.ComputeHash($bytes))
  } finally {
    $sha.Dispose()
  }

  if ($actual -ne $expected) {
    throw "npm SHA-512 integrity mismatch for $File"
  }
  Write-Host "npm SHA-512 integrity OK: $File"
}

function Invoke-Native {
  param(
    [string]$FilePath,
    [string[]]$Arguments
  )

  $previous = $ErrorActionPreference
  $ErrorActionPreference = "Continue"
  try {
    $output = @(& $FilePath @Arguments 2>&1 | ForEach-Object { [string]$_ })
    $exitCode = $LASTEXITCODE
  } finally {
    $ErrorActionPreference = $previous
  }

  if ($exitCode -ne 0) {
    throw "Native command failed ($exitCode): $FilePath $($Arguments -join ' ')`n$($output -join "`n")"
  }
  return ($output -join "`n")
}

function Install-PdfJs {
  $metadataUrl = "https://registry.npmjs.org/pdfjs-dist/$PdfJsVersion"
  $metadata = Get-Json -Url $metadataUrl
  $tarballUrl = [string]$metadata.dist.tarball
  $integrity = [string]$metadata.dist.integrity

  if ([string]::IsNullOrWhiteSpace($tarballUrl) -or [string]::IsNullOrWhiteSpace($integrity)) {
    throw "npm metadata did not contain dist.tarball and dist.integrity for pdfjs-dist $PdfJsVersion"
  }

  $packageFile = Join-Path $DownloadDir "pdfjs-dist-$PdfJsVersion.tgz"
  Save-Url -Urls @($tarballUrl) -Destination $packageFile
  Verify-SriSha512 -File $packageFile -Integrity $integrity

  $tar = Get-Command tar.exe -ErrorAction SilentlyContinue
  if (-not $tar) { $tar = Get-Command tar -ErrorAction SilentlyContinue }
  if (-not $tar) {
    throw "tar.exe was not found. Windows 10/11 includes tar.exe; install it or place PDF.js manually."
  }

  $extractTmp = Join-Path $DownloadDir ("pdfjs-extract-" + [Guid]::NewGuid().ToString("N"))
  New-Item -ItemType Directory -Force -Path $extractTmp | Out-Null
  try {
    [void](Invoke-Native -FilePath $tar.Source -Arguments @("-xzf", $packageFile, "-C", $extractTmp))
    $packageRoot = Join-Path $extractTmp "package"
    $files = @(
      @{ Source = (Join-Path $packageRoot "build\pdf.min.mjs"); Destination = (Join-Path $PdfJsDir "pdf.min.mjs"); MinimumBytes = 100000 },
      @{ Source = (Join-Path $packageRoot "build\pdf.worker.min.mjs"); Destination = (Join-Path $PdfJsDir "pdf.worker.min.mjs"); MinimumBytes = 500000 },
      @{ Source = (Join-Path $packageRoot "LICENSE"); Destination = (Join-Path $PdfJsDir "LICENSE"); MinimumBytes = 1000 }
    )

    foreach ($entry in $files) {
      if (-not (Test-Path -LiteralPath $entry.Source)) {
        throw "Required PDF.js file was not found in the verified npm package: $($entry.Source)"
      }
      $item = Get-Item -LiteralPath $entry.Source
      if ($item.Length -lt [int64]$entry.MinimumBytes) {
        throw "PDF.js file is unexpectedly small: $($entry.Source) ($($item.Length) bytes)"
      }
      if ($PdfJsAssetsOnly) {
        if ($entry.Source -like '*.mjs' -and
            (Get-FileHash -LiteralPath $entry.Source).Hash -ne (Get-FileHash -LiteralPath $entry.Destination).Hash) {
          throw "Installed PDF.js does not match the requested package. Run the full installer."
        }
      } else {
        Copy-Item -LiteralPath $entry.Source -Destination $entry.Destination -Force
      }
    }

    foreach ($name in @('cmaps', 'standard_fonts')) {
      $source = Join-Path $packageRoot $name
      $target = Join-Path $PdfJsDir $name
      if (-not (Test-Path -LiteralPath $source -PathType Container)) {
        throw "Required PDF.js directory missing: $source"
      }
      # Preserve any previous tree outside the runtime instead of merging stale files.
      if (Test-Path -LiteralPath $target) {
        $backup = Join-Path $DownloadDir ("previous-$name-" + [Guid]::NewGuid().ToString("N"))
        Move-Item -LiteralPath $target -Destination $backup
      }
      Move-Item -LiteralPath $source -Destination $target
    }
  } finally {
    Remove-Item -LiteralPath $extractTmp -Recurse -Force -ErrorAction SilentlyContinue
  }

  if ($PdfJsAssetsOnly) { return }
  Set-Content -LiteralPath (Join-Path $PdfJsDir "PDFJS_VERSION.txt") `
    -Value "Mozilla PDF.js / pdfjs-dist $PdfJsVersion`nSource: verified npm package tarball`nFiles: pdf.min.mjs, pdf.worker.min.mjs" -Encoding UTF8
}

if (!$PdfJsAssetsOnly) {
  $archive = Join-Path $DownloadDir 'python.zip'
  Save-Url -Urls @('https://www.python.org/ftp/python/3.13.14/python-3.13.14-embed-amd64.zip') -Destination $archive
  Verify-ExpectedHash $archive SHA256 '90B4E5B9898B72D744650524BFF92377C367F44BD5FBD09E3148656C080AD907'
  Expand-Archive -LiteralPath $archive -DestinationPath (Join-Path $AppRoot 'lib\python') -Force
}
Install-PdfJs
& (Join-Path $ToolRoot 'verify-thirdparty.ps1') -RequirePdfJs
