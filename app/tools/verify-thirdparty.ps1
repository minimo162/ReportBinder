param([switch]$RequirePdfJs)
$ErrorActionPreference = 'Stop'
$AppRoot = Split-Path -Parent $PSScriptRoot
$PdfJsDir = Join-Path $AppRoot 'web\pdfjs'
$runtime = Join-Path $AppRoot 'lib\python'
$env:PYTHONDONTWRITEBYTECODE = '1'
function Assert-File {
  param(
    [string]$Path,
    [int64]$MinimumBytes = 1
  )
  if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
    throw "Required file is missing: $Path"
  }
  $item = Get-Item -LiteralPath $Path
  if ($item.Length -lt $MinimumBytes) {
    throw "Required file is unexpectedly small: $Path ($($item.Length) bytes; minimum $MinimumBytes)"
  }
  return $item
}

# File hashes of the pinned, unmodified amd64 embeddable archive.
$expected = @{
  '_asyncio.pyd' = '2d13fa4b5ef94464bb94e2ec613eceb5bbad70c8e7e05f0e8ef25f6078397cdc'
  '_bz2.pyd' = '76a33e2baa3880aa46290cc7d5810b3155c5e2f5a1cc7d3f7b751f6434144ada'
  '_ctypes.pyd' = '75687620596877b0dde462e74ae12140d695b3c78df3c6c099d55717768dde42'
  '_decimal.pyd' = '906964c01d04b360c316a2bb86d03d9ca9864e039baa01fa866815e6dce4a9b1'
  '_elementtree.pyd' = '98474a51706eaff41ec303e0ae3b91605fbf9112daad837007793e53f482f1c9'
  '_hashlib.pyd' = '5eb4a2aa9e28b49cb2a4f6ecee21f3c2b629b43a0709bad1d7e6204bac74eac2'
  '_lzma.pyd' = 'f221ed5f1c2789aa357f3c2dc4cd22af134b4b91acb3fb78f9fa5f7f9a7b62e4'
  '_multiprocessing.pyd' = 'c04d2822d62f675df86d748ee552918e6ef2de5659ad2ce91dda5e10ecf35fc7'
  '_overlapped.pyd' = '579438a55311bf39b32145b8dec7846bd6830dfa461345236a37cc0c833a4a51'
  '_queue.pyd' = '6d77d15d668cb5ddff53cff1479dffc97db5858451d4b98f6e60a23cfb529e01'
  '_socket.pyd' = 'ba944001aa6b53350f8c64e93643742abf1a08dd07c7dbbc13996e7d4d8a9efa'
  '_sqlite3.pyd' = 'ff76e7c20008fa59e8cd9c6bb8ec47f689a2cc2dc0c9b8ad9e19572b37b9d7db'
  '_ssl.pyd' = '1cf939510359f5aa3c5f51a0ad994d9b819f5603dd100872cd30a1e25cd83f05'
  '_uuid.pyd' = 'e196b2a878b8a57976e9ab5d7610e35a85e2fe3043fd3952934a54b415bd2854'
  '_wmi.pyd' = 'ca38a50c27413a5acfd14b30b0433fcf80a64ad0020e41aceeb3666f8439aba4'
  '_zoneinfo.pyd' = 'ce3d9885aa50aed7e21a5ef90393d2bcad0f155999419fe9397a190180e39a0f'
  'libcrypto-3.dll' = '09499e186cf0e434ffa17ad153aa9a66d6048c54a2c03b823e2a06c49d9affe4'
  'libffi-8.dll' = 'eff52743773eb550fcc6ce3efc37c85724502233b6b002a35496d828bd7b280a'
  'libssl-3.dll' = '28c395290279fa4f4f54a57b85cd66d853895f925fefb8f6fdebc0d8b1cdd07c'
  'LICENSE.txt' = '62bec384df47b0328307db41455ff6ea2559e5546b394ac69148561b21703120'
  'pyexpat.pyd' = '1037b8bfb0cd313119b09b4ee76ff85dffa49ba9a334f36013b8b871ad29d0e8'
  'python.cat' = '35f8624335b905870dabb441253bca9cc0a1f2d3b944ec8d12fb59d8ff1ba47f'
  'python.exe' = 'ef8f51028ac5329641985112f8efb1c2d4c47c86b8011ddf7e6fae21e2b4e5a1'
  'python3.dll' = '16f109e8411bc08341497c87704b7cf0d22a2678f1e3a7dca416ea7bff995469'
  'python313._pth' = '35ddf94682ff9aa713a8d63557242ad00f3f28fdd39337f02c3bda4c0f791577'
  'python313.dll' = '3a7a6170ea840bf2a2a76d05b687b946fcdc8d0cfedfe159012b38f1e8959a7c'
  'python313.zip' = '080084107afc68721db190b71c2c344a348509687083629b5728f587ef3f8939'
  'pythonw.exe' = '95225ed035643523e8c586c11981e276541dce4949eb35cf8cf5741c824249d4'
  'select.pyd' = 'a208997eb871b5c7785eb9bcc6a22ba8c43262255b59a3394fbe9912f38b4692'
  'sqlite3.dll' = '4b37aa9be1f66e27096da257d46fa680b74e47179f5d2137af82aeca9466d2ef'
  'unicodedata.pyd' = '7f8d28574732959cdb1188127fe3494c3618b602eede69c0a71846f0b5cc8a15'
  'vcruntime140.dll' = '052ad6a20d375957e82aa6a3c441ea548d89be0981516ca7eb306e063d5027f4'
  'vcruntime140_1.dll' = '6a99bc0128e0c7d6cbbf615fcc26909565e17d4ca3451b97f8987f9c6acbc6c8'
  'winsound.pyd' = 'fa7d312f38852a3b7ba02e628e0d196a4cfd7b1743f48f8643cfb578294649c4'
}
$files = @(Get-ChildItem -LiteralPath $runtime -Force)
if ($files.Count -ne $expected.Count) { throw 'Unexpected runtime file count' }
foreach ($file in $files) {
  if ($file.PSIsContainer -or !$expected.ContainsKey($file.Name) -or
      (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash -ne $expected[$file.Name]) {
    throw "Unexpected Python runtime entry: $($file.Name)"
  }
}
if (Select-String -LiteralPath (Join-Path $runtime 'python313._pth') -Pattern '^\s*import site') { throw 'site must be disabled' }
[void](Assert-File (Join-Path $AppRoot 'tools\pdf_engine.py'))
& (Join-Path $runtime 'python.exe') -B -c 'import sys,zlib,json;assert sys.flags.isolated and sys.flags.no_site and sys.dont_write_bytecode;print(sys.version)'
if ($LASTEXITCODE -ne 0) { throw 'Embedded Python failed' }
& {
  $pdfJsMain = Join-Path $PdfJsDir "pdf.min.mjs"
  $pdfJsWorker = Join-Path $PdfJsDir "pdf.worker.min.mjs"
  $pdfJsLicense = Join-Path $PdfJsDir "LICENSE"
  $pdfJsVersion = Join-Path $PdfJsDir "PDFJS_VERSION.txt"

  [void](Assert-File -Path $pdfJsMain -MinimumBytes 100000)
  [void](Assert-File -Path $pdfJsWorker -MinimumBytes 500000)
  [void](Assert-File -Path $pdfJsLicense -MinimumBytes 1000)
  [void](Assert-File -Path $pdfJsVersion -MinimumBytes 20)
  $maps = Get-ChildItem -LiteralPath (Join-Path $PdfJsDir 'cmaps') -File -Filter '*.bcmap' |
    Where-Object { $_.Length -gt 0 } | Measure-Object -Property Length -Sum
  if ($maps.Count -lt 100 -or $maps.Sum -lt 500000) { # ps51-count-ok
    throw "PDF.js CMaps incomplete: $($maps.Count) files, $($maps.Sum) bytes."
  }
  $fonts = @(Get-ChildItem -LiteralPath (Join-Path $PdfJsDir 'standard_fonts') -File |
    Where-Object { $_.Extension -in '.pfb', '.ttf' -and $_.Length -gt 0 })
  if (!$fonts.Count) { throw "PDF.js standard fonts are missing." }
  Write-Host "PDF.js CMaps: $($maps.Count) ($($maps.Sum) bytes), standard fonts: $($fonts.Count)"

  $pdfJsVersionText = Get-Content -LiteralPath $pdfJsVersion -Raw
  if ($pdfJsVersionText -notmatch "pdfjs-dist 5\.7\.284") {
    throw "PDF.js version metadata must identify 5.7.284: $pdfJsVersion"
  }
  if ($pdfJsVersionText -notmatch "verified npm package tarball") {
    throw "PDF.js version metadata does not record npm integrity verification: $pdfJsVersion"
  }
}

Write-Host 'Third-party dependency verification OK.'
