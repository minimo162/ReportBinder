function Import-RbEngine([string]$Name) {
    $win = $Name -eq 'WinPdfEngine'
    $typeName = if ($win) { 'WinPdfEngine' } else { 'ReportBinderDiffEngine' }
    if ($typeName -as [type]) { return }
    $source = Join-Path $PSScriptRoot "$Name.cs"
    $key = "$Name-$([Environment]::Version)-$((Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash)"
    $root = $env:RB_PDF_ASSEMBLY_CACHE
    if (!$root) {
        try {
            $root = Join-Path $env:LOCALAPPDATA 'ReportBinder\assembly-cache'
            [void][IO.Directory]::CreateDirectory($root)
        } catch { $root = Join-Path ([IO.Path]::GetTempPath()) 'ReportBinder\assembly-cache' }
    }
    $appPrefix = [IO.Path]::GetFullPath((Split-Path -Parent $PSScriptRoot)).TrimEnd('\') + '\'
    if (([IO.Path]::GetFullPath($root).TrimEnd('\') + '\').StartsWith($appPrefix,[StringComparison]::OrdinalIgnoreCase)) {
        throw 'Assembly cache must be outside app.'
    }
    [void][IO.Directory]::CreateDirectory($root)
    $dll = Join-Path $root "$key.dll"
    if (![IO.File]::Exists($dll)) {
        $provider = New-Object Microsoft.CSharp.CSharpCodeProvider
        $opt = New-Object CodeDom.Compiler.CompilerParameters
        $opt.OutputAssembly = Join-Path $root "$([guid]::NewGuid()).dll"
        $opt.CompilerOptions = '/optimize+'
        $opt.ReferencedAssemblies.AddRange([string[]]@('System.dll','System.Core.dll','System.Drawing.dll'))
        if ($win) {
            [void]$opt.ReferencedAssemblies.Add('System.Web.Extensions.dll')
            foreach ($part in 'Foundation','Data','Storage','Graphics','UI') {
                [void]$opt.ReferencedAssemblies.Add("$env:windir\System32\WinMetadata\Windows.$part.winmd")
            }
            foreach ($part in 'System.Runtime','System.Runtime.WindowsRuntime','System.Runtime.InteropServices.WindowsRuntime') {
                $ref = Get-ChildItem -LiteralPath "$env:windir\Microsoft.NET\assembly\GAC_MSIL\$part" -Filter "$part.dll" -Recurse -File | Select-Object -First 1
                [void]$opt.ReferencedAssemblies.Add($ref.FullName)
            }
        }
        try {
            $compiled = $provider.CompileAssemblyFromFile($opt,$source)
            if ($compiled.Errors.HasErrors) { throw ($compiled.Errors -join [Environment]::NewLine) }
            try { [IO.File]::Move($opt.OutputAssembly,$dll) }
            catch { if (![IO.File]::Exists($dll)) { throw } }
        } finally { $provider.Dispose() }
    }
    [void][Reflection.Assembly]::LoadFrom($dll)
}

function Test-WinPdfEngine([string]$Path = '') {
    if ($env:RB_DISABLE_WINPDF -eq '1' -or ($Path -and $Path -eq $env:RB_WINPDF_FAIL_PATH)) { return $false }
    try { Import-RbEngine WinPdfEngine; return [WinPdfEngine]::Available() }
    catch { Write-Verbose $_.Exception.Message; return $false }
}

function Get-PdfRasterKey([string]$Renderer,[int]$Dpi) {
    $scale = if ($Renderer -eq 'winrt-pdf') { [WinPdfEngine]::Scale() } else { 100 }
    return "v4-$Renderer-$Dpi-$scale"
}