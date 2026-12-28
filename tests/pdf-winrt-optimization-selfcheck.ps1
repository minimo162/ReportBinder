param([string]$Root = (Split-Path -Parent $PSScriptRoot), [string]$Work = '', [string]$Baseline = '', [string]$Task = 'Check', [string]$Sample = 'one')
$ErrorActionPreference = 'Stop'
$OutputEncoding = [Text.UTF8Encoding]::new($false)
if (!$Work) { $Work = Join-Path $env:TEMP ("rb-" + [guid]::NewGuid().ToString('N').Substring(0,12)) }
[void][IO.Directory]::CreateDirectory($Work)
$env:REPORTBINDER_LOCAL_CONFIG_ROOT = Join-Path $Work 'config'
$env:RB_PDF_ASSEMBLY_CACHE = Join-Path $Work 'dll'
$env:PYTHONDONTWRITEBYTECODE = '1'
if (!$Baseline) { $Baseline = Join-Path $env:TEMP 'rb-pdf-baseline' }
$testApp = Join-Path $Root 'app'
$serverText = Get-Content -LiteralPath (Join-Path $testApp 'server.ps1') -Raw -Encoding UTF8
$boundary = $serverText.LastIndexOf('if (-not [string]::IsNullOrWhiteSpace($AutoSchedulerPath)) {',[StringComparison]::Ordinal)
if ($boundary -lt 0) { throw 'Missing startup boundary' }
. ([scriptblock]::Create($serverText.Substring(0,$boundary).Replace('$Script:AppRoot = Split-Path -Parent $MyInvocation.MyCommand.Path','$Script:AppRoot = $testApp')))
function Assert-RbPdf($Condition,$Label) { if (!$Condition) { throw "Failed: $Label" } }
function Invoke-TestBatch($Left,$Right,$Out,$Cache='') {
    $requestPath = "$Out.json"
    Write-JsonFile $requestPath @{items=@(@{id='p'; kind='modified'; beforePdf=$Left; afterPdf=$Right; beforeRasterDirectory=$Cache; outputDirectory=$Out})}
    $data = & (Join-Path $testApp 'tools\diff-image-batch.ps1') -RequestPath $requestPath | ConvertFrom-Json
    Assert-RbPdf $data.items[0].ok $data.items[0].message
    return $data.items[0]
}
function Invoke-TestPages($Left,$Right,$Out) {
    return (& (Join-Path $testApp 'tools\diff-image-pages.ps1') -BeforePdf $Left -AfterPdf $Right -OutputDirectory $Out | ConvertFrom-Json)
}
function Invoke-TestAnalysis($File,$Out) {
    $result = Invoke-PdfPageAnalyzer @(@{sheetName='Page 1';pdf=$File;rasterDirectory=$Out})
    Assert-RbPdf ($result.ok -and $result.result.sheets[0].status -eq 'ok') ($result | ConvertTo-Json -Depth 6)
    return $result.result.sheets[0]
}
Write-Host "Evidence $Work"
if ($Task -eq 'Check') {
    Assert-RbPdf (!$env:RB_DISABLE_WINPDF -and !$env:RB_WINPDF_FAIL_PATH) 'remove test overrides'
    @'
import sys, io, struct, zlib, random, re
from pathlib import Path
from reportlab.pdfgen import canvas
from reportlab.lib.colors import red
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.lib.utils import ImageReader
from PIL import Image,ImageDraw
from pypdf import PdfReader,PdfWriter
from pypdf.generic import NameObject as N, NumberObject as I,DictionaryObject as D
w=Path(sys.argv[1])
pdfmetrics.registerFont(TTFont("JP","C:/Windows/Fonts/msgothic.ttc"))
pdfmetrics.registerFont(UnicodeCIDFont("HeiseiKakuGo-W5"))
pattern=Image.new("L",(128,128),255)
draw=ImageDraw.Draw(pattern)
draw.rectangle((8,8,55,55),fill=0)
draw.rectangle((72,72,119,119),fill=0)
for name,count in [('one',1),('money',1),('punct',1),('missing',1),('two',2),('many',50),('cid',1),('rotate',1),('crop',1)]:
    c=canvas.Canvas(str(w/(name+'.pdf')),pagesize=(360,360))
    for i in range(count):
        c.setFont('HeiseiKakuGo-W5' if name=='cid' else 'JP',18)
        c.drawString(30,310,'売上報告書'+('、' if name=='punct' else '。'))
        c.grid([30,130,230],[245,280])
        c.drawString(42,255,'金額')
        if name!='missing': c.drawString(145,255,'1,800' if name=='money' else '1,000')
        c.rect(30,170,68,40,fill=1)
        c.drawImage(ImageReader(pattern),150,145,96,96)
        c.linkURL('https://example.invalid',(30,45,130,90),thickness=4,color=red)
        if name=='many':
            img=Image.frombytes('RGB',(256,256),random.Random(i).randbytes(196608))
            c.drawImage(ImageReader(img),250,20,95,95)
        c.showPage()
    c.save()
    if name in ('rotate','crop'):
        pdf=PdfWriter(clone_from=w/(name+'.pdf'))
        if name=='rotate': pdf.pages[0].rotate(90)
        else: pdf.pages[0].cropbox.lower_left=(18,18)
        pdf.write(w/(name+'.pdf'))
for fmt in ['FlateDecode','DCTDecode','JPXDecode','CCITTFaxDecode','JBIG2Decode']:
    pdf=PdfWriter(clone_from=w/'one.pdf')
    obj=next(iter(pdf.pages[0]['/Resources']['/XObject'].values())).get_object()
    b=io.BytesIO()
    if fmt=='FlateDecode': raw=zlib.compress(pattern.tobytes())
    elif fmt=='CCITTFaxDecode' or fmt=='JBIG2Decode':
        pattern.convert('1').save(b,format='TIFF',compression='group4')
        tif=Image.open(b)
        off=tif.tag_v2[273][0]
        raw=b.getvalue()[off:off+tif.tag_v2[279][0]]
        obj[N('/BitsPerComponent')]=I(1)
        if fmt=='CCITTFaxDecode':
            obj[N('/DecodeParms')]=D({N('/K'):I(-1),N('/Columns'):I(128),N('/Rows'):I(128)})
        else:
            def segment(num,typ,data):
                return struct.pack('>IBBBI',num,typ,0,1,len(data))+data
            info=struct.pack('>IIIIBH',128,128,0,0,4,0)
            region=struct.pack('>IIIIBB',128,128,0,0,0,1)+raw
            raw=segment(1,48,info)+segment(2,38,region)+segment(3,49,b'')
    else:
        pattern.save(b,format='JPEG' if fmt=='DCTDecode' else 'JPEG2000')
        raw=b.getvalue()
    obj._data=raw
    obj[N('/Filter')]=N('/'+fmt)
    path=w/(fmt+'.pdf')
    pdf.write(path)
    assert next(iter(PdfReader(path).pages[0]['/Resources']['/XObject'].values())).get_object()['/Filter']=='/'+fmt
    print('Filter',fmt)
for name in ['one','two']:
    for mode in ['owner','password','aes']:
        pdf=PdfWriter(clone_from=w/(name+'.pdf'))
        pdf.encrypt('test' if mode=='password' else '', 'owner', algorithm='AES-128' if mode=='aes' else 'RC4-128')
        pdf.write(w/(mode+name+'.pdf'))
    src=(w/(name+'.pdf')).read_bytes()
    broken=re.sub(rb'startxref\s+\d+',b'startxref\n3',src)
    assert src!=broken
    (w/('xref'+name+'.pdf')).write_bytes(broken)
(w/'bad.pdf').write_bytes(b'%PDF-1.7\ninvalid')
one=(w/'one.pdf').read_bytes()
(w/'trailing.pdf').write_bytes(one+b'\n% gateway check after startxref and %%EOF\n')
(w/'badxref.pdf').write_bytes(one.replace(b'\nxref\n',b'\noops\n')+b'% extra\n')
(w/'badroot.pdf').write_bytes(re.sub(rb'/Root \d+ 0 R',b'/Root 99999 0 R',one))
(w/'badpage.pdf').write_bytes(re.sub(rb'(/Kids\s*\[\s*)(\d+)',lambda m:m[1]+b'0'*len(m[2]),one))
from pypdf.generic import IndirectObject,ArrayObject
pdf=PdfWriter(clone_from=w/'one.pdf')
resources=pdf.pages[0]['/Resources']
resources['/XObject'][N('/Unused')]=IndirectObject(99999,0,pdf)
resources[N('/Extra')]=ArrayObject([IndirectObject(0,0,pdf)])
pdf.write(w/'undefined.pdf')

# Hybrid xref, compressed pages and inherited properties.
b=bytearray(b'%PDF-1.7\n')
offsets={}
def put(n,body):
    offsets[n]=len(b)
    b.extend(b'%d 0 obj\n'%n+body+b'\nendobj\n')
def stream(attrs,raw):
    return b'<< '+attrs+b' /Length %d >>\nstream\n'%len(raw)+raw+b'\nendstream'
put(1,b'<< /Type /Catalog /Pages 2 0 R >>')
put(2,b'<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 /Resources << >> /Rotate 90 /MediaBox [0 0 360 400] /CropBox [0 30 340 400] >>')
page=b'<< /Type /Page /Parent 2 0 R /Contents 5 0 R /Annots [<< /Type /Annot /Subtype /Link /Rect [0 0 20 20] /Dest [4 0 R /Fit] >>] >> '
header=b'3 0 4 %d '%len(page)
put(5,stream(b'',b'90 120 40 40 re f'))
put(6,stream(b'/Type /ObjStm /N 2 /First %d /Filter /FlateDecode'%len(header),zlib.compress(header+page*2)))
data=b'\x02\x02\0\0\0\x06\0\0\x02\0\0\0\0\0\0\x01'
put(7,stream(b'/Type /XRef /Size 8 /Root 1 0 R /W [1 4 2] /Index [3 2] /Filter /FlateDecode /DecodeParms << /Columns 7 /Predictor 12 >>',zlib.compress(data)))
start=len(b)
b.extend(b'xref\n0 3\n0000000000 65535 f \n')
for n in [1,2,5,6,7]:
    if n==5:b.extend(b'5 3\n')
    b.extend(b'%010d 00000 n \n'%offsets[n])
b.extend(b'trailer\n<< /Root 1 0 R /Size 8 /XRefStm %d >>\nstartxref\n%d\n%%%%EOF\n'%(offsets[7],start))
(w/'hybrid.pdf').write_bytes(b)
(w/'unsupported.pdf').write_bytes(b.replace(b'/FlateDecode',b'/BogusDecode',1))
base=(w/'two.pdf').read_bytes()
previous=int(re.search(rb'startxref\s+(\d+)',base)[1])
reader=PdfReader(w/'two.pdf')
(w/'prev.pdf').write_bytes(b'%PDF-1.4'+base[8:]+b'xref\n0 1\n0000000000 65535 f \ntrailer\n<< /Size %d /Root %d 0 R /Prev %d >>\nstartxref\n%d\n%%%%EOF\n'%(reader.trailer['/Size'],reader.trailer.raw_get('/Root').idnum,previous,len(base)))
'@ | python -B -X utf8 - $Work
    Assert-RbPdf ($LASTEXITCODE -eq 0) 'generate'
    Import-RbEngine WinPdfEngine
    Write-Host "Scale $([WinPdfEngine]::Scale())"
    $paths = [pscustomobject]@{submissionDir=$Work;dataDir="$Work\data";outputDir="$Work\output"}
    foreach ($dir in $paths.dataDir,$paths.outputDir) { [void][IO.Directory]::CreateDirectory($dir) }
    Save-AppConfig ([pscustomobject]@{schemaVersion=2;lastSubmissionDir=$Work;lastDataDir=$paths.dataDir;lastOutputDir=$paths.outputDir})
    Ensure-Package $paths -Languages @('ja')
    $before = (Get-Structure 'ja' | ConvertTo-Json -Depth 50 -Compress)
    foreach ($name in 'ownerone','ownertwo','aesone','aestwo','passwordone','passwordtwo','unsupported','bad','badroot','badpage','badxref','xrefone','xreftwo') {
        $code = if ($name -eq 'unsupported') { 'UNSUPPORTED_PDF' } elseif ($name -match 'bad|xref') { 'CORRUPT_PDF' } else { 'ENCRYPTED_PDF' }
        $pdf = Join-Path $Work "$name.pdf"
        $errorText = ''
        try { [void](Inspect-PdfSourceFile $pdf) } catch { $errorText = $_.Exception.Message }
        Assert-RbPdf ($errorText.Contains($code) -and $errorText.Contains('PDFとして印刷')) "$name inspect $errorText"
        $registration = Register-SourcesBatch 'ja' @("$name.pdf") 'pack_ecm' 'pdf'
        Assert-RbPdf ($registration.registeredCount -eq 0 -and $registration.errors[0].code -eq $code -and $registration.errors[0].error.Contains('PDFとして印刷')) ($registration | ConvertTo-Json -Depth 6)
        Assert-RbPdf ($before -eq (Get-Structure 'ja' | ConvertTo-Json -Depth 50 -Compress)) "$name saved state"
        Write-Host "PASS rejection $name $code"
    }
    $one = Join-Path $Work 'one.pdf'
    foreach ($name in 'one','undefined','trailing','money','punct','missing','cid','rotate','crop','hybrid','prev','FlateDecode','DCTDecode','CCITTFaxDecode','JPXDecode','JBIG2Decode') {
        $pdf = Join-Path $Work "$name.pdf"
        $meta = Inspect-PdfSourceFile $pdf
        $out = "$Work\$name-split"
        [void][IO.Directory]::CreateDirectory($out)
        [IO.File]::WriteAllText("$out\page-1.pdf",'stale')
        $split = Invoke-PdfSourceSplit $pdf $out
        Assert-RbPdf ($split.pageCount -eq $meta.pageCount) "$name count"
        if ($meta.pageCount -eq 1) { Assert-RbPdf ((Get-FileHash -LiteralPath $pdf).Hash -eq (Get-FileHash -LiteralPath "$out\page-1.pdf").Hash) "$name direct" }
        foreach ($part in $split.pages) { [WinPdfEngine]::Raster($part.pdf,$out,"p$($part.pageNumber)-",120) }
        $row = Invoke-TestAnalysis $pdf "$Work\$name-r"
        Assert-RbPdf ($row.pageHashes[0].Length -eq 64 -and $row.pagePerceptualHashes[0].Length -eq 256) "$name hashes"
        $left = if ($name -in 'money','punct') { $one } else { $pdf }
        $batch = Invoke-TestBatch $left $pdf "$Work\$name-b"
        $pages = Invoke-TestPages $left $pdf "$Work\$name-p"
        Write-Host "$name $($row.renderer) $($batch.renderer) $($pages.renderer) $($batch.pages[0].changedRatio) $($pages.pages[0].changedRatio)"
        Assert-RbPdf ($row.renderer -eq 'winrt-pdf' -and $batch.renderer -eq $row.renderer -and $pages.renderer -eq $row.renderer) $name
        if ($name -eq 'one') { $original = $row }
        if ($name -in 'money','punct') {
            Assert-RbPdf (!(Test-ComparisonSheetEquivalent $original $row) -and $batch.pages[0].changedRatio -gt 0 -and $pages.pages[0].changedRatio -gt 0) $name
        }
    }
    $profileKey = (Get-VisualHashProfile).rasterKey
    $shortDir = Join-Path $Work ('r-' + (Get-Sha256Text ($profileKey + '/Page 1')).Substring(7,16))
    [void](Invoke-TestAnalysis $one $shortDir)
    foreach ($case in 'hit','dpi','scale','missing') {
        $item = @{id='p';kind='modified';beforePdf=$one;afterPdf=$one;beforePageCount=1;afterPageCount=1
                  beforeRasterDirectory=$shortDir;afterRasterDirectory=$shortDir;outputDirectory="$Work\reuse-$case"}
        if ($case -eq 'hit') { $item.rasterKey = $profileKey }
        if ($case -eq 'dpi') { $item.rasterKey = Get-PdfRasterKey 'winrt-pdf' 96 }
        if ($case -eq 'scale') { $item.rasterKey = $profileKey -replace '-[0-9]+$', '-999' }
        $reuse = Invoke-DiffImageBatchGeneration @($item) 120
        $hits = if ($case -eq 'hit') { 2 } else { 0 }
        Assert-RbPdf ($reuse.items[0].ok -and $reuse.timings.cacheHitSides -eq $hits -and $reuse.timings.rasterizedSides -eq (2-$hits)) "short cache $case"
        Write-Host "PASS short cache $case hits=$hits rendered=$($reuse.timings.rasterizedSides)"
    }
    @'
from pathlib import Path
from pypdf import PdfReader
import sys,subprocess,json
w=Path(sys.argv[1])
app=Path(sys.argv[2])
engine=[app/'lib/python/python.exe','-B',app/'tools/pdf_engine.py']
from pypdf.generic import NullObject
for name in ['undefined','trailing']:
    src=w/f'{name}.pdf'
    part=w/f'{name}-rewritten.pdf'
    joined=w/f'{name}-joined.pdf'
    subprocess.run([*engine,'split','--source',src,'--output',part],check=True)
    manifest=w/'compose.json'
    manifest.write_text(json.dumps(dict(outputPdf=str(joined),pages=[dict(sourcePdf=str(p)) for p in (src,part)])))
    subprocess.run([*engine,'compose','--manifest',manifest],check=True)
    for path,count in [(part,1),(joined,2)]:
        pages=PdfReader(path,strict=True).pages
        assert len(pages)==count
        for page in pages:
            assert '1,000' in page.extract_text()
            if name=='undefined':
                resources=page['/Resources']
                assert isinstance(resources['/XObject']['/Unused'],NullObject)
                assert isinstance(resources['/Extra'][0],NullObject)
    print('PASS split and compose',name)
for name in ['hybrid','prev']:
    for n in (1,2):
        pdf=PdfReader(w/f'{name}-split/page-{n}.pdf',strict=True)
        assert len(pdf.pages)==1
        p=pdf.pages[0]
        if name=='hybrid':
            assert list(p.cropbox)==[0,30,340,400] and list(p.mediabox)==[0,0,360,400]
            assert p.rotation==90 and '/Resources' in p and '/Annots' not in p
            assert p['/Contents']._data==b'90 120 40 40 re f'
for fmt in ['FlateDecode','DCTDecode','JPXDecode','CCITTFaxDecode','JBIG2Decode','cid','crop','rotate']:
    src=w/(fmt+'.pdf')
    dest=w/(fmt+'-joined.pdf')
    manifest=w/'compose.json'
    manifest.write_text(json.dumps(dict(outputPdf=str(dest),pages=[dict(sourcePdf=str(src))]*2)))
    subprocess.run([*engine,'compose','--manifest',manifest],check=True)
    subprocess.run([*engine,'split','--source',dest,'--directory',w/(fmt+'-again')],check=True)
    orig=PdfReader(src).pages[0]
    def images(p):return [o.get_object()._data for o in p['/Resources']['/XObject'].values()]
    for path in (dest,w/(fmt+'-again/page-2.pdf')):
        page=PdfReader(path,strict=True).pages[0]
        assert images(orig)==images(page) and orig['/Contents']._data==page['/Contents'][1].get_object()._data
        assert (orig.rotation,orig.cropbox)==(page.rotation,page.cropbox)
        assert page['/Annots'][0].get_object()['/A']['/URI']=='https://example.invalid'
print('PASS independent stream and inheritance checks')
'@ | python -B -X utf8 - $Work $testApp
    Assert-RbPdf ($LASTEXITCODE -eq 0) 'independent checks'
}

if ($Task -eq 'Benchmark') {
    # Match bench.ps1: unique destinations on every trial, no previously saved rasters.
    $fx = Join-Path $Baseline 'fixtures'
    $old = (Get-Content -LiteralPath (Join-Path $Baseline 'baseline-a610ae9.json') -Raw -Encoding UTF8 | ConvertFrom-Json).results
    $metrics = [ordered]@{}
    function Measure-RbTrial($Name, $Limit, [scriptblock]$Action) {
        $values = foreach ($trial in 0..3) {
            $Script:PdfPageCountCache.Clear()
            $Script:VisualHashCache.Clear()
            $dest = Join-Path $Work ("$Name-$trial-" + [guid]::NewGuid().ToString('N').Substring(0,6))
            $timer = [Diagnostics.Stopwatch]::StartNew()
            $result = & $Action
            $timer.Stop()
            Assert-RbPdf ($result -and $result.ok) "$Name $($result.message)"
            [math]::Round($timer.Elapsed.TotalMilliseconds,1)
        }
        $median = @($values[1..3] | Sort-Object)[1]
        $metrics[$Name] = [ordered]@{baselineMs=$old.$Name.medianMs; firstMs=$values[0]; runsMs=$values[1..3]; medianMs=$median; limitMs=$Limit; pass=($median -le $Limit)}
        Write-Host "$Name $($metrics[$Name] | ConvertTo-Json -Compress)"
        Write-JsonFile (Join-Path $Work 'metrics.json') $metrics
    }
    if (Test-Path -LiteralPath $env:RB_PDF_ASSEMBLY_CACHE) { throw 'Use a new work directory for cold timings.' }
    $files = [ordered]@{'1p'='text-1p.pdf';'10p'='text-10p.pdf';image20p='image-20p.pdf'}
    $pages = @()
    foreach ($k in $files.Keys) {
        $src = Join-Path $fx $files[$k]
        $n = @{'1p'=1;'10p'=10;image20p=20}[$k]
        Measure-RbTrial "1.inspect.$k" (@{'1p'=340;'10p'=369.5;image20p=567}[$k]) {
            $o=Inspect-PdfSourceFile $src
            return @{ok=($o.pageCount -eq $n)}
        }
        [void](Get-PdfPageCount $src)
        $metrics["1.inspect.$k"].pageCountMemoMs = (Measure-Command { [void](Get-PdfPageCount $src) }).TotalMilliseconds
        Measure-RbTrial "2.split.$k" (@{'1p'=286;'10p'=744.9;image20p=1501.9}[$k]) {
            $script:parts=Invoke-PdfSourceSplit $src $dest
            return $script:parts
        }
        if ($n -gt 1) {
            $sheets = @($script:parts.pages | ForEach-Object { @{sheetName=$_.sheetName;pdf=$_.pdf} })
            Measure-RbTrial "4.analyze.$k" (@{'10p'=1448;image20p=7303}[$k]) {
                foreach ($sheet in $sheets) { $sheet.rasterDirectory = Join-Path $dest $sheet.sheetName }
                $timer.Restart()
                Invoke-PdfPageAnalyzer $sheets
            }
        }
        $pages += [ordered]@{sourcePdf=$src;sourcePageStart=1;sourcePageEnd=$n;numberingMode=$(if ($n -eq 1) {'none'} else {'visible'});punchShiftPt=(Convert-CmToPt 0.2);bookmarkTitle=@('表紙 一枚もの','本文／十ページ資料','画像付き二十ページ資料（補足）')[$pages.Count]}
    }
    foreach ($k in '10p','image20p') {
        $src = Join-Path $fx $files[$k]
        $other = if ($k -eq '10p') { $src } else { Join-Path $fx 'image-20p-modified.pdf' }
        Measure-RbTrial "4b.diffBatch.$k" (@{'10p'=2406;image20p=14003}[$k]) {
            $item = [ordered]@{id='i0000';beforePdf=$src;afterPdf=$other;beforeRasterDirectory='';afterRasterDirectory='';beforePageCount=0;afterPageCount=0;unchangedPageNumbers=@();outputDirectory=$dest;kind='modified'}
            $timer.Restart()
            $r = Invoke-DiffImageBatchGeneration @($item)
            $timer.Stop()
            Assert-RbPdf ($r.timings.cacheHitSides -eq 0 -and $r.timings.rasterizedSides -eq 2) "cold render $k"
            return $r.items[0]
        }
    }
    Measure-RbTrial '6.compose31' 2000 {
        $m=[ordered]@{schemaVersion=3;outputPdf="$dest.pdf";pageNumber=@{fontSize=8;bottomPt=18;format='hyphenated';countHidden=$true};pages=$pages}
        $timer.Restart()
        Write-JsonFile "$dest.json" $m
        $o=Invoke-PdfEngine @('compose','--manifest',"$dest.json") $Script:FinalComposeTimeoutSeconds
        $timer.Stop()
        return @{ok=($o.pageCount -eq 31)}
    }
    if (@($metrics.Values | Where-Object { !$_.pass }).Count) { throw 'Benchmark limit exceeded' }
}

if ($Task -eq 'Http') {
    $run = $Work
    $fx = Join-Path $Baseline 'fixtures'
    $sub = Join-Path $run 's'; $data=Join-Path $run 'data'; $outd=Join-Path $run 'output'; $cfg=Join-Path $run 'c'
    New-Item -ItemType Directory -Force $sub,$data,$outd,$cfg | Out-Null

    $env:REPORTBINDER_LOCAL_CONFIG_ROOT = $cfg
    Copy-Item (Join-Path $fx 'image-20p.pdf') (Join-Path $sub 'a.pdf')
    $token=[guid]::NewGuid().ToString('N')
    $utf8=New-Object Text.UTF8Encoding($false)
    [IO.File]::WriteAllText((Join-Path $cfg 'config.json'),(([ordered]@{schemaVersion=2;lastSubmissionDir=$sub;lastDataDir=$data;lastOutputDir=$outd})|ConvertTo-Json),$utf8)
    function Api($m,$path,$body=$null){ $p=@{Uri="http://127.0.0.1:$($script:port)$path";Method=$m;Headers=@{'X-ReportBinder-Token'=$token};TimeoutSec=600}; if($null -ne $body){$p.ContentType='application/json; charset=utf-8';$p.Body=[Text.Encoding]::UTF8.GetBytes(($body|ConvertTo-Json -Depth 20 -Compress))}; Invoke-RestMethod @p }
    function Start-Srv {
      $l=New-Object Net.Sockets.TcpListener([Net.IPAddress]::Loopback,0); $l.Start(); $script:port=$l.LocalEndpoint.Port; $l.Stop()
      $script:srv = Start-Process powershell.exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$testApp\server.ps1`" -Mode ja -Port $($script:port) -Token $token -NoOpen" -PassThru -WindowStyle Hidden -RedirectStandardError (Join-Path $run "srv-$($script:port).err")
      $d=(Get-Date).AddSeconds(60)
      while($true){ try{ [void](Api GET '/api/ping'); break }catch{ if($srv.HasExited -or (Get-Date) -gt $d){ throw "server not ready: $(Get-Content -LiteralPath (Join-Path $run "srv-$($script:port).err") -Raw)" }; Start-Sleep -Milliseconds 200 } }
    }
    function Stop-Srv { if($script:srv -and -not $srv.HasExited){ try{ [void](Api POST '/api/shutdown' @{reason='baseline'}) }catch{ Write-Host "shutdown: $($_.Exception.Message)" }; if(-not $srv.WaitForExit(15000)){ Stop-Process -Id $srv.Id -Force; Write-Host "force-stopped server $($srv.Id)" } else { Write-Host "server $($srv.Id) exited" } } }
    function Wait-Job2($id){ $d=(Get-Date).AddMinutes(8); while((Get-Date) -lt $d){ $j=Api POST '/api/jobs/status' @{jobId=$id}; if($j.status -in 'completed','completed-with-errors','failed','cancelled'){ return $j }; Start-Sleep -Milliseconds 500 }; throw 'job timeout' }
    function Get-Timed($path,$out){ $req=[Net.HttpWebRequest]::Create("http://127.0.0.1:$($script:port)$path"); $req.Headers['X-ReportBinder-Token']=$token; $req.Proxy=$null; $sw=[Diagnostics.Stopwatch]::StartNew(); $resp=$req.GetResponse(); $ms1=$sw.Elapsed.TotalMilliseconds; $fs=[IO.File]::Create($out); try{ Assert-RbPdf ([int]$resp.StatusCode -eq 200) '200'; $resp.GetResponseStream().CopyTo($fs) } finally { $fs.Dispose(); $resp.Close() }; $sw.Stop(); [pscustomobject]@{headersMs=$ms1; totalMs=$sw.Elapsed.TotalMilliseconds; bytes=(Get-Item -LiteralPath $out).Length; contentType=$resp.ContentType} }
    try {
      Start-Srv
      $runtime = (Api GET '/api/diagnostics').runtime
      Assert-RbPdf $runtime.pdfEngine.ready 'PDF diagnostics'
      Write-Host 'PDF runtime ready'
      [void](Api POST '/api/paths' @{submissionDir=$sub})
      $reg = Api POST '/api/workbooks/register-batch' @{category='ecm';relativePaths=@('a.pdf')}
      $wb = @($reg.state.structure.workbooks)[0].workbookId
      $j = Wait-Job2 (Api POST '/api/workbooks/render/start' @{category='ecm';workbookIds=@($wb)}).jobId
      "render1 $($j.status)"
      $first = Api GET '/api/state'
      Copy-Item (Join-Path $fx 'image-20p-modified.pdf') (Join-Path $sub 'a.pdf') -Force
      (Get-Item -LiteralPath (Join-Path $sub 'a.pdf')).LastWriteTime = Get-Date
      [void](Api POST '/api/v2/sources/scan-updates' @{})
      $j = Wait-Job2 (Api POST '/api/workbooks/render/start' @{category='ecm';workbookIds=@($wb)}).jobId
      "render2 $($j.status)"
      $detail=$null
      $d=(Get-Date).AddMinutes(3)
      do { try { $detail=(Api GET "/api/history/diff-detail?workbookId=$wb").detail } catch { "diff-detail: $($_.Exception.Message)" }; if($detail -and $detail.status -eq 'ready'){break}; Start-Sleep -Seconds 2 } while((Get-Date) -lt $d)
      "detail status=$($detail.status) msg=$($detail.message) sheets=$(@($detail.sheets).Count)"
      $sheet=@($detail.sheets | Where-Object kind -eq 'modified')[0]
      if(-not $sheet){ $sheet=@($detail.sheets)[0] }
      $prep=(Api POST '/api/history/diff/prepare' @{workbookId=$wb;fromSnapshotId='';toSnapshotId='';sheetKey=$sheet.sheetKey}).job
      if($prep.jobId){ $pj=Wait-Job2 $prep.jobId; "prepare $($pj.status)" }
      $detail=(Api GET "/api/history/diff-detail?workbookId=$wb").detail
      $sheet=@($detail.sheets | Where-Object sheetKey -eq $sheet.sheetKey)[0]
      "sheet=$($sheet.sheetName) kind=$($sheet.kind) pages=$(@($sheet.pages).Count) asset=$(@($sheet.pages)[0].beforeAsset)"
      $st = Api GET '/api/state'
      $page = @($st.structure.pages | Where-Object workbookId -eq $wb)[0]
      $splitRel = $page.contentPdf
      Stop-Srv
      # place the whole 20p PDF inside the workspace for direct delivery measurement
      $cmp=$detail.comparison
      $hit = Get-ChildItem $data,$cfg -Recurse -Filter '*.pdf' | Where-Object { $_.FullName.Replace('/','\') -like "*$($splitRel.Replace('/','\'))" } | Select-Object -First 1
      $wsRoot = $hit.FullName.Substring(0,$hit.FullName.Length-$splitRel.Length)
      $wholeRel='content-pdf\baseline-whole-20p.pdf'
      Copy-Item (Join-Path $fx 'image-20p.pdf') (Join-Path $wsRoot $wholeRel)
      $pageNo = 1
      $png="/api/history/diff-page?workbookId=$wb&currentSnapshotId=$($cmp.currentSnapshotId)&baselineSnapshotId=$($cmp.baselineSnapshotId)&sheetKey=$($sheet.sheetKey)&pageNumber=$pageNo&asset=before&scope=$($cmp.scope)"
      $m=[ordered]@{}
      foreach($i in 1..3){
        foreach($case in @(@('5.http.pdf.whole20p',"/api/file?contentPdf=$([Uri]::EscapeDataString($wholeRel))"),@('5.http.pdf.splitPage',"/api/file?contentPdf=$([Uri]::EscapeDataString($splitRel))"),@('5.http.png.diffPage',$png))){
          Start-Srv
          try { $r=Get-Timed $case[1] (Join-Path $run "resp-$i.bin"); if(-not $m.Contains($case[0])){$m[$case[0]]=@()}; $m[$case[0]]+=$r; "$($case[0]) $([int]$r.totalMs)ms $($r.bytes) $($r.contentType)"
            foreach ($start in 0,2147483647) {
                $req = [Net.HttpWebRequest]::Create("http://127.0.0.1:$($script:port)$($case[1])")
                $req.Headers['X-ReportBinder-Token']=$token
                $req.Proxy=$null
                if ($start) { $req.AddRange($start) } else { $req.AddRange(0,1023) }
                try { $response = $req.GetResponse() } catch { $response = $_.Exception.GetBaseException().Response; if (!$response) { throw } }
                try {
                    if ($start) { Assert-RbPdf ([int]$response.StatusCode -eq 416) '416' }
                    else {
                        Assert-RbPdf ([int]$response.StatusCode -eq 206 -and $response.ContentLength -eq 1024 -and $response.Headers['Content-Range'] -eq "bytes 0-1023/$($r.bytes)") '206'
                    }
                } finally { if ($response) { $response.Dispose() } }
            }
          }
          catch { throw }
          finally { Stop-Srv }
        }
      }
      foreach ($k in $m.Keys) {
          $times = @($m[$k].totalMs | Sort-Object)
          Write-Host "$k median=$($times[1]) 206/416 OK"
          Assert-RbPdf ($times.Count -eq 3 -and $times[1] -le 1000) $k
      }
      Write-JsonFile (Join-Path $Work 'http.json') $m
    } finally { Stop-Srv }
}
