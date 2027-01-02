# Windows PowerShell 5.1 / PowerShell 7. Run with desktop PowerPoint and Excel.
# .\tests\windows-smoke.ps1 -Bridge .\PowerPointComBridge.exe
# Uses new presentations or the bundled sample in -RegressionOnly mode. Closes run-owned test documents and preserves exported evidence.
[CmdletBinding()]
param(
    [switch]$RegressionOnly,
    [switch]$ChartCreationOnly,
    [switch]$ChartConversionOnly,
    # Optional live check. Requires a signed-in Claude Code and uses a full-access model turn.
    [switch]$ClaudeComOnly,
    [switch]$BindingOnly,
    [switch]$LifecycleOnly,
    [ValidateSet('Failure','Cancel')][string]$CleanupProbe,
    [switch]$WeeklyOnly,
    [switch]$ManualOle,
    [switch]$ManualOleConflict,
    [string]$Bridge = "",
    [string]$OutputRoot = [IO.Path]::GetTempPath(),
    [ValidateRange(5,600)][int]$TimeoutSeconds = 90
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'window-sampler.ps1')
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Get-RunningPowerPoint {
    if (-not ('SidecarQa.PowerPoint' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
namespace SidecarQa {
    public static class PowerPoint {
        [DllImport("ole32.dll", CharSet=CharSet.Unicode, PreserveSig=false)]
        private static extern void CLSIDFromProgID(string progId, out Guid clsid);
        [DllImport("oleaut32.dll", PreserveSig=false)]
        private static extern void GetActiveObject(ref Guid clsid, IntPtr reserved,
            [MarshalAs(UnmanagedType.IUnknown)] out object result);
        public static object Running() {
            Guid clsid;
            object result;
            CLSIDFromProgID("PowerPoint.Application", out clsid);
            GetActiveObject(ref clsid, IntPtr.Zero, out result);
            return result;
        }
    }
}
'@
    }
    [SidecarQa.PowerPoint]::Running()
}
function Confirm-Test([bool]$Condition,[string]$Description) {
    if (-not $Condition) { throw "FAIL $Description" }
    Write-Host "PASS $Description"
}
function Invoke-BridgeCommand([string]$Operation,[hashtable]$Parameters=@{}) {
    $id = [guid]::NewGuid().ToString("N")
    $line = ConvertTo-Json -InputObject @{id=$id;op=$Operation;args=$Parameters} -Compress -Depth 20
    $bytes = [Text.Encoding]::UTF8.GetBytes($line + "`n")
    $process.StandardInput.BaseStream.Write($bytes,0,$bytes.Length)
    $process.StandardInput.BaseStream.Flush()
    $clock = [Diagnostics.Stopwatch]::StartNew()
    while ($true) {
        $read = $process.StandardOutput.ReadLineAsync()
        $remaining = [int]($TimeoutSeconds*1000 - $clock.ElapsedMilliseconds)
        if ($remaining -le 0 -or -not $read.Wait($remaining)) {
            throw "Timeout in $Operation. Check for an Office dialog or a busy Office window."
        }
        if ($null -eq $read.Result) { throw "Bridge closed in $Operation." }
        $reply = ConvertFrom-Json -InputObject $read.Result
        if ($reply.id -ne $id) { continue } # asynchronous selection events
        if (-not $reply.ok) { throw "$Operation failed. $($reply.error)" }
        if($Operation -eq 'new'){$script:sawAnchor=$true}
        Write-Host "  $Operation OK"
        return $reply.result
    }
}
function Read-ArchiveXml($Entry) {
    if ($null -eq $Entry) { throw 'Missing XML entry in Office package' }
    $stream = $Entry.Open()
    try {
        $xml = [Xml.XmlDocument]::new()
        $xml.XmlResolver = $null
        $xml.Load($stream)
        return $xml
    } finally { $stream.Dispose() }
}
function Test-WorkbookLinks([string]$Path) {
    $deck = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $charts = @($deck.Entries | Where-Object { $_.FullName -match '^ppt/charts/chart\d+\.xml$' })
        Confirm-Test ($charts.Count -eq 2) 'two native chart parts'
        $values = @()
        $parts = @()
        foreach ($entry in $charts) {
            $doc = Read-ArchiveXml $entry
            $external = $doc.SelectSingleNode("//*[local-name()='externalData']")
            Confirm-Test ($null -ne $external) "embedded source marker in $($entry.Name)"
            $rid = $external.GetAttribute('id','http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $rels = Read-ArchiveXml ($deck.GetEntry("ppt/charts/_rels/$($entry.Name).rels"))
            $rel = $rels.SelectSingleNode("//*[local-name()='Relationship' and @Id='$rid']")
            Confirm-Test ($null -ne $rel -and $rel.TargetMode -ne 'External' -and $rel.Type -match '/package$') 'internal package relationship'
            $uri = [uri]::new([uri]("file:///" + $entry.FullName), [string]$rel.Target)
            $part = [uri]::UnescapeDataString($uri.AbsolutePath.TrimStart('/'))
            $parts += $part
            $xlsx = $deck.GetEntry($part)
            Confirm-Test ($part -match '^ppt/embeddings/.+\.xlsx$' -and $null -ne $xlsx) "embedded workbook $part"
            $stream = $xlsx.Open()
            try {
                $book = [IO.Compression.ZipArchive]::new($stream,[IO.Compression.ZipArchiveMode]::Read)
                try {
                    $sheet = Read-ArchiveXml ($book.GetEntry('xl/worksheets/sheet1.xml'))
                    $b2 = $sheet.SelectSingleNode("//*[local-name()='c' and @r='B2']/*[local-name()='v']")
                    Confirm-Test ($null -ne $b2) 'workbook B2 has a numeric value'
                    $values += [double]::Parse($b2.InnerText,[Globalization.CultureInfo]::InvariantCulture)
                } finally { $book.Dispose() }
            } finally { $stream.Dispose() }
            $formulas = @($doc.SelectNodes("//*[local-name()='ser']//*[local-name()='f']"))
            Confirm-Test ($formulas.Count -ge 2) 'series reference worksheet ranges'
        }
        Confirm-Test ($parts[0] -ne $parts[1]) 'distinct embedded workbooks'
        Confirm-Test ($values -contains 501 -and $values -contains 720) 'saved B2 values agree with patch and sync'
        $oleParts = @()
        foreach ($entry in $deck.Entries) {
            if ($entry.FullName -notmatch '^ppt/slides/slide\d+\.xml$') { continue }
            $slideXml = Read-ArchiveXml $entry
            $ole = $slideXml.SelectSingleNode("//*[local-name()='oleObj' and @progId='Excel.Sheet.12'][*[local-name()='embed']]")
            if ($null -eq $ole) { continue }
            $rid = $ole.GetAttribute('id','http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $rels = Read-ArchiveXml ($deck.GetEntry("ppt/slides/_rels/$($entry.Name).rels"))
            $rel = $rels.SelectSingleNode("//*[local-name()='Relationship' and @Id='$rid']")
            Confirm-Test ($null -ne $rel -and $rel.TargetMode -ne 'External' -and $rel.Type -match '/package$') 'visible OLE has an internal workbook relationship'
            $oleParts += 'ppt/embeddings/' + [IO.Path]::GetFileName([uri]::UnescapeDataString($rel.Target))
        }
        Confirm-Test ($oleParts.Count -eq 1 -and $oleParts[0] -notin $parts) 'visible Excel workbook is independent from the two chart workbooks'
        $oleEntry = $deck.GetEntry($oleParts[0])
        Confirm-Test ($null -ne $oleEntry) 'visible workbook part exists'
        $stream = $oleEntry.Open()
        try {
            $book = [IO.Compression.ZipArchive]::new($stream,[IO.Compression.ZipArchiveMode]::Read)
            try {
                $sheet = Read-ArchiveXml ($book.GetEntry('xl/worksheets/sheet1.xml'))
                foreach ($point in @(@{cell='B2';value=720},@{cell='B5';value=801})) {
                    $v = $sheet.SelectSingleNode("//*[local-name()='c' and @r='$($point.cell)']/*[local-name()='v']")
                    Confirm-Test ($null -ne $v -and $v.InnerText -eq [string]$point.value) "visible workbook $($point.cell) persisted"
                }
            } finally { $book.Dispose() }
        } finally { $stream.Dispose() }
    } finally { $deck.Dispose() }
}

function Confirm-TrendFormats($Source,[string]$Stage) {
    Confirm-Test ($Source.numberFormats[5][1].id -eq 4 -and $Source.numberFormats[5][3].id -eq 10) "B6 and D6 retain Excel format IDs 4 and 10 $Stage"
}
function Get-PackageTarget($Zip,[string]$Part,[string]$Id) {
    $slash=$Part.LastIndexOf('/')+1
    $rels=Read-ArchiveXml ($Zip.GetEntry($Part.Substring(0,$slash)+'_rels/'+$Part.Substring($slash)+'.rels'))
    $target=$rels.SelectSingleNode("//*[local-name()='Relationship' and @Id='$Id']")
    if ($null -eq $target -or $target.TargetMode -eq 'External') { throw "Missing internal relationship $Id in $Part" }
    $uri=[uri]::new([uri]("file:///"+$Part),[string]$target.Target)
    return [Uri]::UnescapeDataString($uri.AbsolutePath.TrimStart('/'))
}
function Test-TrendPreview([string]$Path,[int]$Page,[int]$Source,[string]$Amount,[string]$Stage) {
    $ns='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $zip=[IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $main='ppt/presentation.xml'
        $presentation=Read-ArchiveXml ($zip.GetEntry($main))
        $pageNode=$presentation.SelectSingleNode("//*[local-name()='sldId' and @id='$Page']")
        $slidePath=Get-PackageTarget $zip $main ($pageNode.GetAttribute('id',$ns))
        $slide=Read-ArchiveXml ($zip.GetEntry($slidePath))
        $frame=$slide.SelectSingleNode("//*[local-name()='graphicFrame'][*[local-name()='nvGraphicFramePr']/*[local-name()='cNvPr' and @id='$Source']]")
        $blip=$frame.SelectSingleNode(".//*[local-name()='svgBlip']")
        if ($null -eq $blip) {
            Write-Warning "Office converted the source preview. Verify the rendered Amount $Amount and 23.61% visually $Stage."
            return
        }
        $previewPath=Get-PackageTarget $zip $slidePath ($blip.GetAttribute('embed',$ns))
        $svg=Read-ArchiveXml ($zip.GetEntry($previewPath))
        $frameSize=$frame.SelectSingleNode("./*[local-name()='xfrm']/*[local-name()='ext']")
        $view=($svg.DocumentElement.GetAttribute('viewBox') -split '\s+') | ForEach-Object {[double]::Parse($_,[Globalization.CultureInfo]::InvariantCulture)}
        $shapeRatio=[double]$frameSize.cx/[double]$frameSize.cy
        Confirm-Test ([math]::Abs($shapeRatio-($view[2]/$view[3])) -lt .015) "preview and frame proportions match $Stage"
        $cells=@($svg.SelectNodes("//*[local-name()='text']") | ForEach-Object {$_.InnerText})
        Confirm-Test ($Amount -in $cells -and '23.61%' -in $cells) "formatted static source preview $Stage"
    } finally {$zip.Dispose()}
}

if ($env:OS -ne 'Windows_NT') { throw 'Windows with desktop PowerPoint and Excel is required.' }
if (-not $Bridge) {
    $root = Split-Path -Parent $PSScriptRoot
    $candidates = @(
        "$root\PowerPointComBridge.exe", "$PSScriptRoot\PowerPointComBridge.exe",
        "$root\src-tauri\binaries\PowerPointComBridge-x86_64-pc-windows-msvc.exe",
        "$root\bridge-win\bin\Release\net8.0\win-x64\publish\PowerPointComBridge.exe"
    )
    $Bridge = $candidates | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1
}
if (-not $Bridge) { throw 'Pass -Bridge with the path to PowerPointComBridge.exe' }
$dir = Join-Path $OutputRoot ("PowerPointLive-QA-" + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($dir)
$deckPath = Join-Path $dir 'QA.pptx'
Write-Host "Working in $dir"
$runTag='PPLQA-' + [guid]::NewGuid().ToString('N').Substring(0,12)
$owned=Join-Path $dir $runTag
[void][IO.Directory]::CreateDirectory($owned)
$controlDocument=$null
$controlPath=$null
$script:sawAnchor=$false
$scanner=Start-QaWindowSampler $runTag (Join-Path $dir 'window-samples.tsv')
$start = [Diagnostics.ProcessStartInfo]::new()
$start.FileName = (Resolve-Path -LiteralPath $Bridge).Path
$start.Arguments = '--host --qa-root "' + $owned + '"'
$start.UseShellExecute = $false
$start.RedirectStandardInput = $true
$start.RedirectStandardOutput = $true
$start.StandardOutputEncoding = [Text.UTF8Encoding]::new($false)
$process=$null
try {
    $process = [Diagnostics.Process]::Start($start)
    if ($CleanupProbe) {
        $created=Invoke-BridgeCommand 'new'
        Start-Sleep -Milliseconds 150
        if($CleanupProbe -eq 'Failure'){ throw 'QA expected terminating failure; finally must close the owned document.' }
        $null=Invoke-BridgeCommand 'qa_revision_fault' @{stage='cancel_hidden'}
        $interrupted=$false
        try {
            $null=Invoke-BridgeCommand 'chart_create' @{kind='line';rows=@(@('Week','Net'),@('W27',13205.4))}
        } catch {
            if($_.Exception.Message -notlike '*QA cancel after hidden validation*'){throw}
            $interrupted=$true
        }
        Confirm-Test $interrupted 'active revision cancelled before the swap'
        $status=Invoke-BridgeCommand 'status'
        Confirm-Test ($status.bound -and $status.bindingId -eq $created.status.bindingId) 'cancellation retained the anchor'
        return
    }
    if($LifecycleOnly){
        $null=Invoke-BridgeCommand 'new'
        $pair=Invoke-BridgeCommand 'excel_pair' @{kind='line';rows=@(@('Week','Net'),@('W27',13205.4));title='Lifecycle QA'}
        $selection=Invoke-BridgeCommand 'selection_read'
        $target=@{slideId=$selection.slideId;ids=@($pair.chart.id)}
        $ole=@{slideId=$selection.slideId;ids=@($pair.source.id)}
        $null=Invoke-BridgeCommand 'shape_select' $ole
        $null=Invoke-BridgeCommand 'excel_update' ($ole+@{start='B2';rows=,@(13305.4)})
        foreach($fault in @('cancel_hidden','before_reveal','after_reveal')){
            $saved=Invoke-BridgeCommand 'status'
            $null=Invoke-BridgeCommand 'qa_revision_fault' @{stage=$fault}
            $rejected=$false
            try{$null=Invoke-BridgeCommand 'chart_sync' $target}
            catch{
                if($_.Exception.Message -notlike '*QA*'){throw}
                $rejected=$true
            }
            Confirm-Test $rejected "injected $fault stopped publication"
            $recovered=Invoke-BridgeCommand 'status'
            Confirm-Test ($recovered.path -eq $saved.path -and $recovered.bindingId -eq $saved.bindingId) "$fault restored the same anchor"
            $chart=Invoke-BridgeCommand 'chart_read' $target
            $source=Invoke-BridgeCommand 'excel_read' $ole
            Confirm-Test ($chart.rows[1][1] -eq 13205.4 -and $source.rows[1][1] -eq 13305.4) "$fault kept both workbooks"
        }
        $null=Invoke-BridgeCommand 'chart_sync' $target
        $null=Invoke-BridgeCommand 'rewind'
        $chart=Invoke-BridgeCommand 'chart_read' $target
        Confirm-Test ($chart.rows[1][1] -eq 13205.4) 'rewind used single-window handoff'
        $sel=Invoke-BridgeCommand 'selection_read'
        Confirm-Test ($sel.shapes.Count -eq 1 -and $sel.shapes[0].id -eq $pair.source.id) 'anchored source selection survived handoff'
        $anchor=Invoke-BridgeCommand 'status'
        $null=Invoke-BridgeCommand 'qa_revision_fault' @{stage='anchor_content_changed'}
        $rejected=$false
        try{$null=Invoke-BridgeCommand 'qa_probe_ole_handoff' @{slideId=$ole.slideId;id=$ole.ids[0]}}
        catch{
            if($_.Exception.Message -notlike '*verify_anchor_content*'){throw}
            $rejected=$true
        }
        Confirm-Test $rejected 'saved concurrent slide edit rejected by anchor content check'
        $preserved=Invoke-BridgeCommand 'status'
        Confirm-Test ($preserved.path -eq $anchor.path -and $preserved.bindingId -eq $anchor.bindingId) 'concurrent rejection retained the original live anchor'
        $updated=Invoke-BridgeCommand 'slide_read' @{slideId=$ole.slideId}
        Confirm-Test (@($updated.shapes | Where-Object text -eq 'QA concurrent change').Count -eq 1) 'concurrent content still exists'
        $null=Invoke-BridgeCommand 'qa_revision_fault' @{stage='anchor_dirty_flag'}
        $null=Invoke-BridgeCommand 'qa_probe_ole_handoff' @{slideId=$ole.slideId;id=$ole.ids[0]}
        $successor=Invoke-BridgeCommand 'status'
        Confirm-Test ($successor.path -ne $anchor.path) 'dirty flag without content change allowed the verified handoff'
        $updated=Invoke-BridgeCommand 'slide_read' @{slideId=$ole.slideId}
        Confirm-Test (@($updated.shapes | Where-Object text -eq 'QA concurrent change').Count -eq 1) 'successor kept the earlier real edit'
        $null=Invoke-BridgeCommand 'export' @{path=$deckPath}
        $null=Invoke-BridgeCommand 'logs' @{path=(Join-Path $dir 'lifecycle-logs.zip')}
        return
    }
    if ($ManualOleConflict -and (-not $WeeklyOnly -or -not $ManualOle)) {
        throw '-ManualOleConflict requires -WeeklyOnly -ManualOle.'
    }
    if ($WeeklyOnly) {
        $workbook = Join-Path (Split-Path -Parent $PSScriptRoot) 'examples\W27.xlsx'
        $baseline = (Get-FileHash -LiteralPath $workbook -Algorithm SHA256).Hash
        $list = Invoke-BridgeCommand 'inspect_workbook' @{path=$workbook}
        Confirm-Test ($list.sheets.Count -eq 4) '4 workbook tabs'
        $case = @(
            @{named='TrendBlock';title='Weekly net sales and contribution';kind='combo';secondary=3},
            @{named='ChannelTable';title='Sales by channel';kind='bar'},
            @{named='RefundMix';title='Returns by product';kind='combo';secondary=2},
            @{sheet=(-join (@(0x552e,0x540e) | ForEach-Object {[char]$_}));range='F2:G6';title='Support cases';kind='column'}
        )
        $first = Invoke-BridgeCommand 'new'
        $null = Invoke-BridgeCommand 'text_add' @{text='W27 report';x=40;y=34;size=32;stepKey='w27-summary-title'}
        $null = Invoke-BridgeCommand 'text_add' @{text='Net sales CNY 13,205.40 | Contribution CNY 3,117.99 | Margin 23.61%';x=40;y=115;h=90;stepKey='w27-kpis'}
        $pairs=@()
        for($i=0;$i -lt $case.Count;$i++){
            $argsForBook=@{path=$workbook}
            foreach($key in @('named','sheet','range')){if($case[$i].ContainsKey($key)){$argsForBook[$key]=$case[$i][$key]}}
            $table=Invoke-BridgeCommand 'read_workbook' $argsForBook
            if($i -eq 0){
                Confirm-Test ([math]::Abs($table.rows[5][1]-13205.4) -lt .001 -and
                    [math]::Abs($table.rows[5][2]-3117.99) -lt .001 -and
                    [math]::Round($table.rows[5][3]*100,2) -eq 23.61 -and $table.formulas -ge 1) 'W27 KPIs and formula cache'
            }
            $page=Invoke-BridgeCommand 'slide_add' @{blank=$true;title=$case[$i].title;stepKey="w27-page-$i"}
            $argsForPair=@{slideId=$page.slideId;rows=$table.rows;numberFormats=$table.numberFormats;kind=$case[$i].kind;title=$case[$i].title;stepKey="w27-pair-$i"}
            if($case[$i].ContainsKey('secondary')){$argsForPair.secondary=$case[$i].secondary;$argsForPair.secondaryFormat='0.00%'}
            $pair=Invoke-BridgeCommand 'excel_pair' $argsForPair
            if($i -eq 1){
                $repeat=Invoke-BridgeCommand 'excel_pair' $argsForPair
                Confirm-Test ($pair.chart.id -eq $repeat.chart.id -and $pair.source.id -eq $repeat.source.id) 'batch retry reused object IDs'
            }
            $source=@{slideId=$page.slideId;ids=@($pair.source.id)}
            $dest=@{slideId=$page.slideId;ids=@($pair.chart.id)}
            $ole=Invoke-BridgeCommand 'excel_read' $source
            $chart=Invoke-BridgeCommand 'chart_read' $dest
            if($i -eq 0){
                Confirm-TrendFormats $ole 'at creation'
                $createdDeck=Join-Path $dir 'W27-initial.pptx'
                $null=Invoke-BridgeCommand 'export' @{path=$createdDeck}
                Test-TrendPreview $createdDeck $source.slideId $source.ids[0] '13,205.40' 'at creation'
            }
            Confirm-Test ((ConvertTo-Json -InputObject $ole.rows -Compress -Depth 4) -eq (ConvertTo-Json -InputObject $chart.rows -Compress -Depth 4) -and
                (ConvertTo-Json -InputObject $table.rows -Compress -Depth 4) -eq (ConvertTo-Json -InputObject $ole.rows -Compress -Depth 4) -and
                $chart.sourceId -eq $pair.source.id) "source, chart and original region match for group $i"
            $layout=Invoke-BridgeCommand 'slide_read' @{slideId=$page.slideId}
            $left=$layout.shapes | Where-Object id -eq $pair.source.id
            $right=$layout.shapes | Where-Object id -eq $pair.chart.id
            Confirm-Test ($left.x+$left.w -lt $right.x -and $right.x+$right.w -lt $layout.width) "group $i has source/chart spacing"
            $null=Invoke-BridgeCommand 'layout_audit' @{slideId=$page.slideId}
            $pairs+=@{source=$source;dest=$dest;x=$left.x;y=$left.y;w=$left.w;h=$left.h}
        }
        $action=Invoke-BridgeCommand 'slide_add' @{blank=$true;title='Actions for next week';stepKey='w27-actions'}
        $null=Invoke-BridgeCommand 'text_add' @{slideId=$action.slideId;text='Review high-return SKUs. Confirm partner stock. Publish a faster response checklist.';x=40;y=105;h=130;stepKey='w27-actions-text'}
        $trend=$pairs[0]
        if($ManualOle){
            $null=Invoke-BridgeCommand 'slide_goto' @{slideId=$trend.source.slideId}
            $null=Invoke-BridgeCommand 'shape_select' $trend.source
            $initial=Invoke-BridgeCommand 'excel_read' $trend.source
            Confirm-Test ([math]::Abs($initial.rows[5][1]-13205.4) -lt .001) 'initial saved B6 is 13205.40'
            if($ManualOleConflict){
                $null=Invoke-BridgeCommand 'qa_revision_fault' @{stage='anchor_content_changed'}
            }
            $null=Read-Host 'Double-click the left Excel object. Enter 13305.40 in B6 and press Enter in Excel. Verify the committed cell/formula bar, click the slide to exit, then press Enter here'
            $window=Invoke-BridgeCommand 'excel_edit_status'
            $window | ConvertTo-Json -Depth 5 | Set-Content -Encoding utf8 (Join-Path $dir 'manual-ole-window.json')
            $window | ConvertTo-Json -Compress | Write-Host
            if($ManualOleConflict){
                Start-Sleep -Seconds 3
                $current=Invoke-BridgeCommand 'reconnect'
                $logged=$current.excelState
                if($logged.state -ne 'finish_failed'){$logged=Invoke-BridgeCommand 'excel_edit_finish'}
                Confirm-Test ($logged.state -eq 'finish_failed') 'real content conflict stops automatic finishing'
                Start-Sleep -Seconds 4
                $conflictLog=Join-Path $dir 'manual-conflict.zip'
                $null=Invoke-BridgeCommand 'logs' @{path=$conflictLog}
                $z=[IO.Compression.ZipFile]::OpenRead($conflictLog)
                try{
                    $reader=[IO.StreamReader]::new($z.GetEntry('operations.jsonl').Open())
                    try{$events=@($reader.ReadToEnd() -split '\r?\n' | Where-Object {$_} | ForEach-Object {ConvertFrom-Json $_})}
                    finally{$reader.Dispose()}
                }finally{$z.Dispose()}
                $failures=@($events | Where-Object {$_.state -eq 'revision_failed' -and $_.extra.atStage -eq 'verify_anchor_content'})
                Confirm-Test ($failures.Count -eq 1) 'conflict does not rebuild candidates in the background'
            }
            $finish=Invoke-BridgeCommand 'excel_edit_finish'
            if($finish.state -in @('editing','busy','blocked')){
                $finish | ConvertTo-Json -Depth 5 | Set-Content -Encoding utf8 (Join-Path $dir 'manual-ole-finish.json')
                Write-Warning $finish.message
                $null=Read-Host 'Check the anchored Office window. Resolve any dialog you can identify and commit or exit the cell edit manually, then press Enter here'
                $finish=Invoke-BridgeCommand 'excel_edit_finish'
            }
            $finish | ConvertTo-Json -Depth 5 | Set-Content -Encoding utf8 (Join-Path $dir 'manual-ole-finish.json')
            Confirm-Test ($finish.state -eq 'pending' -and $trend.dest.ids[0] -in $finish.chartIds) 'Excel edit finished with the linked chart pending'
        }else{
            $null=Invoke-BridgeCommand 'excel_update' ($trend.source+@{start='B6';rows=,@(13305.4)})
        }
        $ole=Invoke-BridgeCommand 'excel_read' $trend.source
        $before=Invoke-BridgeCommand 'chart_read' $trend.dest
        Confirm-TrendFormats $ole 'after editing'
        Confirm-Test ([math]::Abs($ole.rows[5][1]-13305.4) -lt .001 -and [math]::Abs($before.rows[5][1]-13205.4) -lt .001) 'source edit leaves chart pending'
        $restoredLayout=Invoke-BridgeCommand 'slide_read' @{slideId=$trend.source.slideId}
        $left=$restoredLayout.shapes | Where-Object id -eq $trend.source.ids[0]
        Confirm-Test ([math]::Abs($left.w-$trend.w) -lt .25 -and [math]::Abs($left.h-$trend.h) -lt .25 -and
            [math]::Abs($left.x-$trend.x) -lt .25 -and [math]::Abs($left.y-$trend.y) -lt .25) 'source geometry retained'
        $pendingDeck=Join-Path $dir 'W27-before-sync.pptx'
        $null=Invoke-BridgeCommand 'export' @{path=$pendingDeck}
        Test-TrendPreview $pendingDeck $trend.source.slideId $trend.source.ids[0] '13,305.40' 'before chart sync'
        $beforeReconnect=Invoke-BridgeCommand 'status'
        $null=Invoke-BridgeCommand 'save'
        $reconnected=Invoke-BridgeCommand 'reconnect'
        Confirm-Test ($reconnected.status.bindingId -eq $beforeReconnect.bindingId) 'save and reconnect kept original anchor'
        $null=Invoke-BridgeCommand 'chart_sync' $trend.dest
        $new=Invoke-BridgeCommand 'chart_read' $trend.dest
        Confirm-Test ([math]::Abs($new.rows[5][1]-13305.4) -lt .001 -and $new.series[2].axisGroup -eq 2) 'sync retained secondary axis'
        $null=Invoke-BridgeCommand 'export' @{path=$deckPath}
        $undo=Invoke-BridgeCommand 'rewind'
        $oldChart=Invoke-BridgeCommand 'chart_read' $trend.dest
        $kept=Invoke-BridgeCommand 'excel_read' $trend.source
        Confirm-Test ([math]::Abs($oldChart.rows[5][1]-13205.4) -lt .001 -and [math]::Abs($kept.rows[5][1]-13305.4) -lt .001) 'sync rollback kept prior Excel edit'
        Confirm-TrendFormats $kept 'after sync rollback'
        $rewoundDeck=Join-Path $dir 'W27-after-rewind.pptx'
        $null=Invoke-BridgeCommand 'export' @{path=$rewoundDeck}
        Test-TrendPreview $rewoundDeck $trend.source.slideId $trend.source.ids[0] '13,305.40' 'after sync rollback'
        Test-TrendPreview $deckPath $trend.source.slideId $trend.source.ids[0] '13,305.40' 'in the saved synced deck'
        $null=Invoke-BridgeCommand 'open' @{path=$deckPath}
        foreach($item in $pairs){
            $ole=Invoke-BridgeCommand 'excel_read' $item.source
            $chart=Invoke-BridgeCommand 'chart_read' $item.dest
            Confirm-Test ((ConvertTo-Json -InputObject $ole.rows -Compress -Depth 4) -eq (ConvertTo-Json -InputObject $chart.rows -Compress -Depth 4)) 'source and chart persist together'
        }
        Confirm-TrendFormats (Invoke-BridgeCommand 'excel_read' $trend.source) 'after reopening the synced deck'
        Confirm-Test ((Get-FileHash -LiteralPath $workbook -Algorithm SHA256).Hash -eq $baseline) 'original XLSX unchanged'
        $null=Invoke-BridgeCommand 'logs' @{path=(Join-Path $dir 'weekly-logs.zip')}
        Write-Host "PASS W27 acceptance. Inspect $deckPath and weekly-logs.zip"
        return
    }
    if ($BindingOnly) {
        # Use the fixed target while a different native document is active.
        $a = Invoke-BridgeCommand 'new'
        $created = Invoke-BridgeCommand 'chart_create' @{kind='line';rows=@(@('Week','Paid','Net'),@('W08',30000,23000),@('W09',29519.42,22748.31))}
        $fixed = Invoke-BridgeCommand 'status'
        $aPath = $fixed.path
        $target = @{slideId=$a.selection.slideId;ids=@($created.id)}
        Confirm-Test ($fixed.bindingId -ne $a.status.bindingId) 'verified chart revision received a new binding'
        $before = Invoke-BridgeCommand 'chart_series' $target
        $registered = Get-RunningPowerPoint
        $b = $registered.Presentations.Add(-1)
        $controlDocument=$b
        $controlPath=$b.FullName
        $null = $b.Slides.Add(1,12)
        $bFile = Join-Path $dir 'Control.pptx'
        $b.SaveAs($bFile,24)
        $controlPath=$bFile
        $hash = (Get-FileHash -LiteralPath $bFile -Algorithm SHA256).Hash
        $b.Windows.Item(1).Activate()
        $null = Invoke-BridgeCommand 'chart_detail' ($target+@{seriesName='Net';weight=1.5})
        $after = Invoke-BridgeCommand 'chart_series' $target
        Confirm-Test ([math]::Abs($after.series[1].line.weight-1.5) -lt 0.01 -and $after.series[1].line.color -eq $before.series[1].line.color) 'only the named line weight changed'
        Confirm-Test ($after.series[0].line.weight -eq $before.series[0].line.weight) 'other series retained its weight'
        Confirm-Test ($registered.ActivePresentation.FullName -eq $bFile -and $b.Saved -eq -1 -and (Get-FileHash -LiteralPath $bFile -Algorithm SHA256).Hash -eq $hash) 'foreground control remained active and unchanged'
        $null = Invoke-BridgeCommand 'save'
        $data = Invoke-BridgeCommand 'chart_read' $target
        Confirm-Test ([math]::Abs($data.rows[2][2]-22748.31) -lt 0.001) 'embedded W09 data preserved'
        for ($i=1;$i -le $registered.Presentations.Count;$i++) {
            $candidate = $registered.Presentations.Item($i)
            if ($candidate.FullName -eq $aPath) { $candidate.Close();break }
        }
        $null = $registered.Presentations.Open($aPath,0,0,-1)
        $rejected=$false
        try { $null = Invoke-BridgeCommand 'chart_series' $target } catch { $rejected=$true }
        Confirm-Test $rejected 'same-path reopen invalidated the old instance'
        $choice=(Invoke-BridgeCommand 'open_documents' | Where-Object path -eq $aPath | Select-Object -First 1)
        $rebound=Invoke-BridgeCommand 'connect_document' @{key=$choice.key}
        Confirm-Test ($rebound.status.original -and $rebound.status.bindingId -ne $fixed.bindingId) 'explicit selection issued new read-only binding'
        $reopened=Invoke-BridgeCommand 'chart_series' $target
        Confirm-Test ([math]::Abs($reopened.series[1].line.weight-1.5) -lt 0.01) 'native line width persisted after reopen'
        return
    }
    if ($ClaudeComOnly) {
        $status = Invoke-BridgeCommand 'status'
        Confirm-Test $status.claude 'Claude Code installed'
        $before = Invoke-BridgeCommand 'new'
        $left = Invoke-BridgeCommand 'text_add' @{text='Source';x=43;y=40;w=150;h=60}
        $second = Invoke-BridgeCommand 'slide_add' @{blank=$true}
        $right = Invoke-BridgeCommand 'text_add' @{text='Destination';x=156;y=85;w=160;h=60}
        $refs = @(
            @{refNo=1;slideId=$before.selection.slideId;shapes=@(@{id=$left.id})},
            @{refNo=4;slideId=$second.slideId;shapes=@(@{id=$right.id})}
        )
        $prompt = 'Use powershell_com for a single cross-slide edit. Set the Left property of @4 to the Left of @1 plus 17 pt and set its AlternativeText to the text of @1. Return both readback values. Change nothing else.'
        $r = Invoke-BridgeCommand 'chat' @{allow=$true;references=$refs;prompt=$prompt;pinned=$refs[1]}
        Confirm-Test ($r.tools -contains 'powershell_com') 'dynamic PowerShell tool called'
        $fresh = Invoke-BridgeCommand 'slide_read' @{slideId=$second.slideId}
        $obj = $fresh.shapes | Where-Object { $_.id -eq $right.id }
        Confirm-Test ([math]::Abs($obj.x - 60) -lt 0.1 -and $obj.text -eq 'Destination' -and $obj.altText -eq 'Source') 'COM geometry and custom property read back'
        $null = Invoke-BridgeCommand 'rewind'
        $restored = Invoke-BridgeCommand 'slide_read' @{slideId=$second.slideId}
        $old = $restored.shapes | Where-Object { $_.id -eq $right.id }
        Confirm-Test ([math]::Abs($old.x - 156) -lt 0.1 -and $old.altText -ne 'Source') 'one checkpoint reverts both changes'
        $third=Invoke-BridgeCommand 'slide_add' @{blank=$true}
        $keep=Invoke-BridgeCommand 'text_add' @{slideId=$third.slideId;text='Untouched control';x=43;y=40;w=170;h=60}
        $refs+=@{refNo=7;slideId=$third.slideId;slideIndex=3;shapes=@(@{id=$keep.id;name='Untouched control'})}
        $refs[0].slideIndex=1
        $refs[1].slideIndex=2
        $unknown=-join (@(0x628a,0x8fd9,0x4e2a,0x6539,0x4e00,0x4e0b) | ForEach-Object {[char]$_})
        $question=Invoke-BridgeCommand 'chat' @{allow=$true;references=$refs;prompt=$unknown}
        Confirm-Test ($question.clarification -and $question.answer.Contains('@4') -and $question.tools.Count -eq 0) 'ambiguous three-reference request did not write'
        $targeted='只改 @4 的第 2 页摘要，使用 text_edit 替换成『Summary W27 stable』。保留原位置、字号和颜色。保持第 3 页标题与 @7 不动。请读回。'
        $simple=Invoke-BridgeCommand 'chat' @{allow=$true;references=$refs;clarificationId=$question.clarificationId;prompt=$targeted}
        Confirm-Test (-not $simple.clarification) 'natural answer with a protected reference resolves the question'
        Confirm-Test ($simple.tools -contains 'text_edit') 'registered single-target text edit'
        $dynamicEdit='Continue editing the same target @4. Use powershell_com and change only the W27 characters to red (#FF0000) and bold. Keep all other characters, formatting and coordinates. Return targeted text and color from COM.'
        $follow=Invoke-BridgeCommand 'chat' @{allow=$true;references=@($refs[1],$refs[2]);prompt=$dynamicEdit}
        Confirm-Test ($follow.tools -contains 'powershell_com') 'subsequent character-level COM edit'
        $shapeResult=Invoke-BridgeCommand 'slide_read' @{slideId=$second.slideId}
        $textShape=$shapeResult.shapes | Where-Object id -eq $right.id
        Confirm-Test ($textShape.text -eq 'Summary W27 stable' -and [math]::Abs($textShape.x-156) -lt .1) 'target text and coordinates preserved'
        $unchanged=Invoke-BridgeCommand 'slide_read' @{slideId=$third.slideId}
        Confirm-Test (($unchanged.shapes | Where-Object id -eq $keep.id).text -eq 'Untouched control') 'third reference untouched'
        $null=Invoke-BridgeCommand 'export' @{path=$deckPath}
        $zip=[IO.Compression.ZipFile]::OpenRead($deckPath)
        try {
            $slide=Read-ArchiveXml ($zip.GetEntry('ppt/slides/slide2.xml'))
            $runs=$slide.SelectNodes("//*[local-name()='sp'][.//*[local-name()='cNvPr' and @id='$($right.id)']]//*[local-name()='r']")
            $only=@($runs | Where-Object {$_.SelectSingleNode(".//*[local-name()='srgbClr' and @val='FF0000']")})
            Confirm-Test (($only.Count -eq 1) -and $only[0].SelectSingleNode("./*[local-name()='t']").InnerText -eq 'W27' -and
                $null -ne $only[0].SelectSingleNode("./*[local-name()='rPr' and (@b='1' or @b='true')]")) 'exported color and weight limited to W27'
        } finally {$zip.Dispose()}
        $workbook=Join-Path (Split-Path -Parent $PSScriptRoot) 'examples\W27.xlsx'
        $region=Invoke-BridgeCommand 'read_workbook' @{path=$workbook;named='TrendBlock'}
        $region | Add-Member -NotePropertyName refNo -NotePropertyValue 12
        $chartPage=Invoke-BridgeCommand 'slide_add' @{blank=$true;title='Local format through Claude'}
        $prompt='Use data_insert with dataRefNo 12, mode excel_pair, kind combo and secondary 3 on the current slide. Use the named data reference directly and verify the values.'
        $localPair=Invoke-BridgeCommand 'chat' @{allow=$true;source='excel_pair';dataReferences=@($region);prompt=$prompt}
        Confirm-Test ($localPair.tools -contains 'data_insert') 'Claude used the workbook reference directly'
        $items=Invoke-BridgeCommand 'slide_read' @{slideId=$chartPage.slideId}
        $source=@($items.shapes | Where-Object kind -eq 'Excel 表')
        Confirm-Test ($source.Count -eq 1) 'Claude created one native Excel object'
        $localOle=Invoke-BridgeCommand 'excel_read' @{slideId=$chartPage.slideId;ids=@($source[0].id)}
        Confirm-TrendFormats $localOle 'when creating via a real Claude data reference'
        $null=Invoke-BridgeCommand 'logs' @{path=(Join-Path $dir 'claude-reference-logs.zip')}
        return
    }
    if ($RegressionOnly) {
        $practice = Join-Path (Split-Path -Parent $PSScriptRoot) 'examples\Practice.pptx'
        $hash = (Get-FileHash -LiteralPath $practice -Algorithm SHA256).Hash
        $status = Invoke-BridgeCommand 'status'
        $tools = @(Invoke-BridgeCommand 'tools')
        Confirm-Test (-not $status.bound -and $status.tools -eq 59 -and $tools.Count -eq 59 -and $status.version -eq '1.4.4') 'clean session and MCP catalog'
        foreach ($tool in @('style_profile_read', 'style_fast_apply', 'optical_align')) {
            Confirm-Test ($tools.name -contains $tool) "MCP catalog contains $tool"
        }
        $unbound = Join-Path $dir 'unbound.zip'
        $null = Invoke-BridgeCommand 'logs' @{path=$unbound}
        Confirm-Test (Test-Path -LiteralPath $unbound) 'logs before any presentation was bound'
        $first = Invoke-BridgeCommand 'new'
        Confirm-Test ($first.status.bound -and $first.selection.slideId -gt 0) 'new and live selection'
        $text = Invoke-BridgeCommand 'text_add' @{text='Snapshot regression';x=35;y=50}
        $page = Invoke-BridgeCommand 'slide_add' @{blank=$true}
        Confirm-Test ($text.id -gt 0 -and $page.slideIndex -eq 2) 'write snapshots and insertion'
        $again = Invoke-BridgeCommand 'reconnect'
        Confirm-Test ($again.status.path -eq $first.status.path -and $again.status.undo -eq 2) 'reconnect retains session'
        $copy = Invoke-BridgeCommand 'attach'
        Confirm-Test ($copy.status.bound -and $copy.status.path -ne $first.status.path -and $copy.overview.slides.Count -eq 2) 'attach makes a separate copy'
        $loaded = Invoke-BridgeCommand 'open' @{path=$practice}
        Confirm-Test ($loaded.status.bound -and $loaded.overview.slides.Count -eq 2 -and $loaded.status.path -ne $practice) 'practice file opens as a copy'
        $null = Invoke-BridgeCommand 'slide_goto' @{slideId=256}
        $selection = Invoke-BridgeCommand 'selection'
        Confirm-Test ($selection.slideId -eq 256) 'selection compatibility'
        $chart = @{slideId=256;ids=@(4)}
        $data = Invoke-BridgeCommand 'chart_read' $chart
        Confirm-Test ($data.reader -eq 'pptx-xlsx' -and $data.rows[4][1] -eq 142 -and $data.rows[4][2] -eq 130) 'embedded workbook read'
        $null = Invoke-BridgeCommand 'slide_goto' @{slideId=257}
        $ids = @(4,6,8,10)
        $align = @{slideId=257;ids=$ids;mode='bottom';reference='first';optical=$false;threshold=0.08}
        $basic = Invoke-BridgeCommand 'layout_preview' $align
        Confirm-Test (-not $basic.applied -and [math]::Abs($basic.moves[1].dy - 5.25) -lt 0.1) 'geometric baseline'
        $align.optical = $true
        $preview = Invoke-BridgeCommand 'layout_preview' $align
        $done = Invoke-BridgeCommand 'layout_align' $align
        Confirm-Test ($done.applied -and $done.optical -and $done.moves.Count -eq 4) 'apply optical alignment'
        $unsaved = Invoke-BridgeCommand 'chart_read' $chart
        Confirm-Test ($unsaved.reader -eq 'pptx-xlsx' -and $unsaved.rows[4][1] -eq 142) 'chart on other page after unsaved changes'
        $null = Invoke-BridgeCommand 'export' @{path=$deckPath}
        $null = Invoke-BridgeCommand 'open' @{path=$deckPath}
        $page = Invoke-BridgeCommand 'slide_read' @{slideId=257}
        foreach ($n in 0..3) {
            $row = $page.shapes | Where-Object { $_.id -eq $ids[$n] }
            Confirm-Test ($null -ne $row -and [math]::Abs($row.y - $preview.moves[$n].y) -lt 0.2) "persisted position $($ids[$n])"
        }
        $saved = Invoke-BridgeCommand 'chart_read' $chart
        Confirm-Test ($saved.rows[4][1] -eq 142) 'chart intact after reopen'
        Confirm-Test ((Get-FileHash -LiteralPath $practice -Algorithm SHA256).Hash -eq $hash) 'original practice file unchanged'
        $status = Invoke-BridgeCommand 'preferences_read'
        if (-not $status.templateName) {
            $catalog = Invoke-BridgeCommand 'template_read'
            Confirm-Test ($catalog.layouts.Count -ge 1 -and $catalog.pages.Count -eq 2) 'current layout catalog'
            $slide = Invoke-BridgeCommand 'template_add' @{slideId=257;design=1;layout=1}
            Confirm-Test ($slide.slideIndex -eq 3) 'insert using current layout'
            $restored = Invoke-BridgeCommand 'rewind'
            Confirm-Test ($restored.overview.slides.Count -eq 2) 'restore snapshot'
        } else { Write-Host 'SKIP local master exercise because an external template is configured.' }
        Confirm-Test (Close-QaPresentations (Get-RunningPowerPoint) $owned) 'previous regression presentations closed before starting optical tests'
        $optical = Invoke-BridgeCommand 'new'
        $opticalPage = $optical.selection.slideId
        $anchor = Invoke-BridgeCommand 'shape_add' @{kind='rect';x=105;y=100;w=110;h=60;text='Anchor'}
        $moving = Invoke-BridgeCommand 'shape_add' @{kind='rect';x=170;y=105;w=110;h=60;text='Moving'}
        $card = Invoke-BridgeCommand 'shape_add' @{kind='rect';x=493;y=273;w=28;h=24}
        $cardArgs = @{slideId=$opticalPage;scope='selection';selectedIds=@($card.id);bindingId=$optical.status.bindingId}
        $fast = Invoke-BridgeCommand 'style_apply_fast' $cardArgs
        $highlight = Invoke-BridgeCommand 'selection_read'
        $stableFast = Invoke-BridgeCommand 'style_apply_fast' $cardArgs
        Confirm-Test ($fast.verified -and $fast.moved -eq 1 -and $fast.changedObjects[0].id -eq $card.id -and
            $highlight.shapes.Count -eq 1 -and $highlight.shapes[0].id -eq $card.id -and $stableFast.moved -eq 0) 'Fast Pass selects and stabilizes only the requested card'
        $otherPage = Invoke-BridgeCommand 'slide_add' @{blank=$true}
        $null = Invoke-BridgeCommand 'slide_goto' @{slideId=$opticalPage}
        $previewArgs = @{slideId=$opticalPage;scope='selection';selectedIds=@($moving.id);bindingId=$optical.status.bindingId;previewOnly=$true;consentUpload=$false}
        $slideArgs = @{slideId=$opticalPage}
        $before = Invoke-BridgeCommand 'slide_read' $slideArgs
        $opticalUndo = (Invoke-BridgeCommand 'status').undo
        $copyHash = (Get-FileHash -LiteralPath $optical.status.path -Algorithm SHA256).Hash
        $deep = Invoke-BridgeCommand 'optical_run' $previewArgs
        $afterPreview = Invoke-BridgeCommand 'slide_read' $slideArgs
        Confirm-Test ($deep.outcome -eq 'preview_only' -and $deep.preview.planId -and $deep.preview.scope -eq 'selection' -and
            $deep.preview.changedObjects.Count -eq 1 -and $deep.preview.changedObjects[0].id -eq $moving.id -and
            ($afterPreview | ConvertTo-Json -Depth 20 -Compress) -eq ($before | ConvertTo-Json -Depth 20 -Compress) -and
            (Invoke-BridgeCommand 'status').undo -eq $opticalUndo -and
            (Get-FileHash -LiteralPath $optical.status.path -Algorithm SHA256).Hash -eq $copyHash) 'Deep Pass previews without altering live geometry, the file, or the undo stack'
        $discarded = Invoke-BridgeCommand 'optical_resolve_plan' @{planId=$deep.preview.planId;action='discard'}
        Confirm-Test ($discarded.outcome -eq 'discarded' -and (Invoke-BridgeCommand 'status').undo -eq $opticalUndo) 'discard performs no writes'
        $deep = Invoke-BridgeCommand 'optical_run' $previewArgs
        $null = Invoke-BridgeCommand 'slide_goto' @{slideId=$otherPage.slideId}
        $null = Invoke-BridgeCommand 'slide_goto' @{slideId=$opticalPage}
        $refused = $false
        try { $null = Invoke-BridgeCommand 'optical_resolve_plan' @{planId=$deep.preview.planId;action='apply'} }
        catch { if ($_.Exception.Message -notlike '*方案已失效*') { throw }; $refused = $true }
        Confirm-Test ($refused -and (Invoke-BridgeCommand 'status').undo -eq $opticalUndo) 'round trip to another page invalidates the pending plan'
        $deep = Invoke-BridgeCommand 'optical_run' $previewArgs
        $applied = Invoke-BridgeCommand 'optical_resolve_plan' @{planId=$deep.preview.planId;action='apply'}
        $highlight = Invoke-BridgeCommand 'selection_read'
        $afterApply = Invoke-BridgeCommand 'slide_read' $slideArgs
        $oldAnchor = $before.shapes | Where-Object id -eq $anchor.id
        $newAnchor = $afterApply.shapes | Where-Object id -eq $anchor.id
        Confirm-Test ($applied.verified -and $applied.moved -eq 1 -and $highlight.shapes[0].id -eq $moving.id -and
            (Invoke-BridgeCommand 'status').undo -eq ($opticalUndo + 1) -and
            ($oldAnchor | ConvertTo-Json -Depth 20 -Compress) -eq ($newAnchor | ConvertTo-Json -Depth 20 -Compress)) 'apply verifies one batch and preserves the unselected anchor'
        $replayRefused = $false
        try { $null = Invoke-BridgeCommand 'optical_resolve_plan' @{planId=$deep.preview.planId;action='apply'} }
        catch { if ($_.Exception.Message -notlike '*方案已失效*') { throw }; $replayRefused = $true }
        Confirm-Test ($replayRefused -and (Invoke-BridgeCommand 'status').undo -eq ($opticalUndo + 1)) 'an applied plan cannot replay'
        $restoredOptical = Invoke-BridgeCommand 'rewind'
        $rewound = Invoke-BridgeCommand 'slide_read' $slideArgs
        Confirm-Test ($restoredOptical.status.bound -and
            ($rewound.shapes | ConvertTo-Json -Depth 20 -Compress) -eq ($before.shapes | ConvertTo-Json -Depth 20 -Compress)) 'rewind restores the native slide before applying the preview'
        Write-Host "PASS Office regression. Inspect $deckPath"
        return
    }
    $loaded = Invoke-BridgeCommand 'new'
    Confirm-Test ($loaded.status.bound -eq $true) 'new isolated working copy'
    $rows = @(@('Quarter','Orders','Rate'),@('Q1',310,'12%'),@('Q2',515,'14%'),@('Q3',680,'18%'))
    $native = Invoke-BridgeCommand 'chart_create' @{rows=$rows;kind='column';title='Quarterly orders';labels=$true;colors=@('#295AAF','#42A0AB')}
    $first = @{ids=@($native.id)}
    $state = Invoke-BridgeCommand 'status'
    Confirm-Test ($native.revision -and $state.path -ne $loaded.status.path) 'new validated package is bound'
    $initial = Invoke-BridgeCommand 'chart_read' $first
    Confirm-Test ($initial.reader -eq 'pptx-xlsx' -and $initial.rows[1][1] -eq 310 -and $initial.rows[1][2] -eq 0.12) 'native chart data and percentage'
    if ($ChartCreationOnly) {
        $null = Invoke-BridgeCommand 'export' @{path=$deckPath}
        $null = Invoke-BridgeCommand 'open' @{path=$deckPath}
        $nativeAgain = Invoke-BridgeCommand 'chart_read' $first
        Confirm-Test ($nativeAgain.rows[1][1] -eq 310) 'native chart survived export and reopen'
        $null = Invoke-BridgeCommand 'logs' @{path=(Join-Path $dir 'creation.zip')}
        Write-Host "PASS chart creation stage. Inspect $deckPath"
        return
    }
    $null = Invoke-BridgeCommand 'chart_update' @{ids=$first.ids;rows=,@(501);start='B2'}
    $read = Invoke-BridgeCommand 'chart_read' $first
    Confirm-Test ($read.embedded -and $read.rows[1][1] -eq 501 -and $read.rows[2][1] -eq 515) 'single-cell patch preserved adjacent values'
    $short = @(@('Quarter','Orders'),@('Q1',501),@('Q2',515))
    $null = Invoke-BridgeCommand 'chart_update' @{ids=$first.ids;rows=$short}
    $null = Invoke-BridgeCommand 'chart_style' @{ids=$first.ids;kind='line';legend=$false}
    $read = Invoke-BridgeCommand 'chart_read' $first
    Confirm-Test ($read.range -eq 'A1:B3' -and $read.series.Count -eq 1 -and $read.kind -eq 'line') 'shrunk chart source without stale series'
    if ($ChartConversionOnly) {
        $null = Invoke-BridgeCommand 'export' @{path=$deckPath}
        $null = Invoke-BridgeCommand 'open' @{path=$deckPath}
        $converted = Invoke-BridgeCommand 'chart_read' $first
        Confirm-Test ($converted.kind -eq 'line' -and $converted.range -eq 'A1:B3' -and $converted.rows[1][1] -eq 501) 'line chart and workbook survived export and reopen'
        Write-Host "PASS chart conversion stage. Inspect $deckPath"
        return
    }
    $page = Invoke-BridgeCommand 'slide_add' @{blank=$true;title='Worksheet and chart'}
    $pair = Invoke-BridgeCommand 'excel_pair' @{rows=$rows;kind='combo';secondary=2;title='Orders and rate';secondaryFormat='0.0%'}
    $source = @{ids=@($pair.source.id);slideId=$page.slideId}
    $dest = @{ids=@($pair.chart.id);slideId=$page.slideId}
    $seeded = Invoke-BridgeCommand 'excel_read' $source
    Confirm-Test ($seeded.range -eq 'A1:C4' -and $seeded.rows[0][1] -eq 'Orders' -and $seeded.rows[1][1] -eq 310 -and $seeded.rows[3][2] -eq 0.18) 'initial visible Excel workbook is populated'
    $null = Invoke-BridgeCommand 'excel_update' ($source+@{start='B2';rows=,@(720)})
    $null = Invoke-BridgeCommand 'excel_update' ($source+@{start='A5';rows=,@('Q4',801,'22%')})
    $ole = Invoke-BridgeCommand 'excel_read' $source
    Confirm-Test ($ole.rows[1][1] -eq 720 -and $ole.rows[0][1] -eq 'Orders' -and $ole.rows[2][1] -eq 515 -and $ole.rows[4][0] -eq 'Q4' -and $ole.range -eq 'A1:C5') 'editable OLE source with added quarter'
    $null = Invoke-BridgeCommand 'chart_sync' $dest
    $synced = Invoke-BridgeCommand 'chart_read' $dest
    Confirm-Test ($synced.rows[1][1] -eq 720 -and $synced.rows[4][1] -eq 801 -and $synced.sourceId -eq $pair.source.id) 'source refresh by persistent shape ID'
    Confirm-Test ($synced.kind -eq 'combo' -and $synced.series[1].axisGroup -eq 2) 'secondary axis survived refresh'
    $null = Invoke-BridgeCommand 'slide_add' @{blank=$true}
    $a = Invoke-BridgeCommand 'text_add' @{x=65;y=55;text='Alignment';size=32}
    $b = Invoke-BridgeCommand 'text_add' @{x=97;y=132;text='Caption';size=18}
    $move = @{mode='left';reference='first';optical=$true;ids=@($a.id,$b.id)}
    $preview = Invoke-BridgeCommand 'layout_preview' $move
    $after = Invoke-BridgeCommand 'layout_align' $move
    Confirm-Test ($preview.optical -and -not $preview.applied -and $after.applied -and [math]::Abs($after.moves[1].dx - $preview.moves[1].dx) -lt 0.2 -and [math]::Abs($after.moves[1].dx) -gt 1) 'optical alignment matches preview'
    $null = Invoke-BridgeCommand 'save'
    $null = Invoke-BridgeCommand 'export' @{path=$deckPath}
    Test-WorkbookLinks $deckPath
    $null = Invoke-BridgeCommand 'open' @{path=$deckPath}
    $null = Invoke-BridgeCommand 'slide_goto' @{slideId=$page.slideId}
    $visible = Invoke-BridgeCommand 'excel_read' $source
    Confirm-Test ($visible.range -eq 'A1:C5' -and $visible.rows[0][1] -eq 'Orders' -and $visible.rows[1][1] -eq 720 -and $visible.rows[4][1] -eq 801) 'visible Excel source independently persisted after export and reopen'
    $saved = Invoke-BridgeCommand 'chart_read' $dest
    Confirm-Test ($saved.sourceId -eq $pair.source.id -and $saved.rows[1][1] -eq 720) 'persisted chart source after reopening'
    $null = Invoke-BridgeCommand 'chart_sync' $dest
    $null = Invoke-BridgeCommand 'rewind'
    $restored = Invoke-BridgeCommand 'chart_read' $dest
    Confirm-Test ($restored.rows[1][1] -eq 720) 'chart survived snapshot restore'
    $restoredOle = Invoke-BridgeCommand 'excel_read' $source
    Confirm-Test ($restoredOle.rows[1][1] -eq 720 -and $restoredOle.rows[4][1] -eq 801) 'visible Excel source survived snapshot restore'
    Write-Host "PASS Windows Office smoke test. Inspect $deckPath"
} catch {
    Write-Warning "Test failed in $dir. Do not retry a crash with production files open."
    try {
        if ($null -ne $process -and -not $process.HasExited -and $_.Exception.Message -notlike 'Timeout*') {
            $null = Invoke-BridgeCommand 'logs' @{path=(Join-Path $dir 'failure.zip')}
        }
    } catch { Write-Warning "Could not collect the bridge log." }
    throw
} finally {
    $clean=$false
    try{
        if($null -eq $process){$clean=$true}
        else{$clean=Complete-QaCleanup $process $owned $controlDocument $controlPath}
    } finally {
        Start-Sleep -Milliseconds 125
        $scanner.Dispose()
        $summary=@{run=$runTag;peakVisible=$scanner.Peak;lastVisible=$scanner.Last;samples=$scanner.SampleCount;clean=$clean}
        $summary | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $dir 'window-summary.json') -Encoding UTF8
        if($null -ne $process){$process.Dispose()}
    }
    $expectedPeak=if($script:sawAnchor){1}else{0}
    Confirm-Test ($scanner.Peak -ge $expectedPeak -and $scanner.Peak -le 1 -and $scanner.Last -eq 0 -and $clean) "window peak $($scanner.Peak) and run-only cleanup"
}
