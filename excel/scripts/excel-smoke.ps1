#requires -Version 5.1
<#
Run interactively on Windows with desktop Excel, after build.ps1:
  powershell -NoProfile -STA -File .\scripts\excel-smoke.ps1
  pwsh -NoProfile -STA -File .\scripts\excel-smoke.ps1 -Bridge C:\path\ExcelComBridge.exe -IncludeVba
  pwsh -NoProfile -STA -File .\scripts\excel-smoke.ps1 -IncludeRewind -IncludeStyle

The test creates an isolated, unsaved workbook. Leave that Excel instance alone
until completion. No existing workbook is opened, saved, closed or edited.
-IncludeVba explicitly requests a temporary, arithmetic-only test function.
-IncludeRewind also writes two temporary copies of the new workbook and
opens only those generated copies, read-only, before any VBA testing.
-IncludeStyle checks the read-only style reader on the temporary workbook
and its native SalesChart. Only test setup edits the sample styles.
-IncludeReferences checks multi-area and mixed references, plus exact targeting.
The script never changes macro security or Trust Center settings.
#>
[CmdletBinding()]
param(
    [string]$Bridge = (Join-Path $PSScriptRoot '..\src-tauri\binaries\excel-com-bridge-x86_64-pc-windows-msvc.exe'),
    [switch]$IncludeVba,
    [switch]$IncludePivotChart,
    [switch]$IncludeRewind,
    [switch]$IncludeStyle,
    [switch]$IncludeReferences,
    [ValidateRange(5,120)][int]$TimeoutSeconds = 20
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
. (Join-Path $PSScriptRoot 'anchor-helpers.ps1')
$script:bindingHost=$null
if ($env:OS -ne 'Windows_NT') { throw 'Requires Windows with desktop Excel.' }
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    throw 'Use powershell.exe or pwsh.exe with -STA -File .\scripts\excel-smoke.ps1'
}
$Bridge = (Resolve-Path -LiteralPath $Bridge -ErrorAction Stop).ProviderPath
if (-not ('ExcelSmokeWindow' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class ExcelSmokeWindow {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
}
'@
}

function Assert-Smoke([bool]$Test, [string]$Failure) {
    if (-not $Test) { throw $Failure }
}

function Release-ExcelObject($Value) {
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Value)
    }
}

function Start-ExcelBridge([string]$Mode, [string]$TurnRoot, [string]$CheckpointTurn) {
    $info = [Diagnostics.ProcessStartInfo]::new($Bridge, $Mode)
    $info.UseShellExecute = $false
    $info.CreateNoWindow = $true
    $info.RedirectStandardInput = $true
    $info.RedirectStandardOutput = $true
    $info.StandardOutputEncoding = $utf8
    if ($info.PSObject.Properties['StandardInputEncoding']) { $info.StandardInputEncoding = $utf8 }
    # Pin both processes to this exact XLMAIN. Never rely on foreground focus.
    $info.EnvironmentVariables['EXCEL_SIDECAR_HWND_FILE'] = $targetFile
    $info.EnvironmentVariables['EXCEL_SIDECAR_BINDING_ID']=$script:bindingHost.report.bindingId
    $info.EnvironmentVariables['EXCEL_SIDECAR_WATCH_PIPE'] = '1'
    # Never write to an inherited Sidecar session when running smoke checks.
    $info.EnvironmentVariables.Remove('EXCEL_SIDECAR_REQUIRE_PLAN')
    $info.EnvironmentVariables.Remove('EXCEL_SIDECAR_TURNS')
    $info.EnvironmentVariables.Remove('EXCEL_SIDECAR_CHECKPOINT_TURN')
    if ($TurnRoot) { $info.EnvironmentVariables['EXCEL_SIDECAR_TURNS'] = $TurnRoot }
    if ($CheckpointTurn) { $info.EnvironmentVariables['EXCEL_SIDECAR_CHECKPOINT_TURN'] = $CheckpointTurn }
    return [Diagnostics.Process]::Start($info)
}

function Stop-ExcelBridge($Child, [switch]$RecordFailure) {
    try { Stop-BindingProcess $Child }
    catch {
        $cleanupErrors.Add($_.Exception.Message)
        if (!$RecordFailure) { throw }
    }
}

function Clear-ExcelFinalizers {
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [Runtime.InteropServices.Marshal]::CleanupUnusedObjectsInCurrentContext()
}

function Assert-CleanExcelExit($Owner, [datetime]$Started) {
    $exited = $Owner.WaitForExit(15000)
    try {
        $crashes = @(Get-WinEvent -FilterHashtable @{
            LogName='Application'; ProviderName='Application Error'; Id=1000; StartTime=$Started
        } -ErrorAction Stop)
    } catch {
        if ($_.FullyQualifiedErrorId -notlike 'NoMatchingEventsFound*') { throw }
        $crashes = @()
    }
    foreach ($record in $crashes) {
        $fields = @{}
        $xml = [xml]$record.ToXml()
        foreach ($node in $xml.SelectNodes('//*[local-name()="EventData"]/*[local-name()="Data"]')) {
            $fields[$node.GetAttribute('Name')] = $node.InnerText
        }
        $pidInEvent = $fields['ProcessId']
        if ($pidInEvent -match '^0x[0-9a-f]{1,8}$') { $pidInEvent = [Convert]::ToUInt32($pidInEvent,16) }
        if ($fields['AppName'] -ieq 'EXCEL.EXE' -and "$pidInEvent" -eq [string]$Owner.Id) {
            throw "Excel PID $($Owner.Id) recorded Application Error 1000 ($($fields['ExceptionCode']) in $($fields['ModuleName']), offset $($fields['FaultingOffset']))."
        }
    }
    if (!$exited) { throw "Excel PID $($Owner.Id) did not exit." }
    if ($Owner.ExitCode -ne 0) { throw ('Excel PID {0} exited with 0x{1:X8}.' -f $Owner.Id, $Owner.ExitCode) }
}

function Read-BridgeJson($Child, [int]$TimeoutMs, [string]$Label) {
    $read = $Child.StandardOutput.ReadLineAsync()
    if (-not $read.Wait($TimeoutMs)) { throw "Timed out waiting for $Label after $TimeoutMs ms" }
    $line = $read.GetAwaiter().GetResult()
    if ([string]::IsNullOrWhiteSpace($line)) { throw "Unexpected EOF waiting for $Label" }
    return ($line | ConvertFrom-Json)
}

function Send-BridgeMessage([hashtable]$Message) {
    $line = ConvertTo-Json -InputObject $Message -Compress -Depth 18
    $bytes = $utf8.GetBytes($line + "`n")
    $stream = $mcp.StandardInput.BaseStream
    $stream.Write($bytes, 0, $bytes.Length)
    $stream.Flush()
}

function Invoke-BridgeRequest([string]$Method, [hashtable]$Parameters) {
    $script:requestId++
    Send-BridgeMessage @{ jsonrpc = '2.0'; id = $script:requestId; method = $Method; params = $Parameters }
    $reply = Read-BridgeJson $mcp ($TimeoutSeconds * 1000) $Method
    Assert-Smoke ($reply.id -eq $script:requestId -and $reply.jsonrpc -eq '2.0') 'Mismatched JSON-RPC response'
    if ($reply.PSObject.Properties['error']) { throw "$Method failed. $($reply.error.message)" }
    return $reply.result
}

function Invoke-ExcelTool([string]$Tool, [hashtable]$Parameters = @{}) {
    Assert-Smoke ($books.Count -eq 1 -and [int64]$excel.Hwnd -eq $hwnd -and $book.Name -eq $bookName) 'Test workbook lost exclusive ownership of the target window'
    $response = Invoke-BridgeRequest 'tools/call' @{ name = $Tool; arguments = $Parameters }
    $text = $response.content[0].text
    if ($response.isError) { throw "$Tool failed. $text" }
    return ($text | ConvertFrom-Json)
}

function Test-ReportBatches {
    # A blank section on the disposable report tab; no changes to the raw inputs.
    $written = Invoke-ExcelTool 'batch_write' @{
        sheet = 'Report'
        blocks = @(
            @{ start_cell = 'A50'; values = ,@('Week','Gross','Refund','Net','Rate') },
            @{ start_cell = 'A51'; values = @(@('W01'),@('W02')) },
            @{ start_cell = 'B51'; is_formula = $true; values = @(
                @('=Raw!B2','=B51*0.1','=B51-C51','=IFERROR(C51/B51,0)'),
                @('=Raw!B3','=B52*0.25','=B52-C52','=IFERROR(C52/B52,0)')
            ) }
        )
    }
    Assert-Smoke ($written.blocks.Count -eq 3 -and $written.cells -eq 15) 'Unexpected batch write size'
    $attempt = Invoke-BridgeRequest 'tools/call' @{ name = 'batch_write'; arguments = @{
        sheet = 'Report'; blocks = @(
            @{ start_cell = 'A53'; values = ,@('Should stay empty') },
            @{ start_cell = 'A50'; values = ,@('Should not overwrite') }
        )
    } }
    Assert-Smoke $attempt.isError 'Batch write did not reject an occupied destination.'
    $untouched = Invoke-ExcelTool 'read_range' @{sheet='Report';range='A50:A53'}
    Assert-Smoke ($untouched.values[0][0] -eq 'Week' -and $null -eq $untouched.values[3][0]) 'Batch preflight failed'
    $styles = Invoke-ExcelTool 'batch_format' @{
        sheet = 'Report'
        formats = @(
            @{range='A50:E50';font_bold=$true;bg_color_hex='#344275';font_color_hex='#FFFFFF'},
            @{range='B51:D52';number_format='#,##0.00'},
            @{range='E51:E52';number_format='0.00%';highlight_above=0.2;highlight_color='#FFDDDD'}
        )
    }
    Assert-Smoke ($styles.formatted.Count -eq 3) 'Missing batch format results'
    $rules = $rates = $null
    try {
        $rates = $reportSheet.Range('E51:E52')
        $rules = $rates.FormatConditions
        Assert-Smoke ($rates.NumberFormat -eq '0.00%' -and $rules.Count -eq 1) 'Missing dynamic highlight'
    } finally {
        Release-ExcelObject $rules
        Release-ExcelObject $rates
    }
    [void]$excel.Calculate()
    $null = Invoke-ExcelTool 'worksheet_view' @{sheet='Report';action='goto';cell='G50'}
    $plot = Invoke-ExcelTool 'create_chart' @{
        source_sheet='Report';source_range='A50:E52';dest_sheet='Report';dest_range='G50:Q69'
        chart_name='NetChart';title='Net';chart_type='line';series_names=@('Net')
        series_colors=@('#365ACB');line_width=1.5;legend='none';gridlines=$false;axis_format='#,##0';axis_title='USD'
    }
    $entry = $plot.chart.series[0]
    Assert-Smoke ($plot.bindingsVerified -and $plot.chart.series.Count -eq 1 -and $plot.valueColumns[0] -eq 'D' -and
        $entry.name -eq 'Net' -and $entry.points -eq 2 -and $entry.colorHex -eq '#365ACB' -and
        $entry.lineWidth -eq 1.5 -and $plot.chart.legend -eq 'none') 'Wrong single-series chart or style'
    $check = @{
        sheet='Report';range='A50:E52';formula_columns=@('Gross','Refund','Net','Rate')
        chart_name='NetChart';expected_series=@('Net')
    }
    $verified = Invoke-ExcelTool 'verify_report' $check
    Assert-Smoke ($verified.ok -and $verified.chartVerified -and $verified.formulaCount -eq 8 -and
        $verified.values[1][3] -eq 10800 -and $verified.values[2][3] -eq 18000) 'Report verification failed'
    $check.expected_series = @('Gross')
    $mismatch = Invoke-ExcelTool 'verify_report' $check
    Assert-Smoke (!$mismatch.ok -and !$mismatch.chartVerified -and $mismatch.errors.Count -gt 0) 'Wrong source escaped verification'
    $updated = Invoke-ExcelTool 'modify_chart' @{
        sheet='Report'; chart_name='NetChart'; series_index=1; series_name='Net'; line_width=2.25
    }
    Assert-Smoke ($updated.chart.series[0].lineWidth -eq 2.25) 'Named series width did not change'
    Write-Host 'PASS batch preflight, report formulas, conditional format, single-series bindings and verification'
}

function Invoke-StyleProbe([string]$Tab, [string]$Address, [string]$ObjectName) {
    Assert-Smoke ($books.Count -eq 1 -and [int64]$excel.Hwnd -eq $hwnd -and $book.Name -eq $bookName) 'Style probe lost its test workbook'
    $guard = @{ workbook=$bookName; sheet=$Tab; address=$Address; objectName=$ObjectName }
    $wire = ConvertTo-Json -InputObject $guard -Compress
    $reader = Start-ExcelBridge ('--sample-style ' + [string]($hwnd -band 4294967295L))
    try {
        $stream = $reader.StandardInput.BaseStream
        $payload = $utf8.GetBytes($wire + "`n")
        $stream.Write($payload, 0, $payload.Length)
        $stream.Flush()
        $reader.StandardInput.Close()
        $reply = Read-BridgeJson $reader ($TimeoutSeconds * 1000) 'read-only style sample'
        Assert-Smoke ($reply.ok -eq $true) 'Style reader declined a known selection'
        $json = ConvertTo-Json -InputObject $reply -Depth 8 -Compress
        Assert-Smoke (!$json.Contains($bookName) -and $json -notmatch 'Sales|Region|West|12000|24000|SUM\(') 'Style reader returned workbook contents'
        Assert-Smoke ($reader.WaitForExit(5000) -and !$reader.StandardOutput.ReadToEnd()) 'Unexpected extra style output or process still active'
        return $reply
    } finally { Stop-ExcelBridge $reader }
}

function Assert-SavedCell([string]$Path, [int]$Expected) {
    $copy = $tabs = $raw = $cell = $null
    $isOurCopy = $false
    try {
        Assert-Smoke ($books.Count -eq 1 -and $book.Name -eq $bookName -and !$book.HasVBProject) 'Unexpected workbook or VBA project'
        $file = Get-Item -LiteralPath $Path
        Assert-Smoke ($file.Length -gt 0 -and !($file.Attributes -band [IO.FileAttributes]::ReparsePoint)) 'Missing or invalid test copy'
        $copy = $books.Open($file.FullName, 0, $true) # no link updates, read-only
        $isOurCopy = $copy.FullName -eq $file.FullName -and $copy.Name -ne $bookName
        Assert-Smoke ($isOurCopy -and $copy.ReadOnly -and $books.Count -eq 2) 'Wrong test copy'
        $tabs = $copy.Worksheets
        $raw = $tabs.Item('Raw')
        $cell = $raw.Range('A1')
        Assert-Smoke ($cell.Value2 -eq $Expected) "Wrong Raw!A1 value in $($file.Name)"
    } finally {
        foreach ($item in @($cell,$raw,$tabs)) { Release-ExcelObject $item }
        try { if ($isOurCopy) { [void]$copy.Close($false) } }
        finally { Release-ExcelObject $copy }
    }
}

function Test-TurnSnapshots {
    # No watcher or other MCP process has started yet. These local process
    # variables are also the ones observed by Invoke-ExcelTool in this scope.
    $mcp = $checkpoint = $null
    $base = Join-Path ([IO.Path]::GetTempPath()) ('Excel rewind ' + [guid]::NewGuid().ToString('N'))
    $root = (New-Item -ItemType Directory -Path $base).FullName
    try {
        $turn = (New-Item -ItemType Directory -Path (Join-Path $root '1')).FullName
        [IO.File]::WriteAllText((Join-Path $root 'current.txt'), '1', $utf8)
        Assert-Smoke ($books.Count -eq 1 -and !$book.Path -and !$book.HasVBProject) 'Expected a new, unsaved, macro-free workbook'
        $first.Value2 = 18421 # stand in for an unsaved manual edit
        $mcp = Start-ExcelBridge '--mcp' -TurnRoot $root
        $null = Invoke-BridgeRequest 'initialize' @{
            protocolVersion='2025-06-18'; capabilities=@{}; clientInfo=@{name='rewind-smoke';version='1'}
        }
        Send-BridgeMessage @{ jsonrpc='2.0';method='notifications/initialized' }
        $initial = Invoke-ExcelTool 'read_range' @{sheet='Raw';range='A1'}
        Assert-Smoke ($initial.values[0][0] -eq 18421 -and [IO.Directory]::GetFiles($turn,'before.*').Length -eq 0) 'Read-only call must not create a snapshot'
        foreach ($value in @(28421,38421)) {
            $null = Invoke-ExcelTool 'write_range' @{sheet='Raw';start_cell='A1';values=,@($value)}
            Assert-Smoke ($first.Value2 -eq $value) 'Write did not reach the live test workbook'
        }
        $images = [IO.Directory]::GetFiles($turn,'before.*')
        Assert-Smoke ($images.Length -eq 1 -and [IO.Path]::GetExtension($images[0]) -in @('.xlsx','.xlsm','.xlsb','.xls')) 'Expected exactly one native snapshot'
        $journal = @([IO.File]::ReadAllLines((Join-Path $turn 'journal.jsonl'),$utf8) | ForEach-Object { $_ | ConvertFrom-Json })
        Assert-Smoke ($journal.Count -eq 6) 'Expected three journaled calls'
        for ($i=0; $i -lt 6; $i++) {
            $entry = $journal[$i]
            $verb = if ($i -lt 2) { 'read_range' } else { 'write_range' }
            $phase = if ($i % 2) { 'succeeded' } else { 'started' }
            Assert-Smoke ($entry.seq -eq ($i+1) -and $entry.callSeq -eq ($i+1-($i%2)) -and
                $entry.phase -eq $phase -and $entry.tool -eq $verb -and $entry.mutating -eq ($i -ge 2) -and
                $entry.sheet -eq 'Raw' -and $entry.range -eq 'A1') 'Unexpected journal ordering, operation or scope'
        }
        $stem = Join-Path $root 'safety'
        $checkpoint = Start-ExcelBridge ('--checkpoint "' + $stem + '"') -CheckpointTurn $turn
        $reply = Read-BridgeJson $checkpoint ($TimeoutSeconds*1000) 'pre-rewind checkpoint'
        if ($reply.PSObject.Properties['error']) { throw $reply.error }
        $safe = $stem + [IO.Path]::GetExtension($images[0])
        Assert-Smoke ($reply.path -eq $safe -and !$book.Path -and $book.Name -eq $bookName) 'Checkpoint changed the source or returned an unexpected path'
        Assert-SavedCell $images[0] 18421
        Assert-SavedCell $safe 38421
        [void]$book.Activate()
        Assert-Smoke ($books.Count -eq 1 -and !$book.Path -and $first.Value2 -eq 38421) 'Rewind verification modified the source'
        [void]$first.ClearContents()
        [void]$first.Select()
        Write-Host 'PASS live unsaved baseline, two writes, one snapshot, journal order and pre-rewind checkpoint'
    } finally {
        try { Stop-ExcelBridge $checkpoint }
        finally {
            try { Stop-ExcelBridge $mcp }
            finally { [IO.Directory]::Delete($root,$true) }
        }
    }
}

function Wait-Selection([string]$Address, [int]$BudgetMs) {
    $timer = [Diagnostics.Stopwatch]::StartNew()
    $last = 'no event'
    while ($timer.ElapsedMilliseconds -lt $BudgetMs) {
        $left = [math]::Max(1, [int]($BudgetMs - $timer.ElapsedMilliseconds))
        $message = Read-BridgeJson $watch $left "selection $Address ($last)"
        if ($message.event -eq 'selection_changed') {
            Assert-Smoke ($message.targetHwnd -eq [string]($hwnd -band 4294967295L)) 'Watch is not observing the test window'
            Assert-Smoke ($message.workbook -eq $bookName -and $message.sheet -eq 'Raw') 'Watch attached to the wrong sheet'
            if ($message.address -eq $Address) { return $message }
            $last = $message.address
        } else { $last = $message.message }
    }
    throw "Missing selection $Address. Last event $last"
}

$utf8 = [Text.UTF8Encoding]::new($false)
function Wait-ExcelObject([string]$Kind,[string]$Name) {
    $timer = [Diagnostics.Stopwatch]::StartNew()
    while ($timer.ElapsedMilliseconds -lt 8000) {
        $message = Read-BridgeJson $watch ([Math]::Max(1, [int](8000 - $timer.ElapsedMilliseconds))) "watch $Kind $Name"
        if ($message.event -ne 'selection_changed' -or !$message.object) { continue }
        if ($message.object.kind -eq $Kind -and $message.object.name -eq $Name) {
            Assert-Smoke ($message.workbook -eq $bookName) 'Watcher followed a different workbook'
            return $message.object
        }
    }
    throw "Object not detected $Kind $Name"
}
$reportSheet = $objects = $frame = $null
$script:requestId = 0
$excel = $books = $book = $sheets = $sheet = $mcp = $watch = $null
$sample = $first = $amount = $font = $interior = $names = $defined = $null
$owned = $false
$owner = $bindingProcess = $null
$targetFile = [IO.Path]::GetTempFileName()
$cleanupErrors = [Collections.Generic.List[string]]::new()
try {
    $existing = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $started = Get-Date
    $excel = New-Object -ComObject Excel.Application
    [uint32]$excelPid = 0
    [void][ExcelSmokeWindow]::GetWindowThreadProcessId([IntPtr]([int64]$excel.Hwnd), [ref]$excelPid)
    Assert-Smoke ($excelPid -gt 0 -and $existing -notcontains $excelPid) 'No fresh Excel process. Refusing to use an existing instance.'
    $owner = Get-Process -Id $excelPid
    $books = $excel.Workbooks
    Assert-Smoke ($owner.ProcessName -eq 'EXCEL' -and $books.Count -eq 0) 'An isolated Excel instance with no existing workbooks is required.'
    $owned = $true
    $null = $owner.Handle # retain an exit-code handle before Excel can terminate
    $book = $books.Add(-4167) # xlWBATWorksheet
    $bookName = $book.Name
    $sheets = $book.Worksheets
    $sheet = $sheets.Item(1)
    $sheet.Name = 'Raw'
    $excel.Visible = $true
    $hwnd = [int64]$excel.Hwnd
    $binding = [string]($hwnd -band 4294967295L)
    if ($IncludeRewind) { $binding += "`n" + $bookName }
    [IO.File]::WriteAllText($targetFile, $binding, $utf8)
    $bindingProcess = Start-BindingProcess $Bridge ('--anchor ' + [string]($hwnd -band 4294967295L))
    $script:bindingHost = Read-SmokeBinding $bindingProcess $hwnd $excelPid $bookName
    $first = $sheet.Range('A1')
    $sample = $sheet.Range('A2:B3')
    [void]$first.Select()
    if ($IncludeRewind) { Test-TurnSnapshots }

    $mcp = Start-ExcelBridge '--mcp'
    $hello = Invoke-BridgeRequest 'initialize' @{
        protocolVersion = '2025-06-18'; capabilities = @{}; clientInfo = @{ name = 'excel-smoke'; version = '1' }
    }
    Assert-Smoke ($hello.serverInfo.name -eq 'excel-live' -and $hello.serverInfo.version -eq '0.7.4') 'Unexpected server'
    Send-BridgeMessage @{ jsonrpc = '2.0'; method = 'notifications/initialized' }
    $context = Invoke-ExcelTool 'get_active_context'
    Assert-Smoke ($context.selection.targetHwnd -eq [string]($hwnd -band 4294967295L)) 'MCP is not bound to the test window'
    Assert-Smoke ($context.workbook -eq $bookName -and $context.sheet -eq 'Raw' -and $context.selection.address -eq 'A1') 'Wrong Excel context'
    $east = [string][char]0x534e + [char]0x4e1c
    $null = Invoke-ExcelTool 'write_range' @{
        sheet = 'Raw'; start_cell = 'A1'; values = @(@('Region','Sales'), @($east,12000), @('West',24000)); is_formula = $false
    }
    $initialAudit = Invoke-ExcelTool 'diagnose_workbook'
    Assert-Smoke ($initialAudit.formulaCount -eq 0 -and $initialAudit.failures.Count -eq 0) ('Partial clean worksheet diagnosis: ' + ($initialAudit.failures | ConvertTo-Json -Depth 5))
    $watch = Start-ExcelBridge '--watch'
    $null = Wait-Selection 'A1' ($TimeoutSeconds * 1000)
    # A fresh selection must arrive before the 2.5 s recovery heartbeat.
    $elapsed = [Diagnostics.Stopwatch]::StartNew()
    [void]$sample.Select()
    $event = Wait-Selection 'A2:B3' 1900
    Assert-Smoke ($elapsed.ElapsedMilliseconds -lt 2200 -and $event.rows -eq 2 -and $event.cols -eq 2 -and
        $event.preview[0][0] -eq $east -and $event.preview[1][1] -eq '24000') 'Bad native selection event or preview'
    Write-Host "PASS watch, selection and Unicode preview ($($elapsed.ElapsedMilliseconds) ms)"
    $null = Invoke-ExcelTool 'write_range' @{
        sheet = 'Raw'; start_cell = 'D1'; values = @(@('=SUM(B2:B3)'), @('=1/0')); is_formula = $true
    }
    [void]$excel.Calculate()
    $data = Invoke-ExcelTool 'read_range' @{ sheet = 'Raw'; range = 'A1:D3' }
    Assert-Smoke ($data.values[1][0] -eq $east -and $data.values[0][3] -eq 36000 -and
        $data.formulas[0][3] -eq '=SUM(B2:B3)') 'Value2 or Formula round-trip failed'
    $null = Invoke-ExcelTool 'format_range' @{
        sheet = 'Raw'; range = 'B2:B3'; bg_color_hex = '#123456'; font_bold = $true; number_format = '#,##0.00'
    }
    $amount = $sheet.Range('B2:B3')
    $font = $amount.Font
    $interior = $amount.Interior
    Assert-Smoke ($font.Bold -and $interior.Color -eq 0x563412 -and $amount.NumberFormat -eq '#,##0.00') 'Excel did not apply the expected format'
    Write-Host 'PASS values, formulas and formatting'
    if ($IncludeStyle) {
        $null = Invoke-ExcelTool 'format_range' @{
            sheet='Raw'; range='A1:B1'; font_size=13; font_bold=$true
            bg_color_hex='#0F5D52'; font_color_hex='#FFFFFF'; horizontal_align='center'
        }
        # The blank column C separates Raw!A1:B3 from the formula test.
        [void]$first.Select()
        $rangeStyle = Invoke-StyleProbe -Tab 'Raw' -Address 'A1' -ObjectName ''
        Assert-Smoke ($rangeStyle.kind -eq 'range' -and $rangeStyle.rows -eq 3 -and $rangeStyle.cols -eq 2 -and
            $rangeStyle.sampled -eq 6 -and $rangeStyle.suggested.headerColor -eq '#0F5D52' -and
            $rangeStyle.suggested.headerTextColor -eq '#FFFFFF' -and $rangeStyle.suggested.headerSize -eq 13 -and
            $rangeStyle.suggested.headerBold -and $rangeStyle.suggested.amountDecimals -eq 2) 'Wrong active region style'
        $afterSample = Invoke-ExcelTool 'get_active_context'
        $afterData = Invoke-ExcelTool 'read_range' @{sheet='Raw'; range='A1:D3'}
        Assert-Smoke ($afterSample.selection.address -eq 'A1' -and $afterData.values[1][1] -eq 12000 -and
            $afterData.formulas[0][3] -eq '=SUM(B2:B3)' -and !$book.Path) 'Range probe disturbed the workbook'
        Write-Host 'PASS read-only style sample of the active region'
    }

    $null = Invoke-ExcelTool 'manage_sheet' @{ action = 'duplicate'; sheet_name = 'Raw'; target_sheet = 'Backup' }
    $null = Invoke-ExcelTool 'manage_sheet' @{ action = 'create'; sheet_name = 'Summary' }
    $null = Invoke-ExcelTool 'manage_sheet' @{ action = 'rename'; sheet_name = 'Summary'; target_sheet = 'Report' }
    $moved = Invoke-ExcelTool 'manage_sheet' @{ action = 'move'; sheet_name = 'Report'; target_sheet = 'Raw' }
    $backup = Invoke-ExcelTool 'read_range' @{ sheet = 'Backup'; range = 'B2' }
    Assert-Smoke ($moved.index -eq 1 -and $sheets.Count -eq 3 -and $backup.values[0][0] -eq 12000) 'Sheet edits or backup failed'
    $null = Invoke-ExcelTool 'write_range' @{ sheet = 'Report'; start_cell = 'D1'; values = ,@('=Raw!B2'); is_formula = $true }
    $names = $book.Names
    $defined = $names.Add('SmokeSales','=Raw!$B$2:$B$3')
    $null = Invoke-ExcelTool 'create_pivot_or_table' @{
        source_sheet = 'Raw'; source_range = 'A1:B3'; dest_sheet = 'Raw'; dest_cell = 'A1'; table_name = 'SmokeTable'
    }
    $null = Invoke-ExcelTool 'create_pivot_or_table' @{
        source_sheet = 'Raw'; source_range = 'A1:B3'; dest_sheet = 'Report'; dest_cell = 'A1'; table_name = 'SmokePivot'
        kind = 'pivot'; row_field = 'Region'; value_field = 'Sales'
    }
    $structure = Invoke-ExcelTool 'inspect_workbook_structure'
    $report = $structure.sheets | Where-Object { $_.name -eq 'Report' }
    $raw = $structure.sheets | Where-Object { $_.name -eq 'Raw' }
    Assert-Smoke ($raw.tables[0].name -eq 'SmokeTable' -and $report.pivots[0].name -eq 'SmokePivot' -and
        $structure.names.name -contains 'SmokeSales') 'Missing table, pivot or named range in structure'
    Assert-Smoke ($report.dependencies.from -contains 'Raw') 'Missing cross-sheet dependency Raw -> Report'
    $null = Invoke-ExcelTool 'worksheet_view' @{sheet='Report';action='goto';cell='F2'}
    $chart = Invoke-ExcelTool 'create_chart' @{
        source_sheet = 'Raw'; source_range = 'A1:B3'; dest_sheet = 'Report'; dest_range = 'F2:O20'
        chart_name = 'SalesChart'; title = 'Sales'; chart_type = 'column'
    }
    $charts = Invoke-ExcelTool 'list_charts' @{sheet = 'Report'}
    Assert-Smoke ($chart.chart.typeId -eq 51 -and $charts.charts[0].name -eq 'SalesChart' -and
        $charts.charts[0].series.Count -eq 1 -and $charts.charts[0].series[0].points -eq 2) 'Unexpected chart binding'
    Write-Host 'PASS native chart creation and inspection'
    $reportSheet = $sheets.Item('Report')
    if ($IncludeStyle) {
        $styledChart = Invoke-ExcelTool 'modify_chart' @{
            sheet='Report'; chart_name='SalesChart'; expected_workbook=$bookName
            series_index=1; series_name=$chart.chart.series[0].name; series_color_hex='#365ACB'
        }
    }
    $null = Invoke-ExcelTool 'worksheet_view' @{sheet='Report';action='goto';cell='F2'}
    try {
        $objects = $reportSheet.ChartObjects()
        $frame = $objects.Item('SalesChart')
        [void]$frame.Select($true)
    } finally {
        Release-ExcelObject $frame
        Release-ExcelObject $objects
        $frame = $objects = $null
    }
    $watchedChart = Wait-ExcelObject 'chart' 'SalesChart'
    Assert-Smoke ($watchedChart.title -eq 'Sales' -and $watchedChart.chartType -eq 51 -and
        $watchedChart.seriesCount -eq 1 -and $watchedChart.series[0].points -gt 0) 'Read-only watcher missed native chart metadata'
    $currentChart = Invoke-ExcelTool 'get_active_context'
    Assert-Smoke ($currentChart.sheet -eq 'Report' -and $currentChart.selection.object.kind -eq 'chart' -and
        $currentChart.selection.object.name -eq 'SalesChart' -and
        $currentChart.selection.object.id -eq $watchedChart.id -and
        $currentChart.selection.object.series[0].formula -eq $watchedChart.series[0].formula) 'Context and watcher disagree on selected chart identity'
    if ($IncludeStyle) {
        $chartStyle = Invoke-StyleProbe -Tab 'Report' -Address '' -ObjectName 'SalesChart'
        Assert-Smoke ($chartStyle.kind -eq 'chart' -and $chartStyle.sampled -eq 1 -and
            $chartStyle.suggested.primaryColor -eq '#365ACB') 'Wrong chart sample'
        $afterSample = Invoke-ExcelTool 'get_active_context'
        $afterChart = Invoke-ExcelTool 'describe_chart' @{sheet='Report';chart_name='SalesChart'}
        Assert-Smoke ($afterSample.selection.object.name -eq 'SalesChart' -and $afterChart.chart.title -eq 'Sales' -and
            $afterChart.chart.series[0].colorHex -eq '#365ACB' -and
            $afterChart.chart.series[0].formula -eq $styledChart.chart.series[0].formula -and !$book.Path) 'Chart probe disturbed the workbook'
        Write-Host 'PASS read-only sample of a selected native chart'
    }
    $changed = Invoke-ExcelTool 'modify_chart' @{
        sheet = 'Report'; chart_name = 'SalesChart'; expected_workbook = $bookName
        title = 'Revised sales'; chart_type = 'line'; legend = 'bottom'
    }
    Assert-Smoke ($changed.chart.typeId -eq 4 -and $changed.chart.title -eq 'Revised sales') 'In-place chart change failed'
    $chartAgain = Invoke-ExcelTool 'list_charts' @{sheet='Report'}
    Assert-Smoke ($chartAgain.charts.Count -eq 1) 'Editing created another chart'
    $null = Invoke-ExcelTool 'worksheet_view' @{sheet='Report';action='goto';cell='A2'}
    Wait-ExcelObject 'pivotTable' 'SmokePivot'
    $pt = Invoke-ExcelTool 'modify_pivot' @{sheet='Report';pivot_name='SmokePivot';action='layout';row_grand=$true;layout='tabular'}
    Assert-Smoke ($pt.pivot.rowGrand -eq $true) 'Pivot layout edit failed'
    $null = Invoke-ExcelTool 'worksheet_view' @{sheet='Raw';action='goto';cell='B2'}
    Wait-ExcelObject 'table' 'SmokeTable'
    $c = Invoke-ExcelTool 'inspect_range' @{sheet='Raw';range='B2'}
    Assert-Smoke ($c.object.name -eq 'SmokeTable' -and $c.first.value -eq 12000) 'Wrong table or sample'
    $null = Invoke-ExcelTool 'worksheet_view' @{sheet='Report';action='goto';cell='A2'}
    Write-Host 'PASS chart, pivot and table selection and in-place editing'
    if ($IncludePivotChart) {
        $pc = Invoke-ExcelTool 'create_chart' @{
            source_sheet = 'Report'; pivot_name = 'SmokePivot'; dest_sheet = 'Report'; dest_range = 'F23:O41'
            chart_name = 'SalesPivotChart'; title = 'Sales by region'; chart_type = 'bar'
        }
        Assert-Smoke ($pc.chart.pivot -eq 'SmokePivot') 'Missing native PivotChart binding'
        Write-Host 'PASS native PivotChart binding'
    }
    Test-ReportBatches
    if ($IncludeReferences) {
        . (Join-Path $PSScriptRoot 'reference-checks.ps1')
        Test-MixedReferences
    }
    Set-SmokeHiddenSpan $sheet 'C:C' $true
    $null = Invoke-ExcelTool 'write_range' @{
        sheet = 'Raw'; start_cell = 'E1'; values = @(@('=2+2'), @('=3+3'), @('=4+4')); is_formula = $true
    }
    $null = Invoke-ExcelTool 'write_range' @{ sheet = 'Raw'; start_cell = 'E2'; values = ,@(77); is_formula = $false }
    $diagnosis = Invoke-ExcelTool 'diagnose_workbook' @{ sheet = 'Raw' }
    $fault = $diagnosis.findings | Where-Object { $_.kind -eq 'cell_error' -and $_.address -eq 'D2' }
    Assert-Smoke ($fault.detail.error -eq '#DIV/0!') 'Missing deliberate formula error at Raw!D2'
    Assert-Smoke ($diagnosis.findings.kind -contains 'possible_hardcoded_override' -and
        $diagnosis.findings.kind -contains 'hidden_columns') 'Missing override risk or hidden column'
    Write-Host 'PASS worksheet management, table, pivot, structure and formula diagnostics'

    if ($IncludeVba) {
        $before = Invoke-ExcelTool 'vba_list_modules'
        Assert-Smoke ($before.status -eq 'no_project' -or $before.modules.name -notcontains 'SmokeMath') 'Refusing to replace an existing module'
        $source = @'
Option Explicit
Public Function SmokeAdd(ByVal x As Double) As Double
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    SmokeAdd = x + 2
    Application.ScreenUpdating = True
    Exit Function
ErrHandler:
    Application.ScreenUpdating = True
    Err.Raise vbObjectError + 2, "SmokeAdd"
End Function
'@
        $created = Invoke-ExcelTool 'vba_upsert_module' @{ module_name = 'SmokeMath'; module_type = 'standard'; code = $source }
        $after = Invoke-ExcelTool 'vba_list_modules'
        Assert-Smoke ($created.created -and $after.modules.name -contains 'SmokeMath') 'VBA module did not appear'
        $run = Invoke-ExcelTool 'vba_run_macro' @{ macro_name = 'SmokeMath.SmokeAdd'; args = @(40) }
        Assert-Smoke ($run.executed -and $run.result -eq 42) 'Wrong result from temporary VBA function'
        Write-Host 'PASS opt-in VBA read, create and run'
    } else { Write-Host 'SKIP VBA. Supply -IncludeVba to test the temporary function.' }
} finally {
    foreach ($child in @($watch, $mcp)) { Stop-ExcelBridge $child -RecordFailure }
    if ($null -ne $bindingProcess) {
        try {
            $bindingId = if ($script:bindingHost) { $script:bindingHost.report.bindingId } else { '' }
            Stop-BindingProcess $bindingProcess $bindingId
        } catch { $cleanupErrors.Add($_.Exception.Message) }
    }
    foreach ($obj in @($frame,$objects,$reportSheet,$defined,$names,$interior,$font,$amount,$sample,$first,$sheet,$sheets)) {
        try { Release-ExcelObject $obj } catch { $cleanupErrors.Add($_.Exception.Message) }
    }
    $obj = $frame = $objects = $reportSheet = $defined = $names = $interior = $font = $amount = $sample = $first = $sheet = $sheets = $null

    if ($owned -and !$cleanupErrors.Count) {
        try {
            Clear-ExcelFinalizers
            if ($null -ne $book) { [void]$book.Close($false) }
            Assert-Smoke ($books.Count -eq 0) 'Unexpected workbook opened during test. Left that Excel instance running.'
        } catch { $cleanupErrors.Add($_.Exception.Message) }
    }
    foreach ($obj in @($book,$books)) {
        try { Release-ExcelObject $obj } catch { $cleanupErrors.Add($_.Exception.Message) }
    }
    $obj = $book = $books = $null

    $quitAttempted = $false
    if ($owned -and !$cleanupErrors.Count) {
        try {
            Clear-ExcelFinalizers
            $quitAttempted = $true
            [void]$excel.Quit()
        } catch { $cleanupErrors.Add($_.Exception.Message) }
    }
    try {
        Release-ExcelObject $excel
        $excel = $null
        Clear-ExcelFinalizers
    } catch { $cleanupErrors.Add($_.Exception.Message) }
    if ($quitAttempted) {
        try { Assert-CleanExcelExit $owner $started } catch { $cleanupErrors.Add($_.Exception.Message) }
    } elseif ($owned) {
        $cleanupErrors.Add("Excel PID $excelPid was left running because its cleanup preconditions failed.")
    }
    if ($null -ne $owner) { $owner.Dispose() }
    [IO.File]::Delete($targetFile)
    if ($cleanupErrors.Count) { Write-Warning ($cleanupErrors -join ' / ') }
}
if ($cleanupErrors.Count) { throw 'Smoke cleanup failed.' }
Write-Host 'PASS bridge cleanup, ROT revocation and clean exit of the isolated Excel process'
