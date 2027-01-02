#requires -Version 5.1
# Windows desktop Excel. Example from the unpacked folder:
# powershell -NoProfile -File .\scripts\import-smoke.ps1 -Sample .\examples\CBT_Live_Raw.xlsx -Bridge .\bin\ExcelComBridge.exe
# Uses only a verified working copy. Keep the new Excel window open and
# untouched during this test. Leaves the copy visible, with changes unsaved.
# This exercises MCP directly. It cannot measure model turns or Claude prompts.
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$Sample,
    [string]$Bridge = (Join-Path $PSScriptRoot '..\artifacts\ExcelComBridge.exe'),
    [switch]$ImportOnly
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if ($env:OS -ne 'Windows_NT') { throw 'Windows desktop Excel required.' }
$Bridge = (Resolve-Path -LiteralPath $Bridge).ProviderPath
$file = Get-Item -LiteralPath $Sample
$hash = (Get-FileHash -Algorithm SHA256 -LiteralPath $file.FullName).Hash
$isRaw = $hash -eq '7AB8D22CFA9C8117005CD7DA9E43EA27ED5944212D1DDF4A8BA80BD8FEA7DF24'
if (!$isRaw -and $hash -ne 'FC7BE3D440427B71A3B0F01438F86CBFFED7459C30DF3898293667E318CACB57') {
    throw 'This smoke test only opens an unchanged copy of the supplied .xlsx fixture.'
}
$root = Join-Path ([IO.Path]::GetTempPath()) ('Excel Live QA ' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $root
$name = if ($isRaw) { 'CBT_Live_Raw.xlsx' } else { 'CBT_Live_Lab.xlsx' }
$copy = Join-Path $root $name
[IO.File]::Copy($file.FullName, $copy, $false)
if ((Get-FileHash -Algorithm SHA256 -LiteralPath $copy).Hash -ne $hash) { throw 'Fixture verification failed.' }
$utf8 = [Text.UTF8Encoding]::new($false)
$target = Join-Path $root 'target.txt'
$turn = Join-Path $root '1'
$script:callCount = 0
$script:bindingHost=$null
$script:bindingId=$null

function Start-FixtureBridge([string]$Mode) {
    $info = [Diagnostics.ProcessStartInfo]::new($Bridge,$Mode)
    $info.UseShellExecute = $false
    $info.CreateNoWindow = $true
    $info.RedirectStandardInput = $true
    $info.RedirectStandardOutput = $true
    $info.StandardOutputEncoding = $utf8
    $info.EnvironmentVariables.Remove('EXCEL_SIDECAR_CHECKPOINT_TURN')
    $info.EnvironmentVariables['EXCEL_SIDECAR_HWND_FILE'] = $target
    if ($script:bindingId) { $info.EnvironmentVariables['EXCEL_SIDECAR_BINDING_ID']=$script:bindingId }
    $info.EnvironmentVariables['EXCEL_SIDECAR_TURNS'] = $root
    return [Diagnostics.Process]::Start($info)
}
function Send-FixturePacket($Child,[hashtable]$Packet) {
    $stream = $Child.StandardInput.BaseStream
    $wire = ConvertTo-Json -InputObject $Packet -Depth 15 -Compress
    $bytes = $utf8.GetBytes($wire + [char]10)
    $stream.Write($bytes,0,$bytes.Length)
    $stream.Flush()
}
function Read-FixturePacket($Child) {
    $line = $Child.StandardOutput.ReadLineAsync()
    if (!$line.Wait(120000)) { throw 'No response from the Excel bridge within 120 seconds.' }
    $json = $line.GetAwaiter().GetResult()
    if (!$json) { throw 'Excel bridge closed unexpectedly.' }
    $packet = $json | ConvertFrom-Json
    if ($packet.PSObject.Properties['error']) { throw ($packet.error | ConvertTo-Json -Compress) }
    return $packet
}
function Stop-FixtureBridge($Child) {
    try {
        $Child.StandardInput.Close()
        if (!$Child.WaitForExit(5000)) {
            $Child.Kill()
            throw 'The test bridge failed to stop. Excel was left open.'
        }
        if ($Child.ExitCode -ne 0) { Write-Warning "Bridge exited with $($Child.ExitCode)." }
    } finally { $Child.Dispose() }
}
function Get-FixtureDiagnosis($Previous) {
    $mode = if ($Previous) { '--retry-diagnosis ' + [long]$Previous.targetHwnd } else { '--import-anchor "' + $copy + '"' }
    $child = Start-FixtureBridge $mode
    try {
        if ($Previous) { Send-FixturePacket $child @{ path=$copy; excelPid=[int]$Previous.excelPid } }
        do {
            $msg = Read-FixturePacket $child
            $progress = $msg.PSObject.Properties['progress']
            if ($progress) { Write-Host $msg.progress }
        } while ($progress)
        if ($msg.path -ne $copy -or $msg.name -ne $name -or [long]$msg.targetHwnd -le 0 -or $msg.excelPid -le 0) {
            throw 'Wrong working copy or invalid Excel window.'
        }
        if ($Previous -and ($Previous.targetHwnd -ne $msg.targetHwnd -or $Previous.excelPid -ne $msg.excelPid)) {
            throw 'Retry switched Excel windows or processes.'
        }
        if ($msg.partial -or $msg.failures.Count -gt 0) { throw "Partial diagnosis: $($msg.failures | ConvertTo-Json -Depth 5)" }
        if (!$Previous) {
            if ($msg.event -ne 'anchored' -or !$msg.bindingId) { throw 'Import did not bind the test copy.' }
            $script:bindingHost=$child
            $script:bindingId=$msg.bindingId
            return $msg
        }
        if (!$child.WaitForExit(5000) -or $child.ExitCode -ne 0) { throw 'Diagnosis failed to exit cleanly.' }
        return $msg
    } finally { if ($child -ne $script:bindingHost) { Stop-FixtureBridge $child } }
}
function Invoke-FixtureTool([string]$Tool,[hashtable]$Parameters) {
    $script:callCount++
    Send-FixturePacket $mcp @{jsonrpc='2.0'; id=$script:callCount; method='tools/call'; params=@{name=$Tool; arguments=$Parameters}}
    $packet = Read-FixturePacket $mcp
    if ($packet.id -ne $script:callCount) { throw "Unexpected packet during $Tool" }
    if ($packet.result.isError) { throw "$Tool failed. $($packet.result.content[0].text)" }
    Write-Host "PASS $script:callCount $Tool"
    return ($packet.result.content[0].text | ConvertFrom-Json)
}
function Test-WeeklyReport($Imported) {
    $null = New-Item -ItemType Directory -Path $turn
    [IO.File]::WriteAllText((Join-Path $root 'current.txt'),'1',$utf8)
    [IO.File]::WriteAllText($target,([string]$Imported.targetHwnd + [char]10 + $name),$utf8)
    $mcp = Start-FixtureBridge '--mcp'
    try {
        Send-FixturePacket $mcp @{ jsonrpc='2.0'; id=0; method='initialize'; params=@{
            protocolVersion='2025-06-18'; capabilities=@{}; clientInfo=@{name='weekly-smoke';version='1'}
        }}
        $hello = Read-FixturePacket $mcp
        if ($hello.result.serverInfo.version -ne '0.8.0') { throw 'Use the v0.8.0 bridge.' }
        Send-FixturePacket $mcp @{jsonrpc='2.0';method='notifications/initialized'}
        $context = Invoke-FixtureTool 'get_active_context' @{}
        if ($context.workbook -ne $name -or $context.sheet -ne 'Raw' -or $context.sheets.Count -ne 1 -or
            $context.selection.targetHwnd -ne $Imported.targetHwnd) { throw 'Wrong fixture context.' }
        $null = Invoke-FixtureTool 'manage_sheet' @{action='create';sheet_name='周报'}
        $weeks = @(foreach ($i in 1..12) { ,@(('W{0:00}' -f $i)) })
        $formulas = @(foreach ($r in 2..13) {
            ,@(
                ('=SUMIF(Raw!$C$2:$C$145,$A{0},Raw!$K$2:$K$145)' -f $r),
                ('=SUMIF(Raw!$C$2:$C$145,$A{0},Raw!$L$2:$L$145)' -f $r),
                ('=B{0}-C{0}' -f $r), ('=IFERROR(C{0}/B{0},0)' -f $r)
            )
        })
        $written = Invoke-FixtureTool 'batch_write' @{sheet='周报';blocks=@(
            @{start_cell='A1';values=,@('周次','支付额','退款额','净成交额','退款率')},
            @{start_cell='A2';values=$weeks},
            @{start_cell='B2';values=$formulas;is_formula=$true}
        )}
        if ($written.cells -ne 65) { throw 'Expected 65 report cells.' }
        $null = Invoke-FixtureTool 'batch_format' @{sheet='周报';formats=@(
            @{range='A1:E1';font_bold=$true;bg_color_hex='#293550';font_color_hex='#FFFFFF';font_size=11},
            @{range='B2:D13';number_format='"$"#,##0.00'},
            @{range='E2:E13';number_format='0.00%';highlight_above=0.1;highlight_color='#FFE0C2'},
            @{range='A1:E13';autofit='columns'}
        )}
        $plot = Invoke-FixtureTool 'create_chart' @{
            source_sheet='周报';source_range='A1:E13';dest_sheet='周报';dest_range='G2:Q20'
            chart_name='WeeklyNet';chart_type='line';title='每周净成交额';series_names=@('净成交额')
            series_colors=@('#365ACB');line_width=1.5;legend='none';axis_title='USD';axis_format='"$"#,##0'
        }
        if (!$plot.bindingsVerified -or $plot.valueColumns.Count -ne 1 -or $plot.valueColumns[0] -ne 'D') {
            throw 'Expected a single native series bound to column D.'
        }
        $check = Invoke-FixtureTool 'verify_report' @{
            sheet='周报';range='A1:E13';chart_name='WeeklyNet';expected_series=@('净成交额')
            formula_columns=@('支付额','退款额','净成交额','退款率')
        }
        if (!$check.ok -or !$check.chartVerified -or $check.formulaCount -ne 48 -or
            $check.chart.series.Count -ne 1 -or $check.chart.series[0].points -ne 12 -or
            $check.chart.series[0].lineWidth -ne 1.5 -or $check.chart.series[0].colorHex -ne '#365ACB') {
            throw "Unexpected formula or chart results: $($check.errors -join ', ')"
        }
        # Totals independently computed in cents from all 144 records of the exact SHA-256 fixture.
        $gross = @(2676326,2596576,2559653,2951535,2607189,2791443,2754261,2893357,2951942,3016880,3006278,2890472)
        $refund = @(178945,97267,131535,122579,79635,119182,90367,95771,677111,175005,132213,81835)
        for ($i=0;$i -lt 12;$i++) {
            $row = $check.values[$i+1]
            if ($row[0] -ne $weeks[$i][0] -or [Math]::Round($row[1]*100) -ne $gross[$i] -or
                [Math]::Round($row[2]*100) -ne $refund[$i] -or [Math]::Round($row[3]*100) -ne ($gross[$i]-$refund[$i]) -or
                [Math]::Abs($row[4]-($refund[$i]/$gross[$i])) -gt 0.0000001) { throw "Weekly mismatch at $($weeks[$i][0])" }
        }
        $journal = @(Get-Content -LiteralPath (Join-Path $turn 'journal.jsonl') -Encoding utf8 | ForEach-Object { $_ | ConvertFrom-Json })
        if ($journal.Count -ne 12 -or @($journal | Where-Object { $_.phase -eq 'succeeded' }).Count -ne 6 -or
            !(Test-Path -LiteralPath (Join-Path $turn 'before.xlsx'))) { throw 'Missing operation pairs or turn snapshot.' }
        Write-Host 'PASS 6 direct MCP calls, 12 weeks, 48 formulas, W09 = $29,519.42 / $6,771.11 / $22,748.31 / 22.94%, one 12-point Net series.'
        Write-Host 'This direct bridge check does not exercise Claude permission prompts.'
    } finally { Stop-FixtureBridge $mcp }
}
try {
    Write-Host "Opening a copy at $copy"
    $reply = Get-FixtureDiagnosis $null
    if ($isRaw) {
        if ($reply.sheets -ne 1 -or $reply.tables -or $reply.charts -or $reply.pivots -or $reply.formulas) {
            throw 'Expected a single complete raw sheet without derived objects.'
        }
        if (!$ImportOnly) { Test-WeeklyReport $reply }
        $retry = Get-FixtureDiagnosis $reply
        if (!$ImportOnly -and ($retry.sheets -ne 2 -or $retry.charts -ne 1 -or $retry.formulas -ne 48)) {
            throw 'Retry did not see the unsaved report in the original test window.'
        }
        Write-Host 'PASS Raw copy import and in-place retry. Close the test copy in Excel when done.'
    } else {
        if ($reply.sheets -ne 11 -or $reply.tables -ne 4 -or $reply.charts -ne 2 -or $reply.pivots -ne 1 -or
            $reply.formulas -ne 10311 -or $reply.issues -lt 1) { throw "Unexpected diagnostic coverage: $($reply | ConvertTo-Json -Depth 5)" }
        Write-Host 'PASS import, object counts and local diagnosis. Close the test copy in Excel when done.'
    }
} finally {
    if ($script:bindingHost) { Stop-FixtureBridge $script:bindingHost }
    if ((Get-FileHash -Algorithm SHA256 -LiteralPath $file.FullName).Hash -ne $hash) { throw 'Unexpected change to the original!' }
}
