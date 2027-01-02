#requires -Version 5.1
# Interactive Windows desktop Excel only. The original, hash-verified sample is copied
# to a private temporary directory and is never opened. Leave the new Excel window
# alone during the test. The unsaved result is left open for visual inspection.
# This script drives the MCP protocol directly. UI and Claude approvals are not measured.
[CmdletBinding()]
param(
    [string]$Sample=(Join-Path $PSScriptRoot '..\examples\CBT_Live_Raw.xlsx'),
    [string]$Bridge=(Join-Path $PSScriptRoot '..\artifacts\ExcelComBridge.exe'),
    [switch]$SkipPrint
)
Set-StrictMode -Version Latest
$ErrorActionPreference='Stop'
if ($env:OS -ne 'Windows_NT') { throw 'Requires Windows desktop Excel.' }
$Sample=(Resolve-Path -LiteralPath $Sample).ProviderPath
$Bridge=(Resolve-Path -LiteralPath $Bridge).ProviderPath
$hash='7AB8D22CFA9C8117005CD7DA9E43EA27ED5944212D1DDF4A8BA80BD8FEA7DF24'
function Assert-Sample([string]$Path) {
    if ((Get-FileHash -Algorithm SHA256 -LiteralPath $Path).Hash -ne $hash) { throw 'Use the original CBT_Live_Raw.xlsx.' }
}
Assert-Sample $Sample
$clock=[Diagnostics.Stopwatch]::StartNew()
$script:seq=0
$script:bindingHost=$null
$script:bindingId=$null
$utf8=[Text.UTF8Encoding]::new($false)
$root=Join-Path ([IO.Path]::GetTempPath()) ('SidecarAdvanced-'+[Guid]::NewGuid().ToString('N'))
$null=New-Item -Path $root -ItemType Directory
$target=Join-Path $root 'window.txt'
$name='CBT_Live_Raw.xlsx'
$copy=Join-Path $root $name
[IO.File]::Copy($Sample,$copy,$false)
Assert-Sample $copy
$board='直播看板'
$calc='联动计算'
$testSheet='批次复验'
$script:child=$null
$script:workbookId=$null
function Start-TestBridge([string]$Mode,[switch]$OmitBinding) {
    $info=[Diagnostics.ProcessStartInfo]::new($Bridge,$Mode)
    $info.UseShellExecute=$false
    $info.CreateNoWindow=$true
    $info.RedirectStandardInput=$true
    $info.RedirectStandardOutput=$true
    $info.StandardOutputEncoding=$utf8
    $info.EnvironmentVariables.Remove('EXCEL_SIDECAR_CHECKPOINT_TURN')
    $info.EnvironmentVariables['EXCEL_SIDECAR_TURNS']=$root
    $info.EnvironmentVariables['EXCEL_SIDECAR_HWND_FILE']=$target
    $info.EnvironmentVariables.Remove('EXCEL_SIDECAR_BINDING_ID')
    if ($script:bindingId -and !$OmitBinding) { $info.EnvironmentVariables['EXCEL_SIDECAR_BINDING_ID']=$script:bindingId }
    $info.EnvironmentVariables['EXCEL_SIDECAR_REQUIRE_PLAN']='1'
    $script:child=[Diagnostics.Process]::Start($info)
}
function Stop-TestBridge {
    if (!$script:child) { return }
    try {
        $script:child.StandardInput.Close()
        if (!$script:child.WaitForExit(5000)) { $script:child.Kill(); throw 'Test bridge did not stop.' }
        if ($script:child.ExitCode -ne 0) { throw "Bridge exited with $($script:child.ExitCode)." }
    } finally { $script:child.Dispose(); $script:child=$null }
}
function Send-TestFrame($Packet) {
    $line=ConvertTo-Json -InputObject $Packet -Depth 22 -Compress
    $bytes=$utf8.GetBytes($line+[char]10)
    $pipe=$script:child.StandardInput.BaseStream
    $pipe.Write($bytes,0,$bytes.Length)
    $pipe.Flush()
}
function Receive-TestFrame {
    $line=$script:child.StandardOutput.ReadLineAsync()
    if (!$line.Wait(180000)) { throw 'Test bridge response timed out.' }
    $json=$line.GetAwaiter().GetResult()
    if (!$json) { throw 'Test bridge disconnected.' }
    $data=$json | ConvertFrom-Json
    if ($data.PSObject.Properties['error']) { throw ($data.error | ConvertTo-Json -Compress) }
    return $data
}
function Invoke-TestTool([string]$Tool,[hashtable]$Parameters,[switch]$ExpectFailure,[string]$ExpectBlock) {
    $script:seq++
    Send-TestFrame @{jsonrpc='2.0';id=$script:seq;method='tools/call';params=@{name=$Tool;arguments=$Parameters}}
    $data=Receive-TestFrame
    if ($data.id -ne $script:seq) { throw 'Unmatched response.' }
    $text=$data.result.content[0].text
    if ($ExpectBlock) {
        if (!$data.result.isError -or !$text.Contains($ExpectBlock)) { throw "$Tool missing expected block: $text" }
        return
    }
    if ([bool]$data.result.isError -ne [bool]$ExpectFailure) { throw "$Tool unexpected result: $text" }
    return ($text | ConvertFrom-Json)
}
function Set-TestBinding([string]$Path) {
    $request=@{bindingId=$script:bindingId;mode='auto';follow=$true;references=@()}
    if ($script:workbookId) { $request.workbookId=$script:workbookId }
    [IO.File]::WriteAllText((Join-Path $Path 'sidecar-request.json'),($request|ConvertTo-Json -Depth 4 -Compress),$utf8)
}
function Start-TestTurn([int]$N) {
    $path=Join-Path $root ([string]$N)
    $null=New-Item -Path $path -ItemType Directory
    Set-TestBinding $path
    [IO.File]::WriteAllText((Join-Path $root 'current.txt'),([string]$N),$utf8)
    $plan=Invoke-TestTool 'plan_task' @{mode='advanced';reason='测试看板联合输入和公式、图表联动。';dependencies=@('Raw → 联动计算 → 直播看板','输入校验 → 读回 W09 → 恢复默认值')}
    if ($plan.mode -ne 'advanced') { throw 'Missing model plan.' }
}
function Assert-TestTurn([int]$N) {
    $path=Join-Path $root ([string]$N)
    if (!(Test-Path -LiteralPath (Join-Path $path 'before.xlsx'))) { throw "Missing snapshot for turn $N" }
    if (!(Test-Path -LiteralPath (Join-Path $path 'snapshot.id'))) { throw "Missing snapshot proof for turn $N" }
}
function Get-ControlSteps([bool]$Filtered) {
    $site='全站';$category='全部';$metric='净成交额'
    $site0='UK';$category0='腕表';$metric0='支付单量'
    if ($Filtered) {
        $site,$site0=$site0,$site
        $category,$category0=$category0,$category
        $metric,$metric0=$metric0,$metric
    }
    $weeks=@(1..12 | ForEach-Object { 'W{0:00}' -f $_ })
    return @(
        @{action='list';range='B3';items=@('全站','US','UK','DE');expected=$site0;value=$site},
        @{action='list';range='E3';items=@('全部','收藏卡','潮玩','腕表');expected=$category0;value=$category},
        @{action='list';range='H3';items=$weeks;value='W09'},
        @{action='list';range='K3';items=$weeks;value='W08'},
        @{action='list';range='N3';items=@('净成交额','支付额','退款额','退款金额率','支付单量');expected=$metric0;value=$metric},
        @{action='ratio';range='P3';value=0.1}
    )
}
function Read-TestValue([string]$Sheet,[string]$Cell) {
    return (Invoke-TestTool 'read_range' @{sheet=$Sheet;range=$Cell}).values[0][0]
}
function Assert-Dashboard([bool]$Filtered) {
    $controls=@(Get-ControlSteps $Filtered)
    foreach ($step in $controls) {
        $info=(Invoke-TestTool 'inspect_range' @{sheet=$board;range=$step.range}).first
        if ($info.value -ne $step.value) { throw "Wrong control value for $($step.range)." }
        if ($step.action -eq 'list') {
            if ($info.validationType -ne 3 -or ($info.rule -replace ';',',') -ne ($step.items -join ',')) {
                throw "List validation mismatch for $($step.range)."
            }
        } elseif ($info.validationType -ne 2) { throw 'Missing decimal ratio validation.' }
    }
    $null=Invoke-TestTool 'recalculate' @{sheet=$calc}
    $null=Invoke-TestTool 'recalculate' @{sheet=$board}
    $trend=Read-TestValue $calc 'H10'
    $net=Read-TestValue $board 'E6'
    $orders=Read-TestValue $board 'M6'
    if ($Filtered) {
        if ($trend -ne 26 -or $orders -ne 26 -or [Math]::Abs($net-2111.11) -gt 0.005) { throw 'Unexpected UK/watches metric.' }
    } elseif ($orders -ne 161 -or [Math]::Abs($trend-22748.31) -gt 0.005 -or [Math]::Abs($net-22748.31) -gt 0.005) {
        throw 'Default W09 net amount mismatch.'
    }
    $charts=(Invoke-TestTool 'list_charts' @{sheet=$board}).charts
    $a=@($charts | Where-Object name -eq 'DashPayRefund')
    $b=@($charts | Where-Object name -eq 'DashTrend')
    if ($a.Count -ne 1 -or $b.Count -ne 1 -or $a[0].series.Count -ne 2 -or $b[0].series.Count -ne 1) { throw 'Two dashboard charts required.' }
    $pay=$a[0].series[0];$refund=$a[0].series[1];$line=$b[0].series[0]
    if ($pay.axisGroup -ne 'primary' -or $refund.axisGroup -ne 'secondary') { throw 'Unexpected combo axis groups.' }
    foreach ($pair in @(@($pay,'B'),@($refund,'E'),@($line,'H'))) {
        $series=$pair[0];$col=$pair[1]
        $binding=$series.formula.Replace('$','')
        if ($series.points -ne 12 -or !$binding.Contains('A2:A13') -or !$binding.Contains($col+'2:'+$col+'13') -or !$binding.Contains($calc)) {
            throw "Unexpected point count or formula in $($series.name): $binding"
        }
    }
    Write-Host "PASS 6 native validations, 2 charts, W09 H10=$trend, E6=$net, M6=$orders"
}
function Invoke-ControlBatch([bool]$Filtered) {
    $ops=@(Get-ControlSteps $Filtered)
    $outcome=Invoke-TestTool 'advanced_batch' @{sheet=$board;steps=$ops}
    if (!$outcome.ok -or $outcome.steps.Count -ne 6 -or @($outcome.steps|Where-Object status -ne 'succeeded').Count -ne 0) { throw 'Control batch incomplete.' }
    Assert-Dashboard $Filtered
}
function Invoke-NativeTest([string]$Action,[string]$Member,[object[]]$Path,$Value=$null) {
    $arguments=@{sheet=$testSheet;action=$Action;member=$Member;path=$Path}
    if ($null -ne $Value) { $arguments.args=@($Value) }
    return (Invoke-TestTool 'excel_object' $arguments).value
}
function Test-ScopedRestore {
    # The import anchor stays alive throughout this test. Verify that passing
    # just its HWND file and turn directory cannot confer the binding.
    $client=$script:child
    $script:child=$null
    try {
        Start-TestBridge '--mcp' -OmitBinding
        Send-TestFrame @{jsonrpc='2.0';id=0;method='initialize';params=@{protocolVersion='2025-06-18';capabilities=@{};clientInfo=@{name='missing-anchor';version='1'}}}
        $null=Receive-TestFrame
        Send-TestFrame @{jsonrpc='2.0';method='notifications/initialized'}
        $null=Invoke-TestTool 'get_active_context' @{} -ExpectBlock '没有有效的工作簿绑定'
    } finally {
        try { Stop-TestBridge } finally { $script:child=$client }
    }

    # Take the snapshot while the dashboard still displays the default site.
    $null=Invoke-TestTool 'worksheet_view' @{sheet=$board;action='goto';cell='B3'}
    $before=(Invoke-TestTool 'get_active_context' @{}).selection
    if ($before.bindingId -cne $script:bindingId -or $before.workbookId -cne $script:workbookId -or
        $before.sheet -cne $board -or $before.address -ne 'B3' -or $before.preview[0][0] -cne '全站') {
        throw 'Could not pin original dashboard B3.'
    }
    $setup=Invoke-TestTool 'set_dashboard_filters' @{sheet=$board;B3='UK';E3='腕表';H3='W09';K3='W08';N3='净成交额';P3=0.1}
    if (!$setup.validationPreserved -or ($setup.changed -join ',') -cne 'B3,E3') { throw 'Unexpected initial controls.' }
    $null=Invoke-TestTool 'worksheet_view' @{sheet='Raw';action='goto';cell='A1'}
    $client=$script:child
    $script:child=$null
    try {
        Start-TestBridge ('--check-references '+[string]$before.targetHwnd)
        Send-TestFrame @{selections=@($before)}
        $checked=Receive-TestFrame
        if ($checked.results.Count -ne 1 -or $checked.results[0].state -ne 'valid') { throw 'B3 no longer valid.' }
        $pin=$checked.results[0].selection
        if ($pin.bindingId -cne $before.bindingId -or $pin.workbookId -cne $before.workbookId -or
            $pin.sheetId -cne $before.sheetId -or $pin.address -ne 'B3' -or $pin.preview[0][0] -cne 'UK') {
            throw 'Fresh preview did not follow pinned cell B3 while Raw was active.'
        }
    } finally {
        try { Stop-TestBridge } finally { $script:child=$client }
    }
    $path=(New-Item -Path (Join-Path $root '3') -ItemType Directory).FullName
    $inputData=@{bindingId=$script:bindingId;mode='auto';workbookId=$script:workbookId;references=@(@{selection=$pin;alias='';role='target'})}
    [IO.File]::WriteAllText((Join-Path $path 'sidecar-request.json'),(ConvertTo-Json -InputObject $inputData -Compress -Depth 18),$utf8)
    [IO.File]::WriteAllText((Join-Path $root 'current.txt'),'3',$utf8)
    $prompt=Invoke-TestTool 'plan_task' @{mode='standard';reason='一次恢复站点和品类。';roles=@('target');write_targets=@(($board+'!B3'),($board+'!E3'))}
    $scope=Get-Content -LiteralPath (Join-Path $path 'scope-request.json') -Encoding UTF8 -Raw | ConvertFrom-Json
    if ($prompt.status -ne 'needs_scope' -or $scope.requestId -cnotmatch '^[0-9a-f]{32}$' -or
        $prompt.requestId -cne $scope.requestId -or $scope.workbookId -cne $script:workbookId -or
        $prompt.expectedQuestion -cne ('确认追加修改范围'+$board+'!E3') -or $prompt.expectedLabel -cne '追加 E3 并继续' -or
        ($scope.missingTargets -join ',') -cne ($board+'!E3')) { throw 'Wrong scope clarification.' }
    $restore=@{sheet=$board;B3='全站';E3='全部'}
    $null=Invoke-TestTool 'write_range' @{sheet=$board;start_cell='B3';values=,@('全站')} -ExpectBlock '整轮修改范围尚未确认'
    $null=Invoke-TestTool 'set_dashboard_filters' $restore -ExpectBlock '整轮修改范围尚未确认'
    if ((Read-TestValue $board 'B3') -cne 'UK' -or (Read-TestValue $board 'E3') -cne '腕表' -or
        (Test-Path -LiteralPath (Join-Path $path 'snapshot.id'))) { throw 'A write started before scope confirmation.' }
    $probe=Invoke-TestTool 'vba_project_status' @{}
    if ($probe.status -cne 'no_project' -or $probe.hasVbProject -isnot [bool] -or $probe.hasVbProject -or
        $probe.PSObject.Properties['modules']) { throw 'Unexpected VBA status or source access.' }

    # Emulate exactly one authenticated host reply in this private test turn.
    # No WebView, user permission clicks or Claude permissions are measured.
    $reply=@{requestId=$scope.requestId} | ConvertTo-Json -Compress
    [IO.File]::WriteAllText((Join-Path $path 'scope-approved.json'),$reply,$utf8)
    $null=Invoke-TestTool 'set_dashboard_filters' @{sheet=$board;B3='全站'} -ExpectBlock '请一次提交计划内的全部看板筛选项'
    $outcome=Invoke-TestTool 'set_dashboard_filters' $restore
    if (!$outcome.validationPreserved -or ($outcome.changed -join ',') -cne 'B3,E3' -or
        $outcome.verified.B3 -cne '全站' -or $outcome.verified.E3 -cne '全部' -or
        (Read-TestValue $board 'B3') -cne '全站' -or (Read-TestValue $board 'E3') -cne '全部' -or
        (Read-TestValue 'Raw' 'A1') -cne '场次ID') { throw 'Batch restore affected unexpected cells.' }
    $rows=@(Get-Content -LiteralPath (Join-Path $path 'journal.jsonl') -Encoding UTF8 |
        ForEach-Object { $_ | ConvertFrom-Json } | Where-Object { $_.mutating -and $_.phase -eq 'started' })
    if ($rows.Count -ne 1 -or $rows[0].tool -ne 'set_dashboard_filters' -or $rows[0].range -ne 'B3,E3') {
        throw 'Restore was not a single authorized batch.'
    }
    Assert-TestTurn 3
    Write-Host 'PASS unbound read denied, fresh B3, no partial edit, one approved B3/E3 restore, no VBA project'
}
function Test-PartialRetry {
    $null=Invoke-TestTool 'manage_sheet' @{action='create';sheet_name=$testSheet}
    $ops=@(
        @{action='row_height';range='A60';value=22},
        @{action='series_axis';chart='LaterChart';series='支付额';axis='primary'},
        @{action='column_width';range='T1';value=19}
    )
    $first=Invoke-TestTool 'advanced_batch' @{sheet=$testSheet;steps=$ops} -ExpectFailure
    if ($first.ok -or !$first.retry_token -or ($first.steps.status -join '/') -ne 'succeeded/failed/unexecuted') { throw 'Incorrect partial result.' }
    $null=Invoke-NativeTest 'set' 'RowHeight' (,@('Range','A60')) 31
    $null=Invoke-TestTool 'create_chart' @{
        source_sheet=$calc;source_range='A1:B13';dest_sheet=$testSheet;dest_range='B3:K20';
        chart_name='LaterChart';title='恢复核对';chart_type='line'
    }
    $retry=Invoke-TestTool 'advanced_batch' @{sheet=$testSheet;steps=$ops;retry_token=$first.retry_token}
    if (!$retry.ok) { throw 'Retry failed.' }
    $height=Invoke-NativeTest 'get' 'RowHeight' (,@('Range','A60'))
    $width=Invoke-NativeTest 'get' 'ColumnWidth' (,@('Range','T1'))
    $chart=Invoke-NativeTest 'get' 'Name' (,@('ChartObjects','LaterChart'))
    if ($chart -ne 'LaterChart' -or [Math]::Abs($height-31) -gt 1 -or [Math]::Abs($width-19) -gt 0.5) {
        throw 'Already-completed step was replayed or native range/chart failed.'
    }
    $scriptText='$sheet.Range(''B26'').RowHeight = 23' + [char]10 + '$sheet.Range(''A1'').ColumnWidth = 13'
    $scriptText+=[char]10+'$sheet.ChartObjects(''LaterChart'').Chart.SeriesCollection(''支付额'').AxisGroup = 1'
    $restricted=Invoke-TestTool 'advanced_batch' @{sheet=$testSheet;restricted_ps=$scriptText}
    if (!$restricted.ok -or ($restricted.steps.action -join '/') -ne 'row_height/column_width/series_axis' -or !(Test-Path -LiteralPath $restricted.audit_path)) { throw 'Missing restricted operation log.' }
    $audit=Get-Content -LiteralPath $restricted.audit_path -Encoding utf8 -TotalCount 1 | ConvertFrom-Json
    if ($audit.restricted_ps -ne $scriptText) { throw 'Restricted text audit mismatch.' }
    if (!$SkipPrint) {
        $printSource=@(
            '$sheet.PageSetup.PrintArea = ''A1:T60'''
            '$sheet.PageSetup.Zoom = $false'
            '$sheet.PageSetup.FitToPagesWide = 1'
            '$sheet.PageSetup.FitToPagesTall = 1'
        ) -join [char]10
        $singlePage=Invoke-TestTool 'advanced_batch' @{sheet=$testSheet;restricted_ps=$printSource}
        if (!$singlePage.ok -or $singlePage.steps.Count -ne 1 -or $singlePage.steps[0].action -ne 'one_page') {
            throw 'Restricted print assignments must form one bounded operation.'
        }
        $wide=Invoke-NativeTest 'get' 'FitToPagesWide' (,@('PageSetup'))
        $tall=Invoke-NativeTest 'get' 'FitToPagesTall' (,@('PageSetup'))
        if ($wide -ne 1 -or $tall -ne 1) { throw 'Unexpected page fit.' }
    } else { Write-Warning 'Print check explicitly skipped.' }
    Write-Host 'PASS partial failure, recover unfinished steps only, typed assignments, native dimensions and chart'
}
try {
    Start-TestBridge ('--import-anchor "'+$copy+'"')
    do { $import=Receive-TestFrame } while ($import.PSObject.Properties['progress'])
    if ($import.path -ne $copy -or $import.name -ne $name -or [long]$import.targetHwnd -le 0 -or $import.sheets -ne 1) { throw 'Wrong Excel window or sample.' }
    if ($import.event -ne 'anchored' -or !$import.bindingId) { throw 'Import did not bind the test copy.' }
    $script:bindingHost=$script:child
    $script:child=$null
    $script:bindingId=$import.bindingId
    $script:workbookId=$import.workbookId
    [IO.File]::WriteAllText($target,([string]$import.targetHwnd+[char]10+$name),$utf8)
    Start-TestBridge '--mcp'
    Send-TestFrame @{jsonrpc='2.0';id=0;method='initialize';params=@{protocolVersion='2025-06-18';capabilities=@{};clientInfo=@{name='advanced-smoke';version='1'}}}
    $hello=Receive-TestFrame
    if ($hello.result.serverInfo.version -ne '0.8.0') { throw 'Use the 0.8.0 Excel bridge.' }
    Send-TestFrame @{jsonrpc='2.0';method='notifications/initialized'}
    Start-TestTurn 1
    $context=Invoke-TestTool 'get_active_context' @{}
    if ($context.workbook -ne $name -or $context.selection.targetHwnd -ne $import.targetHwnd) { throw 'Lost original window.' }
    $script:workbookId=$context.selection.workbookId
    if ($script:workbookId -notmatch '^[0-9a-f]{64}$' -or $script:workbookId -cne $import.workbookId -or $context.selection.bindingId -cne $script:bindingId) { throw 'Missing workbook ID.' }
    Set-TestBinding (Join-Path $root '1')
    $raw=Invoke-TestTool 'read_range' @{sheet='Raw';range='A1:L145'}
    $built=Invoke-TestTool 'build_live_dashboard' @{sheet=$board;source_sheet='Raw';calc_sheet=$calc}
    if (!$built.ok) { throw ($built|ConvertTo-Json -Depth 12 -Compress) }
    if ($built.controls.Count -ne 6 -or $built.charts.Count -ne 2 -or !$built.sourceUnchanged) { throw 'Unexpected dashboard return.' }
    if (!$built.valuesAndFormulasPreserved -or $built.checkedFormulas.board -ne 72 -or $built.checkedFormulas.helper -ne 131) {throw 'Formula verification missing.'}
    if ($built.amountFormats.A6 -ne '#,##0' -or $built.amountFormats.E6 -ne '#,##0') { throw 'Dashboard must display integer amounts.' }
    foreach ($a in 'N26','N27','N28','N29') { if ($built.balances.$a -ne 0) { throw "Difference at $a" } }
    if (!$built.contrast.verified -or $built.contrast.samples.Count -lt 5) { throw 'Check actual text and background colors.' }
    if (!$built.view.fitsWidth) {Write-Warning 'Check column P and the threshold control visually.'}
    $testPage = Invoke-TestTool 'check_presentation' @{sheet=$board;color_pairs=@('#142F4E/#FFFFFF','#000000/#FFFFFF')}
    if (!$testPage.contrast.verified -or $testPage.contrast.samples[1].ratio -ne 21) { throw 'Built-in contrast check failed.' }
    if (!$SkipPrint) {
        foreach ($p in @($built.printSetup,$testPage.printSetup)) {
            if (!$p.verified -or $p.zoom -isnot [bool] -or $p.zoom -or $p.orientation -ne 2 -or
                $p.fitToPagesWide -ne 1 -or $p.fitToPagesTall -ne 1 -or !$p.centerHorizontally -or
                ($p.printArea -replace '\$','') -ne 'A1:P35') { throw 'Print settings differ from expected dashboard layout.' }
        }
    }
    $patch=Invoke-TestTool 'batch_format' @{sheet=$board;formats=@(@{range='E6';number_format='#,##0.00'})}
    if ($patch.numberFormatPreserved -notcontains 'E6') {throw 'Same-turn KPI formatting protection missing.'}
    Write-Host "PASS visual readbacks. Zoom=$($built.view.zoom), status=$($built.status), default amounts preserved"
    foreach ($note in $built.warnings) { Write-Warning $note }
    Assert-Dashboard $false
    Assert-TestTurn 1
    Start-TestTurn 2
    Invoke-ControlBatch $true
    Invoke-ControlBatch $false
    Assert-TestTurn 2
    Test-ScopedRestore
    Start-TestTurn 4
    Assert-Dashboard $false
    Test-PartialRetry
    Assert-TestTurn 4
    $last=Invoke-TestTool 'read_range' @{sheet='Raw';range='A1:L145'}
    if (($last.values|ConvertTo-Json -Depth 6 -Compress) -cne ($raw.values|ConvertTo-Json -Depth 6 -Compress) -or
        ($last.formulas|ConvertTo-Json -Depth 6 -Compress) -cne ($raw.formulas|ConvertTo-Json -Depth 6 -Compress)) { throw 'Raw changed.' }
    $context=Invoke-TestTool 'get_active_context' @{}
    if ($context.workbook -ne $name -or $context.selection.targetHwnd -ne $import.targetHwnd) { throw 'Excel window changed.' }
    Write-Host "PASS Raw unchanged, four pre-write snapshots, one Excel window. Logs and copies: $root"
} finally {
    try { Stop-TestBridge } finally {
        if ($script:bindingHost) { $script:child=$script:bindingHost; Stop-TestBridge }
        Assert-Sample $Sample
        Write-Host "elapsedMs=$($clock.ElapsedMilliseconds) directMcpCalls=$script:seq approvals=not-measured"
    }
}
