#requires -Version 5.1
# Run in an interactive Windows desktop with -STA. No existing Excel window
# is used. Only the unsaved, isolated copy of the verified sample is edited.
# The retry command uses the same ImportReport as --import, reading memory.
[CmdletBinding()]
param(
    [string]$Sample=(Join-Path $PSScriptRoot '..\examples\CBT_Live_Raw.xlsx'),
    [string]$Bridge=(Join-Path $PSScriptRoot '..\artifacts\ExcelComBridge.exe')
)
Set-StrictMode -Version Latest
. (Join-Path $PSScriptRoot 'anchor-helpers.ps1')
$script:bindingHost=$null
$ErrorActionPreference='Stop'
if ($env:OS -ne 'Windows_NT' -or [Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    throw 'Requires Windows desktop Excel and PowerShell -STA.'
}
$Sample=(Resolve-Path -LiteralPath $Sample).ProviderPath
$Bridge=(Resolve-Path -LiteralPath $Bridge).ProviderPath
$hash='7AB8D22CFA9C8117005CD7DA9E43EA27ED5944212D1DDF4A8BA80BD8FEA7DF24'
function Assert-RawFixture([string]$Path) {
    if ((Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash -ne $hash) {throw 'Expected the original CBT_Live_Raw.xlsx.'}
}
function Release-VisibilityObject($Object) {
    if ($null -ne $Object -and [Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Object)
    }
}
Assert-RawFixture $Sample
if (-not ('HiddenSmokeWindow' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class HiddenSmokeWindow {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint id);
}
'@
}
$folder=Join-Path ([IO.Path]::GetTempPath()) ('Sidecar-Hidden-'+[guid]::NewGuid().ToString('N'))
$null=New-Item -ItemType Directory -Path $folder
$copy=Join-Path $folder 'Raw-visibility.xlsx'
[IO.File]::Copy($Sample,$copy,$false)
Assert-RawFixture $copy
$utf8=[Text.UTF8Encoding]::new($false)
function Read-VisibilityReport {
    $hwnd=[int64]$excel.Hwnd -band 4294967295L
    $info=[Diagnostics.ProcessStartInfo]::new($Bridge,"--retry-diagnosis $hwnd")
    $info.UseShellExecute=$false
    $info.CreateNoWindow=$true
    $info.RedirectStandardInput=$true
    $info.RedirectStandardOutput=$true
    $info.StandardOutputEncoding=$utf8
    $info.EnvironmentVariables.Remove('EXCEL_SIDECAR_HWND_FILE')
    $info.EnvironmentVariables['EXCEL_SIDECAR_BINDING_ID']=$script:bindingHost.report.bindingId
    $child=[Diagnostics.Process]::Start($info)
    try {
        $packet=@{path=$copy;excelPid=$excelPid} | ConvertTo-Json -Compress
        $bytes=$utf8.GetBytes($packet+[char]10)
        $child.StandardInput.BaseStream.Write($bytes,0,$bytes.Length)
        $child.StandardInput.Close()
        $read=$child.StandardOutput.ReadToEndAsync()
        if (!$child.WaitForExit(60000)) { $child.Kill();throw 'Timed out waiting for Bridge diagnosis.' }
        $wire=$read.GetAwaiter().GetResult()
        $report=($wire.Trim() -split '\r?\n')[-1] | ConvertFrom-Json
        if ($child.ExitCode -ne 0 -or $report.PSObject.Properties['error']) {throw $wire}
        if ($report.path -ne $copy -or $report.excelPid -ne $excelPid -or [long]$report.targetHwnd -ne $hwnd) { throw 'Window or workbook mismatch.' }
        if ($report.partial -or $report.failures.Count) {throw ($report | ConvertTo-Json -Depth 7)}
        return $report
    } finally { $child.Dispose() }
}
function Assert-Visibility([string]$Name,[int]$Rows,[int]$Cols,[string]$Bounds='') {
    $report=Read-VisibilityReport
    $trace=@($report.visibility | Where-Object { $_.sheet -eq $Name })
    $r=@($trace | Where-Object axis -eq 'rows')
    $c=@($trace | Where-Object axis -eq 'columns')
    if ($r.Count -ne 1 -or $c.Count -ne 1 -or $null -eq $r[0].hiddenCount -or $null -eq $c[0].hiddenCount -or
        $r[0].hiddenCount -ne $Rows -or $c[0].hiddenCount -ne $Cols -or $r[0].unknown.Count -or $c[0].unknown.Count -or
        ($Bounds -and ($r[0].address+'/'+$c[0].address) -ne $Bounds)) {
        throw ("Unexpected visibility $Name " + ($trace | ConvertTo-Json -Depth 6 -Compress))
    }
    Write-Host "PASS $Name rows=$Rows columns=$Cols" ($trace | ConvertTo-Json -Depth 6 -Compress)
}
$excel=$books=$book=$tabs=$raw=$offset=$filter=$area=$null
$owned=$false
try {
    $existing=@(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object {$_.Id})
    $excel=New-Object -ComObject Excel.Application
    [uint32]$excelPid=0
    [void][HiddenSmokeWindow]::GetWindowThreadProcessId([IntPtr]([int64]$excel.Hwnd),[ref]$excelPid)
    if (!$excelPid -or $existing -contains $excelPid) {throw 'Refusing to use an existing Excel instance.'}
    $books=$excel.Workbooks
    if ($books.Count) {throw 'An isolated Excel instance with an empty workbook list is required.'}
    $owned=$true
    $fixture=Join-Path $PSScriptRoot '..\examples\HiddenRegression.xlsx'
    if ((Get-FileHash -LiteralPath $fixture -Algorithm SHA256).Hash -ne 'CB3870C41BF74D2BD060E1CE9AB351AE1390A44634E281DE0E48B58D24D35EB9') {throw 'Unexpected fixture.'}
    $cleanCopy=$copy
    $copy=Join-Path $folder 'Raw-regression.xlsx'
    [IO.File]::Copy($fixture,$copy,$false)
    $book=$books.Open($copy,0,$false)
    $excel.Visible=$true
    $script:bindingHost=Start-SmokeBinding $Bridge ([int64]$excel.Hwnd) $excelPid $book.Name
    $initial=$script:bindingHost.report.visibility
    if (($initial | Where-Object axis -eq 'rows').hiddenCount -ne 2 -or
        ($initial | Where-Object axis -eq 'columns').hiddenCount -ne 1 -or
        (($initial | Where-Object axis -eq 'rows').hiddenSpans -join ',') -ne '5:5,9:9' -or
        (($initial | Where-Object axis -eq 'columns').hiddenSpans -join ',') -ne 'C:C') {throw 'Initial fixture mismatch.'}
    Assert-Visibility Raw 2 1
    $raw=$book.Worksheets.Item('Raw')
    foreach ($span in @('5:5','9:9','C:C')) {Set-SmokeHiddenSpan $raw $span $false}
    Assert-Visibility Raw 0 0
    Release-VisibilityObject $raw
    $raw=$null
    Stop-BindingProcess $script:bindingHost.process
    $script:bindingHost=$null
    $book.Close($false)
    Release-VisibilityObject $book
    $book=$null
    $copy=$cleanCopy
    $book=$books.Open($copy,0,$false)
    $excel.Visible=$true
    $script:bindingHost=Start-SmokeBinding $Bridge ([int64]$excel.Hwnd) $excelPid $book.Name
    $tabs=$book.Worksheets
    $raw=$tabs.Item('Raw')
    Assert-Visibility Raw 0 0 '1:145/A:L'
    foreach ($span in @('5:5','9:9','C:C')) { Set-SmokeHiddenSpan $raw $span $true }
    Assert-Visibility Raw 2 1
    foreach ($span in @('5:5','9:9','C:C')) { Set-SmokeHiddenSpan $raw $span $false }
    Assert-Visibility Raw 0 0
    $filter=$raw.Range('A1:L145')
    [void]$filter.AutoFilter(3,'W09')
    Assert-Visibility Raw 132 0
    $raw.AutoFilterMode=$false
    Assert-Visibility Raw 0 0
    $offset=$tabs.Add()
    $offset.Name='Offset'
    $area=$offset.Range('D10:J22')
    $area.Value2=1.0
    Assert-Visibility Offset 0 0 '10:22/D:J'
    Set-SmokeHiddenSpan $offset '12:18' $true
    Set-SmokeHiddenSpan $offset 'F:H' $true
    Assert-Visibility Offset 7 3
    Set-SmokeHiddenSpan $offset '12:18' $false
    Set-SmokeHiddenSpan $offset 'F:H' $false
    Assert-Visibility Offset 0 0
} finally {
    foreach ($item in @($area,$filter,$offset,$raw,$tabs)) { Release-VisibilityObject $item }
    if ($script:bindingHost) {Stop-BindingProcess $script:bindingHost.process}
    if ($null -ne $book) { [void]$book.Close($false);Release-VisibilityObject $book }
    if ($owned -and $books.Count -eq 0) { [void]$excel.Quit() }
    Release-VisibilityObject $books
    Release-VisibilityObject $excel
    Assert-RawFixture $Sample
    Assert-RawFixture (Join-Path $folder 'Raw-visibility.xlsx')
    Write-Host "Test copy $copy"
}
