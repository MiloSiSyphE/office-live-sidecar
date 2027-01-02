#requires -Version 5.1
# powershell.exe -NoProfile -STA -File .\scripts\anchor-rot-smoke.ps1 -Bridge .\bin\ExcelComBridge.exe
# Read-only lifecycle check. Leave the newly opened temporary copy untouched.
[CmdletBinding()]
param(
    [string]$Bridge=(Join-Path $PSScriptRoot '..\artifacts\ExcelComBridge.exe'),
    [string]$Sample=''
)
Set-StrictMode -Version Latest
$ErrorActionPreference='Stop'
if ($env:OS -ne 'Windows_NT' -or [Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    throw 'Requires Windows desktop Excel and PowerShell -STA.'
}
. (Join-Path $PSScriptRoot 'anchor-helpers.ps1')
$Bridge=(Resolve-Path -LiteralPath $Bridge).ProviderPath
if (!$Sample) {
    $Sample=Join-Path (Split-Path -Parent (Split-Path -Parent $Bridge)) 'CBT_Live_Raw.xlsx'
    if (!(Test-Path -LiteralPath $Sample)) { $Sample=Join-Path $PSScriptRoot '..\examples\CBT_Live_Raw.xlsx' }
}
$Sample=(Resolve-Path -LiteralPath $Sample).ProviderPath
function Assert-RotSample([string]$File) {
    $stream=[IO.FileStream]::new($File,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::ReadWrite)
    try { $hash=(Get-FileHash -InputStream $stream -Algorithm SHA256).Hash }
    finally { $stream.Dispose() }
    if ($hash -ne '7AB8D22CFA9C8117005CD7DA9E43EA27ED5944212D1DDF4A8BA80BD8FEA7DF24') {
        throw 'Expected the unchanged CBT_Live_Raw.xlsx fixture.'
    }
}
Assert-RotSample $Sample

# The independent PowerShell client only resolves the exact two random keys.
# Never use a file moniker, enumerate workbooks, or query a foreground object.
if (!('SidecarRotProbe' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
public static class SidecarRotProbe {
    [DllImport("ole32.dll", ExactSpelling=true)]
    static extern int GetRunningObjectTable(uint reserved, out IRunningObjectTable table);
    [DllImport("ole32.dll", ExactSpelling=true, CharSet=CharSet.Unicode)]
    static extern int CreateItemMoniker(string delimiter, string item, out IMoniker moniker);
    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
    public static uint ProcessId(long hwnd) {
        uint pid;
        return GetWindowThreadProcessId((IntPtr)hwnd, out pid) == 0 ? 0 : pid;
    }
    public static void Release(object obj) {
        if (obj != null && Marshal.IsComObject(obj)) Marshal.ReleaseComObject(obj);
    }
    public static bool Same(object a, object b) {
        IntPtr x = Marshal.GetIUnknownForObject(a);
        try {
            IntPtr y = Marshal.GetIUnknownForObject(b);
            try { return x == y; } finally { Marshal.Release(y); }
        } finally { Marshal.Release(x); }
    }
    public static object Resolve(string id, bool expected) {
        IRunningObjectTable table = null;
        IMoniker moniker = null;
        object entry = null;
        try {
            Marshal.ThrowExceptionForHR(GetRunningObjectTable(0, out table));
            Marshal.ThrowExceptionForHR(CreateItemMoniker("!", "ExcelLiveSidecar.Book." + id, out moniker));
            int running = table.IsRunning(moniker);
            int hr = table.GetObject(moniker, out entry);
            if (!expected) {
                // Accept S_FALSE or MK_E_UNAVAILABLE, never generic COM failure.
                if (running != 1 || (hr != 1 && hr != unchecked((int)0x800401E3)) || entry != null)
                    throw new InvalidOperationException("ROT key not cleanly revoked.");
                return null;
            }
            if (running != 0 || hr != 0 || !(entry is IBindCtx))
                throw new InvalidOperationException("Missing local ROT holder.");
            object book;
            ((IBindCtx)entry).GetObjectParam("ExcelLiveSidecar.Workbook." + id, out book);
            if (book == null || !Marshal.IsComObject(book)) throw new InvalidOperationException("Missing COM workbook.");
            return book;
        } finally { Release(entry); Release(moniker); Release(table); }
    }
}
'@
}

function Read-RotPacket($Child,[int]$Timeout=60000) {
    do {
        $line=$Child.StandardOutput.ReadLineAsync()
        if (!$line.Wait($Timeout)) { throw 'Timed out waiting for an anchor packet.' }
        $content=$line.GetAwaiter().GetResult()
        if (!$content) { throw 'The anchor process closed unexpectedly.' }
        $packet=$content | ConvertFrom-Json
        if ($packet.PSObject.Properties['error']) {
            if ($packet.PSObject.Properties['diagnostics']) {
                Write-Host 'anchor_failed' ($packet.diagnostics | ConvertTo-Json -Compress)
            }
            throw "Anchor error: $($packet.error)"
        }
    } while ($packet.PSObject.Properties['progress'])
    return $packet
}
function Start-RotDirect($Report) {
    $info=[Diagnostics.ProcessStartInfo]::new($Bridge,('--anchor '+[long]$Report.targetHwnd))
    $info.UseShellExecute=$false
    $info.CreateNoWindow=$true
    $info.RedirectStandardInput=$true
    $info.RedirectStandardOutput=$true
    $info.StandardOutputEncoding=[Text.UTF8Encoding]::new($false)
    foreach ($key in @($info.EnvironmentVariables.Keys)) {
        if ($key -like 'EXCEL_SIDECAR_*') { $info.EnvironmentVariables.Remove($key) }
    }
    $info.EnvironmentVariables['EXCEL_SIDECAR_CHOSEN_PATH']=$Report.path
    $info.EnvironmentVariables['EXCEL_SIDECAR_CHOSEN_PID']=[string]$Report.excelPid
    return [Diagnostics.Process]::Start($info)
}
function Assert-RotReport($Packet) {
    if ($Packet.path -ne $copy -or $Packet.name -ne 'CBT_Live_Raw.xlsx' -or
        $Packet.bindingId -cnotmatch '^[a-f0-9]{32}$' -or $Packet.workbookId -cnotmatch '^[A-F0-9]{64}$' -or
        [long]$Packet.targetHwnd -le 0 -or [long]$Packet.excelPid -le 0 -or $existing -contains $Packet.excelPid -or
        [SidecarRotProbe]::ProcessId([long]$Packet.targetHwnd) -ne $Packet.excelPid -or
        $Packet.sheets -ne 1 -or $Packet.partial -or $Packet.failures.Count) {
        throw 'The working copy, process, frame or diagnosis does not match.'
    }
}
function Assert-RotAnchor($Packet) {
    if ($Packet.event -ne 'anchored') { throw ("Anchor failure: " + ($Packet | ConvertTo-Json -Depth 5 -Compress)) }
    Assert-RotReport $Packet
    $d=$Packet.diagnostics
    Write-Host 'anchored' ($d | ConvertTo-Json -Compress)
    if ($d.objectType -cne 'IBindCtx' -or $d.payloadType -cne 'Excel.Workbook' -or $d.monikerType -cne 'ItemMoniker' -or
        $d.flags -ne 1 -or !$d.stage -or $d.hresult -ne '0x00000000' -or !$d.readback -or !$d.identityMatched -or
        $d.attempt -ne 1 -or $d.revoked -eq $true) { throw 'Unexpected registration diagnostics.' }
}
function Test-RotDiagnosis($Report,[switch]$ExpectStale) {
    $child=Start-BindingProcess $Bridge ('--retry-diagnosis '+[long]$Report.targetHwnd) $Report.bindingId
    try {
        $json=ConvertTo-Json -InputObject @{path=$copy;excelPid=[int]$Report.excelPid} -Compress
        $bytes=[Text.Encoding]::UTF8.GetBytes($json+[char]10)
        $child.StandardInput.BaseStream.Write($bytes,0,$bytes.Length)
        $child.StandardInput.Close()
        $read=$child.StandardOutput.ReadToEndAsync()
        if (!$child.WaitForExit(60000)) { throw 'Retry diagnosis timed out.' }
        $wire=$read.GetAwaiter().GetResult().Trim()
        $packets=@($wire -split '\r?\n' | ForEach-Object { $_ | ConvertFrom-Json } |
            Where-Object { !$_.PSObject.Properties['progress'] })
        if ($packets.Count -ne 1) { throw 'Expected one diagnosis result.' }
        $reply=$packets[0]
        if ($ExpectStale) {
            if ($child.ExitCode -ne 1 -or !$reply.PSObject.Properties['error'] -or !$reply.error -or $reply.PSObject.Properties['sheets']) {
                throw 'Revoked ID was accepted or failed without an explicit rejection.'
            }
            Write-Host 'PASS revoked binding rejected by a fresh client' $reply.error
        } else {
            if ($child.ExitCode -ne 0) { throw $wire }
            Assert-RotReport $reply
            foreach ($field in @('targetHwnd','excelPid','bindingId','workbookId')) {
                if ($reply.$field -cne $Report.$field) { throw "Diagnosis changed $field." }
            }
            Write-Host 'PASS separate diagnosis process matched the registered workbook'
        }
    } finally {
        if (!$child.HasExited) { $child.Kill() }
        $child.Dispose()
    }
}
function Close-RotOwner($Child,$Report) {
    $Child.StandardInput.Close()
    $result=Read-RotPacket $Child 15000
    if ($result.event -cne 'anchor_closed' -or $result.bindingId -cne $Report.bindingId -or
        $result.diagnostics.revoked -ne $true -or
        ($null -ne $result.diagnostics.cleanupHresult -and $result.diagnostics.cleanupHresult -ne '0x00000000') -or
        !$Child.WaitForExit(7000) -or $Child.ExitCode -ne 0) { throw 'Anchor did not revoke and exit on stdin EOF.' }
    Write-Host 'anchor_closed' ($result.diagnostics | ConvertTo-Json -Compress)
    $null=[SidecarRotProbe]::Resolve($Report.bindingId,$false)
    Test-RotDiagnosis $Report -ExpectStale
}

$existing=@(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$root=Join-Path ([IO.Path]::GetTempPath()) ('Sidecar ROT '+[Guid]::NewGuid().ToString('N'))
$null=New-Item -ItemType Directory -Path $root
$copy=Join-Path $root 'CBT_Live_Raw.xlsx'
[IO.File]::Copy($Sample,$copy,$false)
Assert-RotSample $copy
$first=$second=$a=$b=$book=$other=$null
try {
    $first=Start-BindingProcess $Bridge ('--import-anchor "'+$copy+'"')
    $a=Read-RotPacket $first 120000
    Assert-RotAnchor $a
    $book=[SidecarRotProbe]::Resolve($a.bindingId,$true)
    if ($book.FullName -ne $copy) { throw 'Imported ROT object is not the expected temporary copy.' }
    Test-RotDiagnosis $a
    $second=Start-RotDirect $a
    $b=Read-RotPacket $second
    Assert-RotAnchor $b
    if ($b.bindingId -ceq $a.bindingId -or $b.workbookId -ceq $a.workbookId -or
        $b.excelPid -ne $a.excelPid -or $b.targetHwnd -ne $a.targetHwnd) { throw 'Expected independent keys for the same Excel frame.' }
    $other=[SidecarRotProbe]::Resolve($b.bindingId,$true)
    if (![SidecarRotProbe]::Same($book,$other)) { throw 'The two anchor processes resolved distinct workbook identities.' }
    Write-Host 'PASS two independent ROT keys, one canonical IUnknown in the PowerShell STA'
    Test-RotDiagnosis $b
    Close-RotOwner $first $a
    $first.Dispose(); $first = $null
    Test-RotDiagnosis $b
    Close-RotOwner $second $b
    $second.Dispose(); $second = $null
    if ($book.FullName -ne $copy) { throw 'The test workbook changed unexpectedly.' }
    Assert-RotSample $copy
    Assert-RotSample $Sample
    Write-Host 'PASS clean import, direct connection, cross-process readback, independent revocation and stale-ID isolation'
} finally {
    foreach ($child in @($second,$first)) {
        try { Stop-BindingProcess $child } catch { Write-Warning $_ }
    }
    # Never close an Excel process. Close only the exact saved test object if
    # it still belongs to the isolated frame. Leave changed files untouched.
    try {
        if ($null -ne $book -and $null -ne $a -and $book.FullName -eq $copy -and $book.Saved -and
            $existing -notcontains $a.excelPid -and [SidecarRotProbe]::ProcessId([long]$a.targetHwnd) -eq $a.excelPid) {
            Assert-RotSample $copy
            [void]$book.Close()
            [IO.File]::Delete($copy)
            [IO.Directory]::Delete($root,$false)
        }
    } catch { Write-Warning $_ }
    finally { [SidecarRotProbe]::Release($other); [SidecarRotProbe]::Release($book) }
    if (Test-Path -LiteralPath $root) { Write-Warning "Temporary test folder retained: $root" }
}
