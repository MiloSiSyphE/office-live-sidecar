# Run ownership is independent of the COM bridge telemetry.
function Start-QaWindowSampler([string]$Prefix,[string]$LogPath) {
    if (-not ('SidecarQa.WindowSampler' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
namespace SidecarQa {
    public sealed class WindowSampler : IDisposable {
        private delegate bool EnumProc(IntPtr hwnd,IntPtr data);
        [DllImport("user32.dll")] private static extern bool EnumWindows(EnumProc each, IntPtr data);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hwnd);
        [DllImport("user32.dll",CharSet=CharSet.Unicode)] private static extern int GetClassName(IntPtr hwnd,StringBuilder b,int n);
        [DllImport("user32.dll",CharSet=CharSet.Unicode)] private static extern int GetWindowText(IntPtr hwnd,StringBuilder b,int n);
        private readonly string prefix;
        private readonly StreamWriter log;
        private readonly Thread thread;
        private readonly ManualResetEvent stop=new ManualResetEvent(false);
        public int Peak { get; private set; }
        public int SampleCount { get; private set; }
        public int Last { get; private set; }
        public WindowSampler(string prefix,string path) {
            this.prefix=prefix;
            log=new StreamWriter(path,false,new UTF8Encoding(false));
            log.WriteLine("utc\tvisible\twindows");
            thread=new Thread(Sample);
            thread.IsBackground=true;
            thread.Start();
        }
        private void Sample() {
            var name=new StringBuilder(256);
            var title=new StringBuilder(512);
            do {
                int count=0;
                var titles=new StringBuilder();
                EnumWindows(delegate(IntPtr hwnd,IntPtr _) {
                    if(!IsWindowVisible(hwnd))return true;
                    name.Clear();GetClassName(hwnd,name,name.Capacity);
                    if(name.ToString()!="PPTFrameClass")return true;
                    title.Clear();GetWindowText(hwnd,title,title.Capacity);
                    string text=title.ToString();
                    if(text.IndexOf(prefix,StringComparison.OrdinalIgnoreCase)<0)return true;
                    count++;
                    titles.Append(hwnd.ToInt64().ToString("x")).Append(':').Append(text.Replace('\t',' ')).Append(" | ");
                    return true;
                },IntPtr.Zero);
                Peak=Math.Max(Peak,count);
                Last=count;
                SampleCount++;
                log.WriteLine(DateTime.UtcNow.ToString("O")+"\t"+count+"\t"+titles);
            }while(!stop.WaitOne(10));
        }
        public void Dispose() {
            stop.Set();
            thread.Join();
            log.Dispose();
            stop.Dispose();
        }
    }
}
'@
    }
    [SidecarQa.WindowSampler]::new($Prefix,$LogPath)
}
function Test-OwnedQaPath([string]$Path,[string]$OwnedRoot) {
    if (-not [IO.Path]::IsPathRooted($Path)) { return $false }
    $separator=[IO.Path]::DirectorySeparatorChar
    $rootPath=[IO.Path]::GetFullPath($OwnedRoot).TrimEnd($separator) + $separator
    return [IO.Path]::GetFullPath($Path).StartsWith($rootPath,[StringComparison]::OrdinalIgnoreCase)
}
function Complete-QaCleanup($Process,[string]$OwnedRoot,$ControlDocument,[string]$ControlPath) {
    if (-not $Process.HasExited) {
        try {$Process.StandardInput.Close()} catch {}
        if (-not $Process.WaitForExit(12000)) {
            Write-Warning 'Bridge is still active. No presentation was force-closed.'
            return $false
        }
    }
    if ($null -ne $ControlDocument) {
        try {
            if ($ControlDocument.FullName -eq $ControlPath) { $ControlDocument.Close() }
        } catch { Write-Warning 'Could not close the run-owned control presentation.';return $false }
    }
    try {$app=Get-RunningPowerPoint} catch {return $true}
    Close-QaPresentations $app $OwnedRoot
}
function Close-QaPresentations($App,[string]$OwnedRoot) {
    # Only files under this test run's private root can be saved and closed.
    for($index=$App.Presentations.Count;$index -ge 1;$index--){
        $item=$App.Presentations.Item($index)
        if(Test-OwnedQaPath $item.FullName $OwnedRoot){
            try {
                if($item.Saved -ne -1){ $item.Save() }
                $item.Close()
            } catch {Write-Warning 'A run-owned presentation could not close.';return $false}
        }
    }
    for($index=1;$index -le $App.Presentations.Count;$index++){
        if(Test-OwnedQaPath ($App.Presentations.Item($index).FullName) $OwnedRoot){return $false}
    }
    return $true
}
