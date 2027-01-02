# Loaded by build.ps1. Stage only runtime files, never the developer's data or credentials.
function New-PortableBundle([string]$Version, [string]$OutputDirectory) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $base = "Excel CC Sidecar v$Version"
    $scratch = Join-Path ([IO.Path]::GetTempPath()) ("excel-portable-" + [guid]::NewGuid().ToString('N'))
    $folder = Join-Path $scratch $base
    $zip = Join-Path $scratch 'portable.zip'
    $result = Join-Path $OutputDirectory "Excel-CC-Sidecar-v$($Version)-Windows-x64.zip"
    $files = [ordered]@{
        "$base.exe" = Join-Path $AppRelease 'excel-live-sidecar.exe'
        'bin/ExcelComBridge.exe' = $Published
        'resources/AGENT_WORKFLOW_SPEC.md' = Join-Path $Root 'AGENT_WORKFLOW_SPEC.md'
        'Tutorial.html' = Join-Path $Root 'examples/Tutorial.html'
        'CBT_Live_Raw.xlsx' = Join-Path $Root 'examples/CBT_Live_Raw.xlsx'
    }
    $loader = Join-Path $AppRelease 'WebView2Loader.dll'
    if (Test-Path -LiteralPath $loader -PathType Leaf) {
        $files['WebView2Loader.dll'] = $loader
    }
    try {
        [void][IO.Directory]::CreateDirectory((Join-Path $folder 'bin'))
        [void][IO.Directory]::CreateDirectory((Join-Path $folder 'resources'))
        foreach ($entry in $files.GetEnumerator()) {
            if (-not (Test-Path -LiteralPath $entry.Value -PathType Leaf)) { throw "Missing $($entry.Value)" }
            Copy-Item -LiteralPath $entry.Value -Destination (Join-Path $folder $entry.Key)
        }
        $readme = [IO.File]::ReadAllText((Join-Path $Root 'scripts/portable-readme.txt'))
        [IO.File]::WriteAllText((Join-Path $folder 'README.txt'), $readme.Replace('{version}', $Version), [Text.UTF8Encoding]::new($true))
        [IO.Compression.ZipFile]::CreateFromDirectory($folder, $zip, [IO.Compression.CompressionLevel]::Optimal, $true)
        $check = Join-Path $scratch 'extracted'
        [IO.Compression.ZipFile]::ExtractToDirectory($zip, $check)
        $extracted = Join-Path $check $base
        $items = @(Get-ChildItem -LiteralPath $extracted -Recurse -File)
        if ($items.Count -ne $files.Count + 1) { throw 'Unexpected files in portable package' }
        foreach ($entry in $files.GetEnumerator()) {
            $copy = Join-Path $extracted $entry.Key
            if ((Get-FileHash -LiteralPath $copy).Hash -ne (Get-FileHash -LiteralPath $entry.Value).Hash) {
                throw "Portable archive failed verification: $($entry.Key)"
            }
        }
        if ($WindowsHost) {
            Invoke-Checked node @('bridge-win/smoke.mjs',(Join-Path $extracted 'bin/ExcelComBridge.exe')) | Out-Host
        }
        Copy-Item -LiteralPath $zip -Destination $result -Force
        Write-Host "Verified portable package: $result"
        return $result
    } finally {
        if (Test-Path -LiteralPath $scratch) { Remove-Item -LiteralPath $scratch -Recurse -Force }
    }
}
