# Run from a Windows x64 Developer PowerShell with .NET SDK 8+ and stable MSVC Rust.
[CmdletBinding()]
param([switch]$TestOffice, [string]$Destination = "")
$ErrorActionPreference = "Stop"
Set-Location -LiteralPath $PSScriptRoot
if (!$Destination) { $Destination = Join-Path $PSScriptRoot "dist" }
$edition = "PowerPoint-Live-v2.1.0-Windows-x64"
$stage = Join-Path $Destination ($edition + "-" + [guid]::NewGuid().ToString("N").Substring(0,8))
[void][IO.Directory]::CreateDirectory($stage)
function Confirm-Build([string]$Step) {
    if ($LASTEXITCODE -ne 0) { throw "$Step failed ($LASTEXITCODE)" }
}
dotnet run --project bridge-win -- --self-test
Confirm-Build "Bridge tests"
dotnet publish bridge-win -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -o bridge-win/publish
Confirm-Build "Bridge publish"
Copy-Item -LiteralPath "bridge-win/publish/PowerPointComBridge.exe" -Destination $stage
Push-Location src-tauri
try {
    cargo build --release --locked --target x86_64-pc-windows-msvc
    Confirm-Build "Windows desktop build"
    $base = if ($env:CARGO_TARGET_DIR) { $env:CARGO_TARGET_DIR } else { "target" }
    $out = Join-Path $base "x86_64-pc-windows-msvc/release"
    Copy-Item -LiteralPath (Join-Path $out 'PowerPointLive.exe') -Destination $stage
    if (Test-Path "$out/WebView2Loader.dll") { Copy-Item "$out/WebView2Loader.dll" $stage }
} finally { Pop-Location }
Copy-Item -LiteralPath @('QA-v2.1.md','OFFICE-SIDECAR-ALIGNMENT.md','AGENT_WORKFLOW_SPEC.md','Tutorial.html','README.md','SPEC.md','examples','notices') -Destination $stage -Recurse
[void][IO.Directory]::CreateDirectory((Join-Path $stage "tests"))
Copy-Item -LiteralPath @("tests/windows-smoke.ps1","tests/window-sampler.ps1") -Destination (Join-Path $stage 'tests')
& "$stage/PowerPointComBridge.exe" --self-test
Confirm-Build "Published self-test"
if ($TestOffice) { & "$stage/tests/windows-smoke.ps1" -Bridge "$stage/PowerPointComBridge.exe" }
$zip = Join-Path $Destination "$edition.zip"
if (Test-Path $zip) { $zip = "$stage.zip" }
Compress-Archive -Path "$stage/*" -DestinationPath $zip
Get-FileHash -LiteralPath $zip -Algorithm SHA256
