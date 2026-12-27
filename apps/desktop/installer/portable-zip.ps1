<#
.SYNOPSIS
    Packages RSpreadsheet Standalone Desktop into a self-contained Portable folder and .zip archive.
.DESCRIPTION
    Bundles `rspreadsheet.exe`, `WebView2Loader.dll`, `ui/` (shell + built `@rspreadsheet/{theme,plugin-sdk,collab,core,wasm,wasm-xls}` runtime ES/WASM modules), `LICENSE-MIT`, and `LICENSE-APACHE`.
    Verifies every required component before packaging (rules TD4 / TD5).
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$ReleaseBinDir = "",

    [Parameter(Mandatory = $false)]
    [string]$OutputDir = ""
)

$ErrorActionPreference = "Stop"

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$DesktopRoot = Split-Path -Parent $ScriptDir
$RepoRoot = Split-Path -Parent (Split-Path -Parent $DesktopRoot)

if ([string]::IsNullOrWhiteSpace($ReleaseBinDir)) {
    if (-not [string]::IsNullOrWhiteSpace($env:CARGO_TARGET_DIR)) {
        $ReleaseBinDir = Join-Path $env:CARGO_TARGET_DIR "release"
    } else {
        $ReleaseBinDir = Join-Path $RepoRoot "target\release"
    }
}

if ([string]::IsNullOrWhiteSpace($OutputDir)) {
    $OutputDir = Join-Path $ReleaseBinDir "dist-portable"
}

$ExePath = Join-Path $ReleaseBinDir "rspreadsheet.exe"
$LoaderDllPath = Join-Path $ReleaseBinDir "WebView2Loader.dll"
$UiSrcDir = Join-Path $DesktopRoot "ui"
$PackagesDir = Join-Path $RepoRoot "packages"
$LicenseMit = Join-Path $RepoRoot "LICENSE-MIT"
$LicenseApache = Join-Path $RepoRoot "LICENSE-APACHE"

# Gate check (TD4 / TD5): refuse packaging if any mandatory runtime artifact is missing
$MandatoryFiles = @(
    $ExePath,
    $LoaderDllPath,
    (Join-Path $UiSrcDir "index.html"),
    (Join-Path $UiSrcDir "desktop.css"),
    (Join-Path $UiSrcDir "desktop-bridge.js"),
    (Join-Path $UiSrcDir "favicon.svg"),
    (Join-Path $UiSrcDir "favicon.ico"),
    (Join-Path $PackagesDir "theme\dist\index.js"),
    (Join-Path $PackagesDir "theme\dist\tokens.css"),
    (Join-Path $PackagesDir "plugin-sdk\dist\index.js"),
    (Join-Path $PackagesDir "collab\dist\index.js"),
    (Join-Path $PackagesDir "core\dist\index.js"),
    (Join-Path $PackagesDir "wasm\dist\index.js"),
    (Join-Path $PackagesDir "wasm\dist\pkg\rspreadsheet_wasm_bg.wasm"),
    (Join-Path $PackagesDir "wasm-xls\dist\index.js"),
    (Join-Path $PackagesDir "wasm-xls\dist\pkg\rspreadsheet_xls_bg.wasm"),
    $LicenseMit,
    $LicenseApache
)

foreach ($ReqFile in $MandatoryFiles) {
    if (-not (Test-Path -LiteralPath $ReqFile -PathType Leaf)) {
        throw "Missing mandatory runtime component for Portable packaging: '$ReqFile'"
    }
}

$StageRoot = Join-Path $OutputDir "RSpreadsheet-Portable"
$ZipPath = Join-Path $OutputDir "RSpreadsheet-Portable.zip"

if (Test-Path -LiteralPath $StageRoot) {
    Remove-Item -LiteralPath $StageRoot -Recurse -Force
}
if (Test-Path -LiteralPath $ZipPath) {
    Remove-Item -LiteralPath $ZipPath -Force
}

New-Item -ItemType Directory -Path $StageRoot -Force | Out-Null
$StageUiDir = Join-Path $StageRoot "ui"
New-Item -ItemType Directory -Path $StageUiDir -Force | Out-Null

# 1. Copy native executable, WebView2 loader, and dual licenses
Copy-Item -LiteralPath $ExePath -Destination (Join-Path $StageRoot "rspreadsheet.exe") -Force
Copy-Item -LiteralPath $LoaderDllPath -Destination (Join-Path $StageRoot "WebView2Loader.dll") -Force
Copy-Item -LiteralPath $LicenseMit -Destination (Join-Path $StageRoot "LICENSE-MIT") -Force
Copy-Item -LiteralPath $LicenseApache -Destination (Join-Path $StageRoot "LICENSE-APACHE") -Force

# 2. Copy Desktop UI shell files
foreach ($ShellFile in @("index.html", "desktop.css", "desktop-bridge.js", "favicon.svg", "favicon.ico")) {
    Copy-Item -LiteralPath (Join-Path $UiSrcDir $ShellFile) -Destination (Join-Path $StageUiDir $ShellFile) -Force
}

# 3. Copy runtime @rspreadsheet/* ES modules & WASM engine (excluding TypeScript .d.ts and source maps)
$RuntimePackages = @("theme", "plugin-sdk", "collab", "core", "wasm", "wasm-xls")
foreach ($Pkg in $RuntimePackages) {
    $SrcDist = (Resolve-Path -LiteralPath (Join-Path $PackagesDir "$Pkg\dist")).Path
    $DestAssets = Join-Path $StageUiDir "assets\$Pkg"
    New-Item -ItemType Directory -Path $DestAssets -Force | Out-Null

    $Files = Get-ChildItem -LiteralPath $SrcDist -Recurse -File | Where-Object {
        $_.Name -notlike "*.d.ts" -and $_.Name -notlike "*.map"
    }
    foreach ($File in $Files) {
        $RelPath = $File.FullName.Substring($SrcDist.Length).TrimStart('\', '/')
        $TargetFile = Join-Path $DestAssets $RelPath
        $TargetParent = Split-Path -Parent $TargetFile
        if (-not (Test-Path -LiteralPath $TargetParent)) {
            New-Item -ItemType Directory -Path $TargetParent -Force | Out-Null
        }
        Copy-Item -LiteralPath $File.FullName -Destination $TargetFile -Force
    }
}

# 4. Compress into RSpreadsheet-Portable.zip using Optimal Deflate
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory(
    $StageRoot,
    $ZipPath,
    [System.IO.Compression.CompressionLevel]::Optimal,
    $false
)

# 5. Measure and output verified package size breakdown
$AllStagedFiles = Get-ChildItem -LiteralPath $StageRoot -Recurse -File
if ($AllStagedFiles.Count -lt 15) {
    throw "Sanity gate failed: staged file count ($($AllStagedFiles.Count)) is unexpectedly low."
}

$ExeBytes = (Get-Item -LiteralPath (Join-Path $StageRoot "rspreadsheet.exe")).Length
$DllBytes = (Get-Item -LiteralPath (Join-Path $StageRoot "WebView2Loader.dll")).Length
$UiBytes = (Get-ChildItem -LiteralPath $StageUiDir -Recurse -File | Measure-Object -Property Length -Sum).Sum
$TotalUnpackedBytes = ($AllStagedFiles | Measure-Object -Property Length -Sum).Sum
$ZipBytes = (Get-Item -LiteralPath $ZipPath).Length

Write-Host "=== RSpreadsheet Portable Package Summary ==="
Write-Host ("Staged files      : {0}" -f $AllStagedFiles.Count)
Write-Host ("rspreadsheet.exe  : {0:N0} bytes ({1:N2} MB)" -f $ExeBytes, ($ExeBytes / 1MB))
Write-Host ("WebView2Loader.dll: {0:N0} bytes ({1:N2} KB)" -f $DllBytes, ($DllBytes / 1KB))
Write-Host ("ui/ runtime assets: {0:N0} bytes ({1:N2} MB)" -f $UiBytes, ($UiBytes / 1MB))
Write-Host ("Total Unpacked    : {0:N0} bytes ({1:N2} MB)" -f $TotalUnpackedBytes, ($TotalUnpackedBytes / 1MB))
Write-Host ("Portable .zip     : {0:N0} bytes ({1:N2} MB)" -f $ZipBytes, ($ZipBytes / 1MB))
Write-Host ("Output Zip Path   : {0}" -f $ZipPath)
