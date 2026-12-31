<#
.SYNOPSIS
    Checks the release build of RSpreadsheet Desktop and copies it to the output folder as RSpreadsheet.exe.
.DESCRIPTION
    The executable is the whole application. This script refuses one that lacks its user interface or
    needs a DLL that Windows does not include.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$ReleaseBinDir = "",

    [Parameter(Mandatory = $false)]
    [string]$OutputDir = ""
)

$ErrorActionPreference = "Stop"

$RepoRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\..")).Path

if ([string]::IsNullOrWhiteSpace($ReleaseBinDir)) {
    $TargetDir = if ($env:CARGO_TARGET_DIR) { $env:CARGO_TARGET_DIR } else { Join-Path $RepoRoot "target" }
    $ReleaseBinDir = Join-Path $TargetDir "release"
}
if ([string]::IsNullOrWhiteSpace($OutputDir)) {
    $OutputDir = Join-Path $ReleaseBinDir "dist-portable"
}

New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
$Exe = Join-Path (Resolve-Path -LiteralPath $OutputDir).Path "RSpreadsheet.exe"
Copy-Item -LiteralPath (Join-Path $ReleaseBinDir "rspreadsheet.exe") -Destination $Exe -Force

$Text = [System.Text.Encoding]::GetEncoding(28591).GetString([System.IO.File]::ReadAllBytes($Exe))
foreach ($Dll in @("WebView2Loader.dll", "VCRUNTIME140.dll", "VCRUNTIME140_1.dll", "MSVCP140.dll", "libgcc_s_seh-1.dll", "libwinpthread-1.dll", "libstdc++-6.dll")) {
    if ($Text.IndexOf("$Dll`0", [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
        throw "RSpreadsheet.exe needs $Dll, which Windows does not include."
    }
}

# A GUI executable returns to the console at once, so its output is read through a pipe.
$Environment = (& $Exe --check-env | Out-String) | ConvertFrom-Json
if ($Environment.uiAssets -ne "embedded") {
    throw "RSpreadsheet.exe has no user interface of its own. Run 'pnpm -r run build', then build the release again."
}

Write-Host ("{0} ({1:N2} MB)" -f $Exe, ((Get-Item -LiteralPath $Exe).Length / 1MB))
