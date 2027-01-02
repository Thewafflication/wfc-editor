<#
.SYNOPSIS
Builds the programs for a release: out/programs/<arch>.

.PARAMETER Wfc
The wfc.exe to build with: that of Build-Wfc.ps1. Programs of the released one
need the Visual C++ runtime, which a new Windows does not have.

.PARAMETER Arch
The processor that wfc.exe is for.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Wfc,
    [ValidateSet('x86', 'x64', 'arm64')][string]$Arch = 'x64'
)

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$about = Import-PowerShellDataFile "$PSScriptRoot/package.psd1"
$output = "$root/out/programs/$Arch"
$null = New-Item -ItemType Directory -Force $output
$machine = @{ x86 = 0x14c; x64 = 0x8664; arm64 = 0xaa64 }[$Arch]
foreach ($name in $about.Programs.Keys) {
    $file = "$output/$name.exe"
    & $Wfc build "$root/$name.vbp" -o $file $about.Programs[$name]
    if ($LASTEXITCODE) { throw "$name was not built." }
    $bytes = [IO.File]::ReadAllBytes($file)
    $header = [BitConverter]::ToInt32($bytes, 60) + 4
    if ([BitConverter]::ToUInt16($bytes, $header) -ne $machine) {
        throw "$name is not for $Arch."
    }
    if ([Text.Encoding]::Latin1.GetString($bytes) -match
        'VCRUNTIME140|MSVCP140') {
        throw "$name needs the Visual C++ runtime."
    }
    Get-Item $file
}
