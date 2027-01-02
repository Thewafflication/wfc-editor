<#
.SYNOPSIS
Builds the programs for a release: out/programs/<arch>.

.DESCRIPTION
wfc puts every file of a project's folder into the program. So it builds a copy
that has the source files only, beside copies of the other repositories.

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
$clean = "$root/out/sources-$Arch"
if (Test-Path $clean) { Remove-Item -Recurse -Force $clean }
$types = '*.vbp', '*.bas', '*.cls', '*.frm', '*.frx'
foreach ($name in @($about.Name) + @($about.Parts.Keys)) {
    $from = if ($name -eq $about.Name) { $root } else { "$root/../$name" }
    $null = New-Item -ItemType Directory -Force "$clean/$name"
    $files = @(git -C $from ls-files -- $types | Where-Object { $_ -notmatch '/' })
    if (-not $files) { throw "No source files in $from." }
    foreach ($file in $files) { Copy-Item "$from/$file" "$clean/$name" }
}
$machine = @{ x86 = 0x14c; x64 = 0x8664; arm64 = 0xaa64 }[$Arch]
foreach ($name in $about.Programs.Keys) {
    $file = "$output/$name.exe"
    & $Wfc build "$clean/$($about.Name)/$name.vbp" -o $file $about.Programs[$name]
    if ($LASTEXITCODE) { throw "$name was not built." }
    $bytes = [IO.File]::ReadAllBytes($file)
    $header = [BitConverter]::ToInt32($bytes, 60) + 4
    if ([BitConverter]::ToUInt16($bytes, $header) -ne $machine) {
        throw "$name is not for $Arch."
    }
    $text = [Text.Encoding]::Latin1.GetString($bytes)
    if ($text -cmatch 'VCRUNTIME140|MSVCP140') {
        throw "$name needs the Visual C++ runtime."
    }
    if ($text.Contains('WPM_RELEASE') -or $text.Contains('.SYNOPSIS')) {
        throw "$name carries files that are not its source."
    }
    Get-Item $file
}
