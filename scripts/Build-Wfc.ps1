<#
.SYNOPSIS
Builds the wfc.exe that makes the released programs: a released WFC from its
source, with the Visual C++ runtime linked in.

.DESCRIPTION
Programs of the released wfc.exe need that runtime, which a new Windows does
not have. Writes out/wfc-<version>-<arch>/wfc.exe; takes some minutes.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Version,
    [ValidateSet('x86', 'x64', 'arm64')][string]$Arch = 'x64',
    [string]$Work = "$PSScriptRoot/../out/wfc-source"
)

$ErrorActionPreference = 'Stop'
$target = "$PSScriptRoot/../out/wfc-$Version-$Arch"
$platform = @{ x86 = 'Win32'; x64 = 'x64'; arm64 = 'ARM64' }[$Arch]
if (-not (Test-Path "$Work/CMakeLists.txt")) {
    git clone --quiet --depth 1 --branch $Version --recurse-submodules `
        --shallow-submodules https://github.com/Thewafflication/wfc $Work
    if ($LASTEXITCODE) { throw 'The source of WFC could not be fetched.' }
}
cmake -S $Work -B "$Work/out/$Arch" -A $platform -DWFC_BUILD_TESTS=OFF `
    -DCMAKE_MSVC_RUNTIME_LIBRARY=MultiThreaded
if ($LASTEXITCODE) { throw 'CMake did not take the source of WFC.' }
cmake --build "$Work/out/$Arch" --config Release --target wfc --parallel `
    -- /verbosity:minimal
if ($LASTEXITCODE) { throw 'WFC was not built.' }
$null = New-Item -ItemType Directory -Force $target
Copy-Item "$Work/out/$Arch/Release/wfc.exe" $target
Get-Item "$target/wfc.exe"
