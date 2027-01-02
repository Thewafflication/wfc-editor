<#
.SYNOPSIS
Installs the package with WPM for real, tries its programs alone and beside
WFC, and removes it.

.DESCRIPTION
For a Windows that is thrown away afterwards: the machine of a build service or
Windows Sandbox. It refuses to run elsewhere. WPM gets a data folder of its
own. WFC comes from its own public repository.

.PARAMETER Package
The package to install ...

.PARAMETER Repository
... or the address of a repository, from which WPM takes the newest one.

.PARAMETER Key
The public key to trust. Without it the package is taken unsigned.

.PARAMETER Version
The version that must come.

.PARAMETER Wpm
Path of wpm.exe.

.PARAMETER Arch
The processor of the package.

.PARAMETER Work
Folder for the test; what is in it is deleted.
#>
[CmdletBinding()]
param(
    [string]$Package,
    [string]$Repository,
    [string]$Key,
    [Parameter(Mandatory)][string]$Version,
    [Parameter(Mandatory)][string]$Wpm,
    [Parameter(Mandatory)][string]$Arch,
    [string]$Work = "$PSScriptRoot/../out/tests/package"
)

$ErrorActionPreference = 'Stop'
if (-not $env:GITHUB_ACTIONS -and
    -not (Test-Path 'C:\Users\WDAGUtilityAccount')) {
    throw 'Only for GitHub Actions or Windows Sandbox.'
}
$root = Split-Path $PSScriptRoot
$about = Import-PowerShellDataFile "$PSScriptRoot/package.psd1"
$name = $about.Name
$id = "$name-$Arch-$Version"
$folder = "$env:LOCALAPPDATA\Programs\$($about.Title)"
$programs = @($about.Programs.Keys | ForEach-Object { "$_.exe" })
if (Test-Path $Work) { Remove-Item -Recurse -Force $Work }
$Work = (New-Item -ItemType Directory -Force $Work).FullName
$env:WPM_DATA_DIR = "$Work\wpm"
$script:passed = $script:wrong = 0

function Test-Value([string]$Name, $Got, $Wanted) {
    if ("$Got" -ceq "$Wanted") {
        $script:passed++
        "pass  $Name"
    } else {
        $script:wrong++
        "FAIL  $Name`n  got    [$Got]`n  wanted [$Wanted]"
    }
}
function Invoke-Wpm {
    $script:text = & $Wpm @args 2>&1 | Out-String
    $script:code = $LASTEXITCODE
    Write-Host "> wpm $args`n$text"
}
# What only WFC's package may change: paths, the Start menu, the file types
# and the list of apps.
function Get-Surroundings {
    $state = @()
    $state += foreach ($target in 'User', 'Machine') {
        [Environment]::GetEnvironmentVariable('Path', $target)
        [Environment]::GetEnvironmentVariable('WFC_HOME', $target)
    }
    $state += foreach ($menu in 'Programs', 'CommonPrograms') {
        $place = [Environment]::GetFolderPath($menu)
        if ($place) {
            Get-ChildItem $place -Recurse -File -ErrorAction Ignore |
                Where-Object Name -Match 'WFC' | ForEach-Object FullName
        }
    }
    $state += foreach ($hive in 'HKCU:', 'HKLM:') {
        foreach ($type in '.vbp', '.frm', '.bas', '.cls') {
            $key = "$hive\Software\Classes\$type"
            $item = Get-Item $key -ErrorAction Ignore
            "$key $(if ($item) { $item.GetValue('') })"
        }
        $apps = "$hive\Software\Microsoft\Windows\CurrentVersion\Uninstall"
        (Get-ChildItem $apps -ErrorAction Ignore).PSChildName
    }
    $state -join "`n"
}
function Get-WfcFile {
    $files = Get-ChildItem $wfc -Recurse -File |
        Get-FileHash | ForEach-Object { "$($_.Path) $($_.Hash)" }
    $files -join "`n"
}
function Test-Program([string]$Name, [string]$Where, [switch]$NoWfc) {
    $global:LASTEXITCODE = 0
    & "$root\tests\package\Test-Programs.ps1" -Folder $Where -Arch $Arch `
        -Work "$Work\programs" -NoWfc:$NoWfc
    Test-Value $Name $LASTEXITCODE 0
}

Test-Value 'nothing there before' (Test-Path $folder) 'False'
Test-Value 'no WFC on this PC' ("$env:WFC_HOME" +
    (Get-Command wfc -ErrorAction Ignore).Source) ''
$before = Get-Surroundings
$install = @('install', $name, '--arch', $Arch)
if (-not $Repository) {
    $install = @('install', (Resolve-Path $Package).ProviderPath)
}
if ($Key) {
    if (-not $Repository) {
        Invoke-Wpm verify $install[1]
        Test-Value 'refused before the key is trusted' ($code -ne 0) 'True'
    }
    Invoke-Wpm trust add (Resolve-Path $Key).ProviderPath
    Test-Value 'trust' $code 0
} else { $install += '--allow-unsigned' }
if ($Repository) {
    Invoke-Wpm repo add $Repository
    Test-Value 'repo add' $code 0
    Invoke-Wpm update
    Test-Value 'update' $code 0
}
Invoke-Wpm @install
Test-Value 'install' $code 0
Test-Value 'says where' $text.Contains("is in $folder") 'True'
Test-Value 'version' (Get-Content "$folder\PACKAGE.txt") $id
Test-Value 'nothing outside its folder' ((Get-Surroundings) -ceq $before) 'True'
Test-Program 'the programs work without WFC' $folder -NoWfc

# Beside WFC, which has the same programs.
Invoke-Wpm trust add "$root\release_keys\wfc-release.public"
$releases = 'https://github.com/Thewafflication/wfc/releases'
Invoke-Wpm repo add "$releases/latest/download"
Invoke-Wpm update
Invoke-Wpm install wfc --arch $Arch
Test-Value 'install WFC' $code 0
foreach ($target in 'User', 'Machine') {
    $home_ = [Environment]::GetEnvironmentVariable('WFC_HOME', $target)
    if ($home_) { $wfc = $home_ }
}
$env:WFC_HOME = $wfc
$wfcPackage = (& $Wpm list | Out-String) -match 'wfc-(x86|x64|arm64)-\d+(\.\d+)+'
$wfcPackage = if ($wfcPackage) { $Matches[0] }
$wfcFiles = Get-WfcFile
$beside = Get-Surroundings
Test-Value 'WFC left the programs alone' (Get-Content "$folder\PACKAGE.txt") $id
Test-Program 'the programs work beside WFC' $folder
Invoke-Wpm remove $id
Test-Value 'remove beside WFC' "$code $(Test-Path $folder)" '0 False'
Test-Value 'WFC keeps its files' ((Get-WfcFile) -ceq $wfcFiles) 'True'
Test-Value 'WFC keeps its entries' ((Get-Surroundings) -ceq $beside) 'True'
$bin = (Get-ChildItem $wfc -Recurse -Filter $programs[0])[0].DirectoryName
Test-Program 'the programs of WFC still work' $bin
Invoke-Wpm @install
Test-Value 'install beside WFC' $code 0
Test-Value 'WFC keeps its files again' ((Get-WfcFile) -ceq $wfcFiles) 'True'
Invoke-Wpm remove $wfcPackage
Test-Value 'remove WFC' $code 0
Test-Value 'WFC is gone' (Test-Path "$bin\wfc.exe") 'False'
Remove-Item Env:WFC_HOME
Test-Program 'the programs work after WFC is gone' $folder -NoWfc

# As after an update: the version before goes from WPM, the programs stay.
Set-Content "$folder\PACKAGE.txt" "$name-$Arch-999.0.0"
Invoke-Wpm remove $id
$there = @($programs | Where-Object { Test-Path "$folder\$_" }).Count
Test-Value 'newer programs stay' "$code $there" "0 $($programs.Count)"
Invoke-Wpm @install
Test-Value 'install over another' (Get-Content "$folder\PACKAGE.txt") $id
Set-Content "$folder\mine.txt" 'A file of the user.'
Invoke-Wpm remove $id
$left = (Get-ChildItem $folder -Recurse).Name -join ' '
Test-Value 'only a file of the user stays' "$code $left" '0 mine.txt'
$machine = [Runtime.InteropServices.RuntimeInformation]::OSArchitecture
$how = if ($Key) { 'signed' } else { 'unsigned' }
"$passed passed, $wrong failed ($Arch, $machine Windows, $how)"
exit $wrong
