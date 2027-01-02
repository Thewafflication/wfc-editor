<#
.SYNOPSIS
Puts the programs into a WPM package: <name>-<arch>-<version>.zip.

.DESCRIPTION
It installs to a folder of its own, %LOCALAPPDATA%\Programs\<title>. WFC's
package has the same programs, with the commands, the Start menu entry and the
file types. So this one adds none of these, and neither touches the other.

.PARAMETER Arch
The processor of the programs in out/programs/<arch>.

.PARAMETER Wpm
Path of wpm.exe.

.PARAMETER SigningKey
File with the private key of the releases; unsigned without it.

.PARAMETER Output
Folder for the package.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('x86', 'x64', 'arm64')][string]$Arch,
    [Parameter(Mandatory)][string]$Wpm,
    [string]$SigningKey,
    [string]$Output = "$PSScriptRoot/../out/packages"
)

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$about = Import-PowerShellDataFile "$PSScriptRoot/package.psd1"
$name = $about.Name
$title = $about.Title
$version = (Get-Content "$root/VERSION" -TotalCount 1).Trim()
$revision = git -C $root rev-parse HEAD
$id = "$name-$Arch-$version"
$work = "$root/out/package-files-$Arch"
if (Test-Path $work) { Remove-Item -Recurse -Force $work }
$null = New-Item -ItemType Directory -Force "$work/.wpm", "$work/payload",
    $Output
foreach ($program in $about.Programs.Keys) {
    Copy-Item "$root/out/programs/$Arch/$program.exe" "$work/payload"
}
foreach ($file in @(git -C $root ls-files -- $about.Files)) {
    $target = "$work/payload/$file"
    $null = New-Item -ItemType Directory -Force (Split-Path $target)
    Copy-Item -LiteralPath "$root/$file" $target
}
if (-not (Test-Path "$work/payload/LICENSE")) { throw 'No LICENSE packed.' }
[IO.File]::WriteAllText("$work/payload/PACKAGE.txt", "$id`r`n")
# Where the source of the programs is.
$sources = @("https://github.com/Thewafflication/$name $revision")
foreach ($part in $about.Parts.Keys) {
    $commit = git -C "$root/../$part" rev-parse HEAD
    if ($LASTEXITCODE) { throw "$part is not beside this repository." }
    $sources += "https://github.com/Thewafflication/$part $commit"
}
$text = "The source of these programs:`r`n" + ($sources -join "`r`n")
[IO.File]::WriteAllText("$work/payload/SOURCES.txt", "$text`r`n")

$payload = (Resolve-Path "$work/payload").ProviderPath
$files = @(Get-ChildItem $payload -Recurse -File |
        ForEach-Object { $_.FullName.Substring($payload.Length + 1) })
$folders = @(Get-ChildItem $payload -Recurse -Directory |
        ForEach-Object { $_.FullName.Substring($payload.Length + 1) } |
        Sort-Object Length -Descending)
$install = @"
@echo off
setlocal
set "TO=%LOCALAPPDATA%\Programs\$title"
if not exist "%TO%\" mkdir "%TO%" || exit /b 1
xcopy "%~dp0..\payload\*" "%TO%\" /E /I /Q /Y /R
if errorlevel 1 (
  echo Could not write to %TO%. Close $title and try again.
  exit /b 1
)
echo $title $version is in %TO%
exit /b 0
"@
# An update does not run the remove.cmd of the version before. That one can be
# removed from WPM later, and must leave the newer programs alone.
$programs = ($about.Programs.Keys | ForEach-Object { "`"$_.exe`"" }) -join ' '
$remove = @"
@echo off
setlocal
set "AT=%LOCALAPPDATA%\Programs\$title"
set "FOUND="
if exist "%AT%\PACKAGE.txt" set /p FOUND=<"%AT%\PACKAGE.txt"
if not defined FOUND (
  echo $title is not installed for this user; nothing to remove.
  exit /b 0
)
if not "%FOUND%"=="$id" (
  echo %FOUND% is installed, not $id; it stays.
  exit /b 0
)
for %%F in ($programs) do (
  del /f /q "%AT%\%%~F" 2>nul
  if exist "%AT%\%%~F" (
    echo Could not remove %%~F. Close $title and try again.
    exit /b 1
  )
)
$(($files | ForEach-Object { "del /f /q `"%AT%\$_`" 2>nul" }) -join "`n")
$(($folders | ForEach-Object { "rmdir `"%AT%\$_`" 2>nul" }) -join "`n")
rmdir "%AT%" 2>nul
echo Removed $title $version
exit /b 0
"@
$package = @"
name=$name
version=$version
arch=$Arch
debug=false
description=$($about.About)
tags=$($about.Tags)
license=$($about.License)
maintainer=Jordan Waughtal
homepage=https://github.com/Thewafflication/$name
repo=https://github.com/Thewafflication/$name
source-revision=$revision
"@
$support = @{
    'install.cmd' = $install
    'remove.cmd' = $remove
    'package.txt' = $package
    'wpmignore.txt' = '.wpm/'
}
foreach ($file in $support.Keys) {
    $text = ($support[$file] -replace "`r?`n", "`r`n") + "`r`n"
    [IO.File]::WriteAllText("$work/.wpm/$file", $text, [Text.Encoding]::ASCII)
}
$arguments = @('build', (Resolve-Path $work).ProviderPath,
    (Resolve-Path $Output).ProviderPath)
if ($SigningKey) {
    $arguments += '--sign', (Resolve-Path $SigningKey).ProviderPath
}
& $Wpm @arguments | Out-Host
if ($LASTEXITCODE) { throw 'WPM did not build the package.' }
Get-Item "$Output/$id.zip"
