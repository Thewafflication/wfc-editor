<#
.SYNOPSIS
Fetches the repositories whose source files the programs are built with, in the
versions that scripts/package.psd1 names, and puts them beside this one.

.DESCRIPTION
A folder that is there already is left alone.
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$beside = Split-Path (Split-Path $PSScriptRoot)
$parts = (Import-PowerShellDataFile "$PSScriptRoot/package.psd1").Parts
foreach ($name in $parts.Keys) {
    if (Test-Path "$beside/$name") { "$name is there already."; continue }
    git -c advice.detachedHead=false clone --quiet --depth 1 `
        --branch $parts[$name] "https://github.com/Thewafflication/$name" `
        "$beside/$name"
    if ($LASTEXITCODE) { throw "$name could not be fetched." }
    "$name $($parts[$name])"
}
