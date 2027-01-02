<#
.SYNOPSIS
Tries the programs in a folder. The exit code is the number of failures.

.PARAMETER NoWfc
There is no WFC on this PC, and the editor has to say so.
#>
param(
    [Parameter(Mandatory)][string]$Folder,
    [string]$Arch,
    [Parameter(Mandatory)][string]$Work,
    [switch]$NoWfc
)

$ErrorActionPreference = 'Stop'
$tests = "$(Split-Path $PSScriptRoot)/vb6proj"
if (Test-Path $Work) { Remove-Item -Recurse -Force $Work }
$null = New-Item -ItemType Directory -Force $Work
# (A backslash in a .steps case would quote the letter after it.)
$forward = $Work -replace '\\', '/'
$script:failed = 0
function Write-Result([string]$Name, [bool]$Good) {
    if (-not $Good) { $script:failed++ }
    "$(if ($Good) { 'pass' } else { 'FAIL' })  $Name ($Arch)"
}

$cases = @(Get-ChildItem "$tests/cases" | Where-Object Extension -In `
        '.args', '.steps' | ForEach-Object { , @('vb6proj', $_.FullName) })
$cases += , @('vb6projw', "$tests/release/forms-smoke.ui")
foreach ($case in $cases) {
    $name = [IO.Path]::GetFileNameWithoutExtension($case[1])
    cmake "-DPROGRAM=$Folder\$($case[0]).exe" "-DFIXTURES=$tests/fixtures" `
        "-DCASE=$($case[1])" `
        "-DEXPECTED=$([IO.Path]::ChangeExtension($case[1], 'expected'))" `
        "-DSCRATCH=$forward/$name" -P "$tests/run_vb6proj_case.cmake" | Out-Host
    Write-Result "$($case[0]) $name" ($LASTEXITCODE -eq 0)
}

# The editor as a user starts it, with a project.
$env:WFC_EDITOR_SETTINGS = "$Work\settings.ini"
$sample = "$Work\a project"
Copy-Item "$tests/fixtures" $sample -Recurse
$editor = Start-Process "$Folder\wfceditor.exe" "`"$sample\Sample.vbp`"" `
    -PassThru
$wanted = 'Sample - WFC Editor'
for ($i = 0; $i -lt 150 -and -not $editor.HasExited -and
    $editor.MainWindowTitle -ne $wanted; $i++) {
    Start-Sleep -Milliseconds 200
    $editor.Refresh()
}
$title = if (-not $editor.HasExited) { $editor.MainWindowTitle }
Write-Result "wfceditor opens a project [$title]" ($title -eq $wanted)
if (-not $editor.HasExited) { $null = $editor.CloseMainWindow() }
$ended = $editor.WaitForExit(20000)
if (-not $ended) { Stop-Process $editor; $editor.WaitForExit() }
Write-Result 'wfceditor ends' $ended

# A new shell needs WFC. (The path is that of the script: no project.)
$lines = @('wait 200', 'answer msgbox 1', 'click frmEditor.mnuShell(0)',
    'wait 500', 'get frmEditor.txtConsole text', 'close frmEditor')
if (-not $NoWfc) { $lines = $lines -ne 'answer msgbox 1' }
Set-Content "$Work\shell.ui" $lines
$shell = Start-Process "$Folder\wfceditor.exe" -PassThru `
    -ArgumentList '--ui-script', "`"$Work\shell.ui`"" `
    -RedirectStandardOutput "$Work\shell.txt"
$ended = $shell.WaitForExit(60000)
if (-not $ended) { Stop-Process $shell; $shell.WaitForExit() }
$text = [string](Get-Content "$Work\shell.txt" -Raw)
$missing = $text.Contains('Cannot find wfc.exe')
$what = if ($NoWfc) { 'says that WFC is missing' } else { 'finds WFC' }
Write-Result "wfceditor $what" ($ended -and
    $text.Contains('txtConsole.text') -and $missing -eq [bool]$NoWfc)
if ($failed) { $text }
exit $failed
