#Requires -Version 5.1
<#
.SYNOPSIS
    Installs the "Open with qBitLauncher" File Explorer context menu for folders and folder backgrounds.
#>
[CmdletBinding()]
param()

$ErrorActionPreference = "Stop"
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$exePath = Join-Path $scriptDir "qBitLauncher.exe"
$icoPath = Join-Path $scriptDir "qBitLauncher Logo.ico"

if (-not (Test-Path $exePath)) {
    throw "qBitLauncher.exe not found at: $exePath"
}

$entries = @(
    @{ Key = "HKCU:\Software\Classes\Directory\Background\shell\qBitLauncher"; Arg = "%V" },
    @{ Key = "HKCU:\Software\Classes\Directory\shell\qBitLauncher";            Arg = "%1" },
    @{ Key = "HKCU:\Software\Classes\*\shell\qBitLauncher";                    Arg = "%1" }
)

foreach ($entry in $entries) {
    $cmdKey = Join-Path $entry.Key "command"
    New-Item -Path $cmdKey -Force | Out-Null
    Set-ItemProperty -Path $entry.Key -Name "(Default)" -Value "Open with qBitLauncher"
    if (Test-Path $icoPath) {
        Set-ItemProperty -Path $entry.Key -Name "Icon" -Value $icoPath
    }
    Set-ItemProperty -Path $cmdKey -Name "(Default)" -Value "`"$exePath`" `"$($entry.Arg)`""
}

Write-Host "Installed 'Open with qBitLauncher' context menu for folders and folder backgrounds." -ForegroundColor Green
Write-Host "Target: $exePath"
