#Requires -Version 5.1
<#
.SYNOPSIS
    Removes the "Open with qBitLauncher" File Explorer context menu entries.
#>
[CmdletBinding()]
param()

$ErrorActionPreference = "Stop"

$keys = @(
    "HKCU:\Software\Classes\Directory\Background\shell\qBitLauncher",
    "HKCU:\Software\Classes\Directory\shell\qBitLauncher",
    "HKCU:\Software\Classes\*\shell\qBitLauncher"
)

foreach ($key in $keys) {
    if (Test-Path $key) {
        Remove-Item -Path $key -Recurse -Force
    }
}

Write-Host "Removed 'Open with qBitLauncher' context menu entries." -ForegroundColor Yellow
