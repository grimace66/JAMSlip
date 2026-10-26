#Requires -RunAsAdministrator
#Requires -Version 5.1
<#
.SYNOPSIS
    Slipstreams the latest updates into Windows Server 2022 (second version: also builds a Windows UEFI CA 2023 bootable ISO) installation media.

.DESCRIPTION
    Launcher for Update-WindowsMedia.ps1 (keep both files in the same folder). Stops if the ISO is
    not WS2022. Every edition, WinRE and both boot.wim images are serviced separately and kept.
    By default builds two ISOs: a standard one (PCA 2011 boot manager) and a "- PCA2023" one made
    with Microsoft's Make2023BootableMedia.ps1 (KB5053484). See Get-Help .\Update-WindowsMedia.ps1 -Full.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Update-WS2022Media-PCA2023.ps1 -SourceIso "D:\ISO\source.iso"
.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Update-WS2022Media-PCA2023.ps1 -SourceIso "D:\ISO\source.iso" -BootMedia PCA2023
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$SourceIso,
    [string]$OutputIso,
    [string]$WorkDir,
    [ValidateSet('PCA2011','PCA2023','Both')][string]$BootMedia = 'Both',
    [switch]$UsePinnedUpdates,
    [string]$Make2023ScriptPath,
    [switch]$EnableNetFx3,
    [switch]$SkipDefender,
    [switch]$ResetBase
)
$engine = Join-Path $PSScriptRoot 'Update-WindowsMedia.ps1'
if (-not (Test-Path -LiteralPath $engine)) { throw "Update-WindowsMedia.ps1 must be in the same folder as this script ($PSScriptRoot)." }
$PSBoundParameters['BootMedia'] = $BootMedia
& $engine @PSBoundParameters -ExpectedOs WS2022
