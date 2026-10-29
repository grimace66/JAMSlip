#Requires -RunAsAdministrator
#Requires -Version 5.1
<#
.SYNOPSIS
    Slipstreams the latest updates into Windows 11 (24H2 / 25H2 / 26H2) installation media.

.DESCRIPTION
    Launcher for Update-WindowsMedia.ps1 - keep it in the same folder as that script and
    WindowsMediaRefresh.Common.psm1. Stops if the ISO is not Windows 11 24H2, 25H2 or 26H2.
    Every kept edition, its WinRE and both boot.wim images are patched separately.
    Default output: a standard ISO plus a "- PCA2023" ISO made with Microsoft's Make2023BootableMedia.ps1 (KB5053484).
    Run Get-Help .\Update-WindowsMedia.ps1 -Full for every option.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Update-Win11Media.ps1 -SourceIso "D:\ISO\source.iso"
.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Update-Win11Media.ps1 -SourceIso "D:\ISO\source.iso" -KeepEditions 2,4 -BootMedia PCA2023
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$SourceIso,
    [string]$OutputIso,
    [string]$OutputDir,
    [string]$WorkDir,
    [ValidateSet('PCA2011', 'PCA2023', 'Both')][string]$BootMedia = 'Both',
    [string[]]$KeepEditions,
    [switch]$UsePinnedUpdates,
    [string]$Make2023ScriptPath,
    [switch]$EnableNetFx3,
    [switch]$SkipDefender,
    [switch]$ResetBase,
    [switch]$KeepWorkFiles,
    [switch]$DetailedDismLog
)
$engine = Join-Path $PSScriptRoot 'Update-WindowsMedia.ps1'
if (-not (Test-Path -LiteralPath $engine)) { throw "Update-WindowsMedia.ps1 must be in the same folder as this script ($PSScriptRoot)." }
$forward = @{}
foreach ($key in $PSBoundParameters.Keys) { $forward[$key] = $PSBoundParameters[$key] }
$forward['BootMedia'] = $BootMedia
if ($KeepEditions) { $forward['KeepEditions'] = ($KeepEditions -join ',') }    # accepts 2,4 or "2,4"
& $engine @forward -ExpectedOs Win11
