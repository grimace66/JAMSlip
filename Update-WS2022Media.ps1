#Requires -RunAsAdministrator
#Requires -Version 5.1
<#
.SYNOPSIS
    Slipstreams the latest updates into Windows Server 2022 installation media.

.DESCRIPTION
    Original Server 2022 script, now a thin launcher so all patching code lives in one place.
    Launcher for Update-WindowsMedia.ps1 - keep it in the same folder as that script and
    WindowsMediaRefresh.Common.psm1. Stops if the ISO is not Windows Server 2022.
    Every kept edition, its WinRE and both boot.wim images are patched separately.
    Default output: one standard ISO (as the original version of this script did).
    Run Get-Help .\Update-WindowsMedia.ps1 -Full for every option.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Update-WS2022Media.ps1 -SourceIso "D:\ISO\source.iso"
.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Update-WS2022Media.ps1 -SourceIso "D:\ISO\source.iso" -KeepEditions 2,4 -BootMedia Both
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$SourceIso,
    [string]$OutputIso,
    [string]$OutputDir,
    [string]$WorkDir,
    [ValidateSet('PCA2011', 'PCA2023', 'Both')][string]$BootMedia = 'PCA2011',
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
& $engine @forward -ExpectedOs WS2022
