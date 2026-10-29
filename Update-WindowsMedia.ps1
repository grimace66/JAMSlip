#Requires -RunAsAdministrator
#Requires -Version 5.1
<#
.SYNOPSIS
    Slipstreams the latest updates into Windows Server 2022, Windows Server 2025 or Windows 11
    (24H2 / 25H2 / 26H2) installation media, optionally removes editions, and can build a
    "Windows UEFI CA 2023" bootable ISO with Microsoft's Make2023BootableMedia.ps1 (KB5053484).

.DESCRIPTION
    The OS is detected from install.wim / install.esd on the ISO. Every image is serviced
    separately: each kept edition in install.wim, the WinRE inside each edition, and both
    boot.wim images. The original ISO is mounted read-only and never changed.

    Order follows Microsoft Learn "Update Windows installation media with Dynamic Update":
      WinRE   : latest cumulative update (servicing stack) -> Safe OS Dynamic Update -> cleanup -> export
      Main OS : latest cumulative update -> cleanup -> [.NET 3.5] -> .NET cumulative update -> export
      WinPE   : latest cumulative update -> cleanup -> export
      Media   : Setup Dynamic Update -> setup.exe/setuphost.exe, boot manager, boot.stl from WinPE
    Then optionally the Microsoft Defender update for OS images, and the ISO(s).

    Windows 11 24H2+ / Server 2025 cumulative updates may need checkpoint cumulative updates
    (e.g. KB5043080); they are downloaded into the same folder as the target update so DISM
    installs only what each image needs. RTM Windows Server 2022 media first gets KB5030216
    (Sept 2023), which current updates require offline.

    Three modes:
      (default)     service the media and build ISO(s)
      -PlanOnly     detect OS/build/editions, look up the needed packages, write them to -PlanPath
                    (used by the GUI's review step; nothing is serviced)
      -CleanupOnly  discard images left mounted under -WorkDir by an interrupted run

    Security measures (see also WindowsMediaRefresh.Common.psm1):
      - the work folder is restricted to Administrators/SYSTEM; junctions inside are refused
      - downloads only over HTTPS from Microsoft hosts; every update package is checked against
        the SHA-1 the catalog publishes and against its Microsoft Authenticode signature
      - scripts that are executed (Make2023BootableMedia.ps1, the Defender kit script) must carry
        a valid Microsoft signature
      - child processes get arguments through a quoting helper that rejects embedded quotes

.PARAMETER SourceIso
    Original ISO. Mounted read-only; never modified.
.PARAMETER OutputIso
    Exact path for the standard ISO (the PCA2023 ISO gets " - PCA2023" added). Fails if it exists.
.PARAMETER OutputDir
    Folder for the new ISO(s) when -OutputIso isn't given (default: the source ISO's folder).
    Names get " (2)", " (3)" ... rather than overwriting an existing ISO.
.PARAMETER WorkDir
    Scratch folder on a local NTFS drive, no spaces. Needs ~45 GB (60 GB with -BootMedia Both/PCA2023).
.PARAMETER BootMedia
    PCA2011 = standard ISO, PCA2023 = only the Windows UEFI CA 2023 ISO, Both (default) = both.
.PARAMETER KeepEditions
    Comma-separated install.wim index numbers (as listed on the source ISO) to keep and patch,
    e.g. "2,4". All other editions are removed from the new ISO. Default: keep every edition.
.PARAMETER ExpectedOs
    Stop unless the ISO is this OS (WS2022, WS2025, Win11). Used by the launcher scripts.
.PARAMETER PlanOnly
    Only write the update plan to -PlanPath (see DESCRIPTION).
.PARAMETER PlanPath
    With -PlanOnly: where to write the plan. Otherwise: apply exactly the packages in this plan.
.PARAMETER UsePinnedUpdates
    Use the package list built into this script instead of looking up the newest on the catalog.
.PARAMETER Make2023ScriptPath
    Use this copy of Make2023BootableMedia.ps1 instead of downloading the latest from Microsoft.
    It must still carry a valid Microsoft signature.
.PARAMETER EnableNetFx3
    Also enable .NET Framework 3.5 in every kept edition (source: \sources\sxs on the media).
.PARAMETER SkipDefender
    Don't apply the Microsoft Defender update for OS installation images.
.PARAMETER ResetBase
    /ResetBase on the editions (smaller image; installed updates can't be uninstalled afterwards).
.PARAMETER KeepWorkFiles
    Keep the extracted media in -WorkDir after a successful run (deleted by default to free ~15 GB).
.PARAMETER DetailedDismLog
    Log DISM package operations at "WarningsInfo" level (default "Warnings"; detailed logs reach GBs).
.PARAMETER UiLog
    Also append every progress line to this file (the GUI shows it live).
.PARAMETER CleanupOnly
    Discard any images left mounted under -WorkDir and dismount the ISOs (used after Cancel).

.EXAMPLE
    .\Update-WindowsMedia.ps1 -SourceIso D:\ISO\Server2022.iso
.EXAMPLE
    .\Update-WindowsMedia.ps1 -SourceIso D:\ISO\Win11_25H2.iso -KeepEditions 6 -BootMedia PCA2023
#>
[CmdletBinding(DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory)][ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$SourceIso,
    [string]$OutputIso,
    [string]$OutputDir,
    [string]$WorkDir = 'C:\WinMediaRefresh',
    [ValidateSet('PCA2011', 'PCA2023', 'Both')][string]$BootMedia = 'Both',
    [ValidatePattern('^\s*\d+(\s*,\s*\d+)*\s*$')][string]$KeepEditions,
    [ValidateSet('WS2022', 'WS2025', 'Win11')][string]$ExpectedOs,
    [switch]$PlanOnly,
    [string]$PlanPath,
    [switch]$UsePinnedUpdates,
    [string]$Make2023ScriptPath,
    [switch]$EnableNetFx3,
    [switch]$SkipDefender,
    [switch]$ResetBase,
    [switch]$KeepWorkFiles,
    [switch]$DetailedDismLog,
    [string]$UiLog,
    [switch]$CleanupOnly
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'      # Invoke-WebRequest is many times faster without the progress bar
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
Import-Module (Join-Path $PSScriptRoot 'WindowsMediaRefresh.Common.psm1') -Force -DisableNameChecking

#region ---- Constants ---------------------------------------------------------------------------

$CatalogBase      = 'https://www.catalog.update.microsoft.com'
$KbArticleUrl     = 'https://support.microsoft.com/help/{0}'                 # {0} = KB number without "KB"
$DefenderKitUrl   = 'https://go.microsoft.com/fwlink/?linkid=2144531'         # defender-update-kit-x64.zip
$Make2023Url      = 'https://go.microsoft.com/fwlink/?linkid=2312820'         # Make2023BootableMedia.ps1 (KB5053484)
$CDN              = 'https://catalog.sf.dl.delivery.mp.microsoft.com/filestreamingservice/files'
$TrustedHostSuffixes = @('.windowsupdate.com', '.microsoft.com')                # package downloads must come from these
$MinFreeGB        = @{ OneIso = 45; TwoIsos = 60 }
$LogRetentionDays = 30

#endregion

#region ---- Logging -----------------------------------------------------------------------------

function Get-TimeStamp { '{0:HH:mm:ss}' -f (Get-Date) }
function Write-Step([string]$Message) { Write-Host "$(Get-TimeStamp)  $Message" -ForegroundColor Cyan }
function Write-Note([string]$Message) { Write-Host "$(Get-TimeStamp)  $Message" -ForegroundColor DarkGray }

# With -UiLog, everything written with Write-Host/Write-Warning (including the Defender kit's
# own output) is also appended to that file, which the GUI reads live. These proxies shadow the
# cmdlets for this script and anything it calls in-process.
if ($UiLog) {
    function Write-UiLog([string]$Text) {
        for ($attempt = 0; $attempt -lt 5; $attempt++) {
            try { [IO.File]::AppendAllText($UiLog, $Text + [Environment]::NewLine); return } catch { Start-Sleep -Milliseconds 50 }
        }
    }
    function Write-Host {
        [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidOverwritingBuiltInCmdlets', '', Justification = 'Deliberate: mirrors console output to the GUI log.')]
        param([Parameter(Position = 0, ValueFromRemainingArguments = $true)]$Object, $ForegroundColor, $BackgroundColor, [switch]$NoNewline, $Separator = ' ')
        $text = (@($Object) | ForEach-Object { "$_" }) -join $Separator
        Write-UiLog $text
        $splat = @{ Object = $text }
        if ($ForegroundColor) { $splat.ForegroundColor = $ForegroundColor }
        if ($NoNewline)       { $splat.NoNewline = $true }
        Microsoft.PowerShell.Utility\Write-Host @splat
    }
    function Write-Warning {
        [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidOverwritingBuiltInCmdlets', '', Justification = 'Deliberate: mirrors console output to the GUI log.')]
        param([Parameter(Position = 0)][string]$Message)
        Write-UiLog "WARNING: $Message"
        Microsoft.PowerShell.Utility\Write-Warning $Message
    }
}

#endregion

#region ---- OS profiles -------------------------------------------------------------------------
# Each profile holds the catalog search, the title rules that pick each package type, and a
# built-in package list (verified on the Microsoft Update Catalog 2026-10-29) used with
# -UsePinnedUpdates or when the catalog can't be reached.

function New-TitleRule([string]$Pattern, [string]$ProductsMatch, [string]$ProductsNotMatch) {
    # Returns a filter scriptblock for Where-Object over catalog rows.
    $text = "`$_.Title -match '$Pattern'"
    if ($ProductsMatch)    { $text += " -and `$_.Products -match '$ProductsMatch'" }
    if ($ProductsNotMatch) { $text += " -and `$_.Products -notmatch '$ProductsNotMatch'" }
    [scriptblock]::Create($text)
}

function Get-OsProfile {
    [CmdletBinding()]
    param([Parameter(Mandatory)][ValidateSet('WS2022', 'WS2025', 'Win11')][string]$Os, [string]$Version)

    switch ($Os) {
        'WS2022' {
            $name = 'Microsoft server operating system,? version 21H2'
            return @{
                Os = 'WS2022'; Label = 'Windows Server 2022'; Build = 20348; MinHostBuild = 20348
                Query = '{0} Microsoft server operating system version 21H2'
                Rules = [ordered]@{
                    LCU     = New-TitleRule "^\d{4}-\d{2} Cumulative Update for $name for x64-based Systems \(KB\d+\)"
                    SafeOS  = New-TitleRule "^\d{4}-\d{2} Dynamic Update for $name for x64" 'Safe OS'
                    SetupDU = New-TitleRule "^\d{4}-\d{2} Dynamic Update for $name for x64" '' 'Safe OS'
                    DotNet  = New-TitleRule "^\d{4}-\d{2} Cumulative Update for \.NET Framework 3\.5 and 4\.8 for $name for x64"
                }
                Baseline = @{ KB = 'KB5030216'; MinUBR = 1970
                              Title = '2023-09 Cumulative Update for Microsoft server operating system version 21H2 for x64-based Systems (KB5030216)'
                              Urls = @('https://catalog.s.download.windowsupdate.com/c/msdownload/update/software/secu/2023/09/windows10.0-kb5030216-x64_cbe587155f9818548b75f65d5cd41d341ed2fc61.msu') }
                KnownUBR = @{ KB5126655 = 5761; KB5134140 = 5773 }
                Pinned = [ordered]@{
                    LCU     = @{ KB = 'KB5134140'; Title = '2026-10 Cumulative Update for Microsoft server operating system version 21H2 for x64-based Systems (KB5134140)'
                                 Urls = @('https://catalog.s.download.windowsupdate.com/d/msdownload/update/software/updt/2026/10/windows10.0-kb5134140-x64_eaa8859f91f07f255a2283b36781995b54f5c86b.msu') }
                    SafeOS  = @{ KB = 'KB5126667'; Title = '2026-10 Dynamic Update for Microsoft server operating system version 21H2 for x64-based Systems (KB5126667) [Safe OS]'
                                 Urls = @('https://catalog.s.download.windowsupdate.com/d/msdownload/update/software/crup/2026/10/windows10.0-kb5126667-x64_8990d143fad056f8cdc7c0307cf7c318a27f64ac.cab') }
                    SetupDU = @{ KB = 'KB5126658'; Title = '2026-10 Dynamic Update for Microsoft server operating system version 21H2 for x64-based Systems (KB5126658) [Setup]'
                                 Urls = @('https://catalog.s.download.windowsupdate.com/c/msdownload/update/software/crup/2026/10/windows10.0-kb5126658-x64_0ec6b8330918dc17226562ea155e7357acf46249.cab') }
                    DotNet  = @{ KB = 'KB5127687'; Title = '2026-10 Cumulative Update for .NET Framework 3.5 and 4.8 for Microsoft server operating system version 21H2 for x64 (KB5127687)'
                                 Urls = @('https://catalog.s.download.windowsupdate.com/d/msdownload/update/software/secu/2026/10/windows10.0-kb5127687-x64-ndp48_ea99577fc39bf62051a7a4c0bdf4ddd69820e62d.msu') }
                }
            }
        }
        'WS2025' {
            $name = 'Microsoft server operating system,? version 24H2'
            return @{
                Os = 'WS2025'; Label = 'Windows Server 2025'; Build = 26100; MinHostBuild = 26100
                Query = '{0} Microsoft server operating system version 24H2'
                Rules = [ordered]@{
                    LCU     = New-TitleRule "^\d{4}-\d{2} Cumulative Update for $name for x64-based Systems \(KB\d+\)"
                    SafeOS  = New-TitleRule "^\d{4}-\d{2} Safe OS Dynamic Update for $name for x64"
                    SetupDU = New-TitleRule "^\d{4}-\d{2} Setup Dynamic Update for $name for x64"
                    DotNet  = New-TitleRule "^\d{4}-\d{2} Cumulative Update for \.NET Framework 3\.5 and 4\.8\.1 for $name for x64"
                }
                Baseline = $null
                KnownUBR = @{ KB5126646 = 33650; KB5134137 = 33674 }
                Pinned = [ordered]@{
                    LCU     = @{ KB = 'KB5134137'; Title = '2026-10 Cumulative Update for Microsoft server operating system version 24H2 for x64-based Systems (KB5134137) (26100.33674)'
                                 Urls = @("$CDN/366df77f-1abc-4f70-9910-fa28f18b14f0/public/windows11.0-kb5134137-x64_9c49349835ddc05222fd76e928d92d3a99e3497f.msu",
                                          "$CDN/d8b7f92b-bd35-4b4c-96e5-46ce984b31e0/public/windows11.0-kb5043080-x64_953449672073f8fb99badb4cc6d5d7849b9c83e8.msu") }
                    SafeOS  = @{ KB = 'KB5126660'; Title = '2026-10 Safe OS Dynamic Update for Microsoft server operating system version 24H2 for x64-based Systems (KB5126660)'
                                 Urls = @("$CDN/90c8ab9b-d635-4f9d-acc3-34c28cf58205/public/windows11.0-kb5126660-x64_a9a10df97394035d5b319a76fc623747a0d0bf3e.cab") }
                    SetupDU = @{ KB = 'KB5127359'; Title = '2026-10 Setup Dynamic Update for Microsoft server operating system version 24H2 for x64-based Systems (KB5127359)'
                                 Urls = @("$CDN/80770849-cfb0-49d6-b64d-82df54b65663/public/windows11.0-kb5127359-x64_5083811829660154413d2f031f6c7f813924b9d0.cab") }
                    DotNet  = @{ KB = 'KB5127690'; Title = '2026-10 Cumulative Update for .NET Framework 3.5 and 4.8.1 for Microsoft server operating system version 24H2 for x64 (KB5127690)'
                                 Urls = @("$CDN/160d2d32-f1f8-42d8-8c04-db9b7c3cdb71/public/windows11.0-kb5127690-x64-ndp481_2799c97224d973d4b106f7b02cf27a493c38ed95.msu") }
                }
            }
        }
        'Win11' {
            if ($Version -notin '24H2', '25H2', '26H2') { throw "Unsupported Windows 11 version '$Version'." }
            $name  = "Windows 11,? [Vv]ersion $Version"
            $build = @{ '24H2' = 26100; '25H2' = 26200; '26H2' = 26300 }[$Version]
            $dotnet = if ($Version -eq '26H2') {
                @{ KB = 'KB5127694'; Urls = @("$CDN/c1521a9e-28f5-4040-8a13-b8df59c3b2a8/public/windows11.0-kb5127694-x64-ndp481_a1a6f6d3c61e46a77278881fc5f7245bcf09ce3f.msu") }
            } else {
                @{ KB = 'KB5127690'; Urls = @("$CDN/160d2d32-f1f8-42d8-8c04-db9b7c3cdb71/public/windows11.0-kb5127690-x64-ndp481_2799c97224d973d4b106f7b02cf27a493c38ed95.msu") }
            }
            $dotnet.Title = "2026-10 Cumulative Update for .NET Framework 3.5 and 4.8.1 for Windows 11, version $Version for x64 ($($dotnet.KB))"
            return @{
                Os = 'Win11'; Label = "Windows 11, version $Version"; Build = $build; MinHostBuild = 26100
                Query = "{0} Windows 11 Version $Version"
                Rules = [ordered]@{
                    LCU     = New-TitleRule "^\d{4}-\d{2} Cumulative Update for $name for x64-based Systems \(KB\d+\)"
                    SafeOS  = New-TitleRule "^\d{4}-\d{2} Safe OS Dynamic Update for $name for x64"
                    SetupDU = New-TitleRule "^\d{4}-\d{2} Setup Dynamic Update for $name for x64"
                    DotNet  = New-TitleRule "^\d{4}-\d{2} Cumulative Update for \.NET Framework 3\.5 and 4\.8\.1 for $name for x64"
                }
                Baseline = $null
                KnownUBR = @{ KB5127648 = 9711; KB5134133 = 9725 }
                Pinned = [ordered]@{
                    LCU     = @{ KB = 'KB5134133'; Title = "2026-10 Cumulative Update for Windows 11, version $Version for x64-based Systems (KB5134133) ($build.9725)"
                                 Urls = @("$CDN/4d03ecda-f542-4c31-a4dc-a74fe3ce721f/public/windows11.0-kb5134133-x64_0e59d2f988a5422dfb489e97faed3b3835fc7568.msu",
                                          "$CDN/d8b7f92b-bd35-4b4c-96e5-46ce984b31e0/public/windows11.0-kb5043080-x64_953449672073f8fb99badb4cc6d5d7849b9c83e8.msu") }
                    SafeOS  = @{ KB = 'KB5127654'; Title = "2026-10 Safe OS Dynamic Update for Windows 11, version $Version for x64-based Systems (KB5127654)"
                                 Urls = @("$CDN/f8397943-4d37-43cb-a167-74b567556f37/public/windows11.0-kb5127654-x64_87d6bc65b7b39cdd33e9570c7aff97e28ba31c2b.cab") }
                    SetupDU = @{ KB = 'KB5127650'; Title = "2026-10 Setup Dynamic Update for Windows 11, version $Version for x64-based Systems (KB5127650)"
                                 Urls = @("$CDN/019a2022-8528-44c7-ae4b-8089ccd0e996/public/windows11.0-kb5127650-x64_1e7fa0c7483710dcab60ee0ef8fe15cfeabd190f.cab") }
                    DotNet  = $dotnet
                }
            }
        }
    }
}

function Resolve-OsProfile {
    <# .SYNOPSIS  Picks the OS profile from the metadata of index 1 of install.wim/.esd. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ImagePath)
    $info  = Get-WindowsImage -ImagePath $ImagePath -Index 1
    $build = ([version]$info.Version).Build
    if ("$($info.Architecture)" -notin '9', 'x64', 'amd64') { throw "Only x64 media is supported (image architecture: $($info.Architecture))." }
    if ($info.InstallationType -like 'Server*') {
        switch ($build) {
            20348   { return (Get-OsProfile -Os 'WS2022') }
            26100   { return (Get-OsProfile -Os 'WS2025') }
            default { throw "Unsupported Windows Server build $build (supported: 20348 = 2022, 26100 = 2025)." }
        }
    }
    switch ($build) {
        26100   { return (Get-OsProfile -Os 'Win11' -Version '24H2') }
        26200   { return (Get-OsProfile -Os 'Win11' -Version '25H2') }
        26300   { return (Get-OsProfile -Os 'Win11' -Version '26H2') }
        default { throw "Unsupported Windows client build $build (supported: Windows 11 24H2 / 25H2 / 26H2)." }
    }
}

#endregion

#region ---- Microsoft Update Catalog --------------------------------------------------------------

function Search-Catalog {
    <# .SYNOPSIS  Returns the result rows (Id, Title, Products, Date, KB) of a catalog search. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Query)
    $html = (Invoke-WebRequest -Uri "$CatalogBase/Search.aspx?q=$([uri]::EscapeDataString($Query))" -UseBasicParsing -TimeoutSec 60).Content
    $us   = [Globalization.CultureInfo]::GetCultureInfo('en-US')
    foreach ($row in [regex]::Matches($html, '<tr id="([0-9a-f\-]{36})_R\d+"[\s\S]*?</tr>')) {
        $text  = $row.Value
        $title = [regex]::Match($text, '_link[''"][^>]*>\s*([^<]+?)\s*</a>').Groups[1].Value
        $prod  = [regex]::Match($text, '_C2_R\d+">\s*([^<]*?)\s*</td>').Groups[1].Value
        $date  = [regex]::Match($text, '_C4_R\d+">\s*([^<]*?)\s*</td>').Groups[1].Value
        $parsedDate = [datetime]::MinValue
        if (-not [datetime]::TryParse($date, $us, [Globalization.DateTimeStyles]::None, [ref]$parsedDate)) { continue }
        [pscustomobject]@{
            Id = $row.Groups[1].Value; Title = [Net.WebUtility]::HtmlDecode($title); Products = $prod
            Date = $parsedDate; KB = [regex]::Match($title, 'KB\d+').Value
        }
    }
}

function Get-CatalogDownloadUrl {
    <# .SYNOPSIS  Returns the file URL(s) of a catalog update (target + any checkpoint updates). #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][ValidatePattern('^[0-9a-f\-]{36}$')][string]$UpdateId)
    $json = '[{"size":0,"languages":"","uidInfo":"' + $UpdateId + '","updateID":"' + $UpdateId + '"}]'
    $html = (Invoke-WebRequest -Uri "$CatalogBase/DownloadDialog.aspx" -Method Post -UseBasicParsing -TimeoutSec 60 `
             -ContentType 'application/x-www-form-urlencoded' -Body ('updateIDs=' + [uri]::EscapeDataString($json))).Content
    foreach ($m in [regex]::Matches($html, "\.url\s*=\s*'([^']+)'")) {
        $url = $m.Groups[1].Value
        Assert-TrustedUrl -Url $url
        $url
    }
}

function Find-LatestPackages {
    <# .SYNOPSIS  Searches the last four months and returns the newest package for each rule of the profile. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$OsProfile)
    $rows = New-Object System.Collections.ArrayList
    $seen = @{}
    for ($monthsBack = 0; $monthsBack -lt 4; $monthsBack++) {
        $query = $OsProfile.Query -f (Get-Date).AddMonths(-$monthsBack).ToString('yyyy-MM')
        foreach ($r in @(Search-Catalog -Query $query)) {
            if (-not $seen.ContainsKey($r.Id)) { $seen[$r.Id] = $true; [void]$rows.Add($r) }
        }
    }
    $found = [ordered]@{}
    foreach ($key in $OsProfile.Rules.Keys) {
        $hit = $rows | Where-Object $OsProfile.Rules[$key] | Sort-Object Date -Descending | Select-Object -First 1
        if (-not $hit) { throw "Catalog lookup found no $key package." }
        $urls = @(Get-CatalogDownloadUrl -UpdateId $hit.Id)
        if ($urls.Count -lt 1) { throw "The catalog returned no download for $($hit.KB)." }
        $found[$key] = @{ KB = $hit.KB; Title = $hit.Title; Urls = $urls }
    }
    $found
}

function Get-KbArticleUBR {
    <#
    .SYNOPSIS  Reads the resulting build of an update from its KB article title, e.g.
               "October 26, 2026-KB5134140 (OS Build 20348.5773) Out-of-band" -> 5773. $null if unknown.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$KB, [Parameter(Mandatory)][int]$Build)
    try {
        $number = $KB -replace '^KB', ''
        $html  = (Invoke-WebRequest -Uri ($KbArticleUrl -f $number) -UseBasicParsing -TimeoutSec 30).Content
        $title = [regex]::Match($html, '<title>([^<]+)</title>', 'IgnoreCase').Groups[1].Value
        if ($title -match [regex]::Escape($KB) -and $title -match "\b$Build\.(\d+)\b") { return [int]$Matches[1] }
    } catch { Write-Note "  (couldn't read the $KB article: $($_.Exception.Message))" }
    $null
}

function Get-TargetUBR {
    <# .SYNOPSIS  The build revision (UBR) images will have after the cumulative update; $null if unknown. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$OsProfile, [Parameter(Mandatory)]$Packages)
    $lcu = $Packages['LCU']
    if ($OsProfile.KnownUBR.ContainsKey($lcu.KB)) { return [int]$OsProfile.KnownUBR[$lcu.KB] }
    $m = [regex]::Match($lcu.Title, "\($($OsProfile.Build)\.(\d+)\)\s*$")
    if ($m.Success) { return [int]$m.Groups[1].Value }
    Get-KbArticleUBR -KB $lcu.KB -Build $OsProfile.Build
}

#endregion

#region ---- Download and verification -------------------------------------------------------------

function Assert-TrustedUrl {
    <# .SYNOPSIS  Throws unless the URL is HTTPS on a Microsoft download host. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Url)
    $uri = $null
    if (-not [uri]::TryCreate($Url, 'Absolute', [ref]$uri) -or $uri.Scheme -ne 'https') { throw "Refusing non-HTTPS download URL: $Url" }
    $hostName = $uri.Host.ToLowerInvariant()
    foreach ($suffix in $TrustedHostSuffixes) { if ($hostName.EndsWith($suffix)) { return } }
    throw "Refusing download from untrusted host '$hostName': $Url"
}

function Test-MicrosoftSignature {
    <#
    .SYNOPSIS
        Checks a file's Authenticode signature. Returns $true if it is valid and Microsoft-signed.
    .PARAMETER Required
        Throw unless the signature is valid and Microsoft's (used for scripts this tool executes).
        Without it, a missing/unverifiable signature returns $false (the caller already verified
        the catalog SHA-1), but a broken or non-Microsoft signature still throws.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [switch]$Required)
    $sig    = Get-AuthenticodeSignature -LiteralPath $Path
    $signer = if ($sig.SignerCertificate) { $sig.SignerCertificate.Subject } else { '(none)' }
    $isMicrosoft = $signer -match 'O=Microsoft Corporation'
    if ($sig.Status -eq 'Valid' -and $isMicrosoft) { return $true }
    $name = Split-Path $Path -Leaf
    if ($Required) { throw "$name must have a valid Microsoft signature (status: $($sig.Status), signer: $signer)." }
    if ($sig.Status -eq 'HashMismatch' -or ($sig.SignerCertificate -and -not $isMicrosoft)) {
        throw "$name has a bad or non-Microsoft signature (status: $($sig.Status), signer: $signer)."
    }
    $false
}

function Save-UpdatePackage {
    <#
    .SYNOPSIS
        Downloads every file of a package (target + checkpoint updates) into packages\<KB>\,
        verifies each one, and returns the path of the target file.
    .NOTES
        Only that package's files are kept in its folder, because DISM discovers checkpoint
        updates from the folder of the target package. Files already downloaded are re-verified.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory)][hashtable]$Package)
    if ($Package.KB -notmatch '^KB\d+$') { throw "Invalid KB number '$($Package.KB)'." }
    $dir = Join-Path $Paths.Packages $Package.KB
    New-Item -ItemType Directory -Path $dir -Force | Out-Null
    $names = @(); $target = $null
    foreach ($url in @($Package.Urls)) {
        Assert-TrustedUrl -Url $url
        $name = [IO.Path]::GetFileName(([uri]$url).AbsolutePath)
        if ($name -notmatch '^[\w.\-]+\.(msu|cab)$') { throw "Unexpected package file name: $name" }
        $names += $name
        $dest = Join-Path $dir $name
        if (-not (Test-Path -LiteralPath $dest)) {
            Write-Note "Downloading $name"
            $partial = "$dest.partial"
            try   { Start-BitsTransfer -Source $url -Destination $partial -ErrorAction Stop }
            catch { Invoke-WebRequest -Uri $url -OutFile $partial -UseBasicParsing }
            Move-Item -LiteralPath $partial -Destination $dest -Force
        }
        # 1. integrity: catalog file names end in the file's SHA-1 (the only hash the catalog publishes).
        #    SHA-1 alone is not collision-resistant, which is why the Authenticode check below follows.
        $sha1 = [regex]::Match($name, '_([0-9a-f]{40})\.(msu|cab)$').Groups[1].Value
        if (-not $sha1) { throw "Can't verify $name - its name carries no SHA-1." }
        $actual = (Get-FileHash -LiteralPath $dest -Algorithm SHA1).Hash.ToLowerInvariant()
        if ($actual -ne $sha1) { Remove-Item -LiteralPath $dest -Force; throw "SHA-1 mismatch for $name (got $actual) - deleted, run again to re-download." }
        # 2. authenticity: Microsoft Authenticode signature
        if (-not (Test-MicrosoftSignature -Path $dest)) { Write-Warning "$name passed the SHA-1 check but Windows couldn't confirm its signature." }
        if ($name -match [regex]::Escape($Package.KB.ToLowerInvariant())) { $target = $dest }
    }
    Get-ChildItem -LiteralPath $dir -File | Where-Object { $names -notcontains $_.Name } | Remove-Item -Force
    if (-not $target) {
        if ($names.Count -eq 1) { $target = Join-Path $dir $names[0] } else { throw "Couldn't identify the $($Package.KB) file among its downloads." }
    }
    if ($names.Count -gt 1) { Write-Note "  $($Package.KB): $($names.Count - 1) checkpoint update(s) alongside - DISM installs what each image needs" }
    $target
}

function Get-DefenderKit {
    <# .SYNOPSIS  Downloads and verifies the Defender update kit; returns @{ Script; Package } or $null. #>
    [CmdletBinding()]
    param()
    try {
        $zip = Join-Path $Paths.Packages 'defender-update-kit-x64.zip'
        Write-Note 'Downloading Microsoft Defender update kit for OS images'
        Invoke-WebRequest -Uri $DefenderKitUrl -OutFile $zip -UseBasicParsing -TimeoutSec 600
        $kitDir = Join-Path $Paths.Temp 'defender-kit'
        Expand-Archive -LiteralPath $zip -DestinationPath $kitDir -Force
        $kitScript  = Get-ChildItem -LiteralPath $kitDir -Recurse -Filter 'DefenderUpdateWinImage.ps1' | Select-Object -First 1
        $kitPackage = Get-ChildItem -LiteralPath $kitDir -Recurse -Filter 'defender-dism-x64.cab'      | Select-Object -First 1
        if (-not $kitScript -or -not $kitPackage) { throw 'The kit did not contain DefenderUpdateWinImage.ps1 and defender-dism-x64.cab.' }
        [void](Test-MicrosoftSignature -Path $kitScript.FullName -Required)
        if (-not (Test-MicrosoftSignature -Path $kitPackage.FullName)) { Write-Warning 'Windows could not confirm the signature of defender-dism-x64.cab.' }
        return @{ Script = $kitScript.FullName; Package = $kitPackage.FullName }
    } catch {
        Write-Warning "Skipping the Defender update: $($_.Exception.Message)"
        return $null
    }
}

function Get-Make2023Script {
    <#
    .SYNOPSIS
        Returns a verified copy of Microsoft's Make2023BootableMedia.ps1 inside the protected work
        folder: the latest from Microsoft, else -Make2023ScriptPath / the copy next to this script.
        Every candidate must carry a valid Microsoft signature.
    #>
    [CmdletBinding()]
    param()
    $dest = Join-Path $Paths.Packages 'Make2023BootableMedia.ps1'
    $candidates = @()
    if ($Make2023ScriptPath) { $candidates += (Resolve-Path -LiteralPath $Make2023ScriptPath).ProviderPath }
    else {
        try {
            Write-Note 'Downloading the latest Make2023BootableMedia.ps1 from Microsoft (KB5053484)'
            $download = Join-Path $Paths.Temp 'Make2023BootableMedia.download'
            Invoke-WebRequest -Uri $Make2023Url -OutFile $download -UseBasicParsing -TimeoutSec 120
            $bytes = [IO.File]::ReadAllBytes($download)
            if ($bytes.Length -gt 1 -and $bytes[0] -eq 0x50 -and $bytes[1] -eq 0x4B) {   # a zip archive
                $unzipped = Join-Path $Paths.Temp 'make2023'
                Expand-Archive -LiteralPath $download -DestinationPath $unzipped -Force
                $found = Get-ChildItem -LiteralPath $unzipped -Recurse -Filter 'Make2023BootableMedia.ps1' | Select-Object -First 1
                if ($found) { $candidates += $found.FullName }
            } else {
                $renamed = Join-Path $Paths.Temp 'Make2023BootableMedia.ps1'
                Move-Item -LiteralPath $download -Destination $renamed -Force
                $candidates += $renamed
            }
        } catch { Write-Warning "Couldn't download Make2023BootableMedia.ps1: $($_.Exception.Message)" }
        $candidates += (Join-Path $PSScriptRoot 'Make2023BootableMedia.ps1')
    }
    foreach ($candidate in $candidates) {
        if (-not (Test-Path -LiteralPath $candidate)) { continue }
        try {
            # Copy first, then verify the copy that will actually run (it lives in the admin-only folder).
            if ($candidate -ne $dest) { Copy-Item -LiteralPath $candidate -Destination $dest -Force }
            [void](Test-MicrosoftSignature -Path $dest -Required)
            $version = (Select-String -LiteralPath $dest -Pattern 'Version\s*:\s*([\d.]+)' | Select-Object -First 1).Matches.Groups[1].Value
            Write-Note "  Make2023BootableMedia.ps1 version $version, Microsoft-signed (from $candidate)"
            return $dest
        } catch { Write-Warning "Not using $candidate`: $($_.Exception.Message)" }
    }
    throw 'No Microsoft-signed copy of Make2023BootableMedia.ps1 is available - the PCA2023 ISO cannot be built.'
}

#endregion

#region ---- Native tools and DISM ------------------------------------------------------------------

function Invoke-NativeTool {
    <#
    .SYNOPSIS
        Runs a console tool and returns its exit code. Output goes to logs\<LogName>.out/.err.log
        instead of the console, so progress noise (oscdimg writes to stderr) never mixes into
        error reporting, and stderr can't become a terminating PowerShell error.
    #>
    [CmdletBinding()]
    [OutputType([int])]
    param(
        [Parameter(Mandatory)][string]$FilePath,
        [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$ArgumentList,
        [Parameter(Mandatory)][ValidatePattern('^[\w\-]+$')][string]$LogName
    )
    $out = Join-Path $Paths.Logs "$LogName.out.log"
    $err = Join-Path $Paths.Logs "$LogName.err.log"
    $p = Start-Process -FilePath $FilePath -ArgumentList (Join-ProcessArgument $ArgumentList) -NoNewWindow -Wait -PassThru `
                       -RedirectStandardOutput $out -RedirectStandardError $err
    $p.ExitCode
}

function Mount-IsoReadOnly {
    <# .SYNOPSIS  Mounts an ISO read-only and returns its volume (waits for the drive letter). #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $image = Mount-DiskImage -ImagePath $Path -Access ReadOnly -PassThru
    for ($attempt = 0; $attempt -lt 20; $attempt++) {
        $volume = $image | Get-Volume -ErrorAction SilentlyContinue
        if ($volume -and $volume.DriveLetter) { return $volume }
        Start-Sleep -Milliseconds 500
    }
    Dismount-DiskImage -ImagePath $Path | Out-Null
    throw "Mounted $Path but Windows gave it no drive letter."
}

function Get-HostBuild { [Environment]::OSVersion.Version.Build }   # this PC's Windows build (DISM must be as new as the image)

function Get-ImageUBR([string]$ImagePath, [int]$Index) { [int](Get-WindowsImage -ImagePath $ImagePath -Index $Index).SPBuild }

function Add-ImagePackage {
    <#
    .SYNOPSIS  Adds a package to a mounted image.
    .PARAMETER IgnoreCombinedUpdateError
        Ignore 0x8007007e, a documented, harmless failure of combined SSU+LCU packages in WinPE/WinRE.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$MountPath,
        [Parameter(Mandatory)][string]$PackagePath,
        [Parameter(Mandatory)][string]$Label,
        [switch]$IgnoreCombinedUpdateError
    )
    Write-Note "  + $(Split-Path $PackagePath -Leaf) -> $Label"
    $level = if ($DetailedDismLog) { 'WarningsInfo' } else { 'Warnings' }
    try {
        Add-WindowsPackage -Path $MountPath -PackagePath $PackagePath -LogPath $Paths.DismLog -LogLevel $level | Out-Null
    } catch {
        if ($IgnoreCombinedUpdateError -and "$($_.Exception)" -like '*0x8007007e*') {
            Write-Warning "0x8007007e on $Label - known combined cumulative update issue in WinPE/WinRE; ignored per Microsoft guidance."
        } else { throw }
    }
}

function Invoke-ComponentCleanup {
    <# .SYNOPSIS  DISM /Cleanup-Image /StartComponentCleanup on a mounted image. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$MountPath, [Parameter(Mandatory)][string]$Label, [switch]$ResetBase, [switch]$Defer)
    Write-Note "  cleanup -> $Label"
    $dismArgs = @("/Image:$MountPath", '/Cleanup-Image', '/StartComponentCleanup')
    if ($ResetBase) { $dismArgs += '/ResetBase' }
    if ($Defer)     { $dismArgs += '/Defer' }
    $dismArgs += "/LogPath:$($Paths.CleanupLog)"
    $code = Invoke-NativeTool -FilePath $Paths.Dism -ArgumentList $dismArgs -LogName 'dism-cleanup-console'
    if ($code -eq -2146498554) { Write-Warning "Cleanup deferred on $Label (pending operations need a first boot)." }   # 0x800F0806 CBS_E_PENDING
    elseif ($code -ne 0) { throw "Component cleanup failed on $Label (exit $code) - see $($Paths.CleanupLog)." }
}

function Clear-StaleMount {
    <# .SYNOPSIS  Discards any image still mounted under the work folder (e.g. after a crash or Cancel). #>
    [CmdletBinding()]
    param()
    Get-WindowsImage -Mounted -ErrorAction SilentlyContinue | Where-Object { $_.Path -like "$WorkDir\*" } | ForEach-Object {
        Write-Warning "Discarding image left mounted at $($_.Path)"
        Dismount-WindowsImage -Path $_.Path -Discard -ErrorAction SilentlyContinue | Out-Null
    }
    [void](Invoke-NativeTool -FilePath $Paths.Dism -ArgumentList @('/Cleanup-Mountpoints') -LogName 'dism-cleanup-mountpoints')
}

#endregion

#region ---- Signature check of boot files ------------------------------------------------------------

function Get-PeSignerIssuer {
    <#
    .SYNOPSIS
        Returns the issuer CN of every embedded Authenticode signature of a PE/EFI file
        (e.g. "Windows UEFI CA 2023", "Microsoft Windows Production PCA 2011").
    .NOTES
        Reads the PE certificate table directly. Get-AuthenticodeSignature isn't used here
        because it can report a Windows catalog signature instead of the file's own one.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory)][string]$Path)
    Add-Type -AssemblyName System.Security
    $bytes = [IO.File]::ReadAllBytes($Path)
    if ($bytes.Length -lt 0x40 -or $bytes[0] -ne 0x4D -or $bytes[1] -ne 0x5A) { throw 'not a PE file' }        # "MZ"
    $pe = [BitConverter]::ToInt32($bytes, 0x3C)
    if ($pe -lt 0 -or $pe + 24 + 2 -gt $bytes.Length -or [BitConverter]::ToUInt32($bytes, $pe) -ne 0x00004550) { throw 'not a PE file' }   # "PE\0\0"
    $optional = $pe + 24
    $magic = [BitConverter]::ToUInt16($bytes, $optional)
    $dataDirectories = switch ($magic) { 0x10b { $optional + 96 } 0x20b { $optional + 112 } default { throw 'unknown PE optional header' } }
    $securityEntry = $dataDirectories + 4 * 8                                    # IMAGE_DIRECTORY_ENTRY_SECURITY
    if ($securityEntry + 8 -gt $bytes.Length) { throw 'truncated PE header' }
    $tableOffset = [BitConverter]::ToInt32($bytes, $securityEntry)
    $tableSize   = [BitConverter]::ToInt32($bytes, $securityEntry + 4)
    if ($tableOffset -le 0 -or $tableSize -le 8) { return @() }
    if ([long]$tableOffset + $tableSize -gt $bytes.Length) { throw 'certificate table runs past the end of the file' }

    $issuers = New-Object System.Collections.Generic.List[string]
    $position = $tableOffset
    while ($position + 8 -le $tableOffset + $tableSize) {                         # WIN_CERTIFICATE entries
        $length = [BitConverter]::ToInt32($bytes, $position)
        if ($length -le 8 -or [long]$position + $length -gt $bytes.Length) { break }
        $pkcs7 = New-Object byte[] ($length - 8)
        [Array]::Copy($bytes, $position + 8, $pkcs7, 0, $length - 8)
        $pending = New-Object System.Collections.Queue
        $pending.Enqueue($pkcs7)
        while ($pending.Count -gt 0) {
            $cms = New-Object System.Security.Cryptography.Pkcs.SignedCms
            $cms.Decode([byte[]]$pending.Dequeue())
            foreach ($signer in $cms.SignerInfos) {
                if ($signer.Certificate) {      # issuer's common name, e.g. "Windows UEFI CA 2023"
                    $issuers.Add($signer.Certificate.GetNameInfo([Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $true))
                }
                foreach ($attribute in $signer.UnsignedAttributes) {             # nested (dual) signatures
                    if ($attribute.Oid.Value -eq '1.3.6.1.4.1.311.2.4.1') { foreach ($v in $attribute.Values) { $pending.Enqueue($v.RawData) } }
                }
            }
        }
        $position += ($length + 7) -band -8                                       # entries are 8-byte aligned
    }
    $issuers.ToArray()
}

function Get-BootManagerIssuer([string]$Path) {
    try { $list = @(Get-PeSignerIssuer -Path $Path); if ($list.Count) { $list -join ' + ' } else { '(unsigned)' } }
    catch { "(unreadable: $($_.Exception.Message))" }
}

#endregion

#region ---- Media servicing steps ----------------------------------------------------------------

function Copy-SourceMedia {
    <# .SYNOPSIS  Copies the ISO's files into the work folder; returns the ISO volume label. #>
    [CmdletBinding()]
    param()
    Write-Step 'Copying original media'
    $volume = Mount-IsoReadOnly -Path $SourceIso
    try {
        Copy-Item -Path "$($volume.DriveLetter):\*" -Destination $Paths.Media -Recurse -Force
        $label = $volume.FileSystemLabel
    } finally { Dismount-DiskImage -ImagePath $SourceIso | Out-Null }
    Get-ChildItem -LiteralPath $Paths.Media -Recurse -File | Where-Object IsReadOnly | ForEach-Object { $_.IsReadOnly = $false }
    # oscdimg labels: max 32 characters, letters/digits/_-. only
    $label = ($label -replace '[^\w\-\.]', '_')
    if (-not $label) { $label = 'WIN_UPDATED' }
    if ($label.Length -gt 32) { $label = $label.Substring(0, 32) }
    $label
}

function Select-InstallEdition {
    <#
    .SYNOPSIS
        Makes sure sources\install.wim exists (converting install.esd if needed) and returns the
        editions to keep: objects with Index (in install.wim), SourceIndex (on the ISO) and Name.
    .PARAMETER Keep
        Index numbers from the source ISO to keep. Empty = keep all.
    #>
    [CmdletBinding()]
    param([int[]]$Keep)
    $esd = Join-Path $Paths.Media 'sources\install.esd'
    $all = if (Test-Path -LiteralPath $Paths.InstallWim) { @(Get-WindowsImage -ImagePath $Paths.InstallWim) }
           elseif (Test-Path -LiteralPath $esd)          { @(Get-WindowsImage -ImagePath $esd) }
           else { throw 'No sources\install.wim or install.esd on this media (split .swm media is not supported).' }
    if (-not $Keep -or $Keep.Count -eq 0) { $Keep = @($all | ForEach-Object { [int]$_.ImageIndex }) }
    $unknown = @($Keep | Where-Object { $_ -notin @($all | ForEach-Object { [int]$_.ImageIndex }) })
    if ($unknown.Count) { throw "Edition index $($unknown -join ', ') doesn't exist on this ISO (it has 1-$($all.Count))." }
    $kept = @($all | Where-Object { [int]$_.ImageIndex -in $Keep })
    foreach ($e in @($all | Where-Object { [int]$_.ImageIndex -notin $Keep })) { Write-Note "  removing edition $($e.ImageIndex): $($e.ImageName)" }

    if (-not (Test-Path -LiteralPath $Paths.InstallWim)) {
        Write-Step 'install.esd found - converting the kept editions to install.wim (DISM can only service WIM)'
        $editions = @(); $newIndex = 0
        foreach ($e in $kept) {
            Write-Note "  export index $($e.ImageIndex): $($e.ImageName)"
            Export-WindowsImage -SourceImagePath $esd -SourceIndex $e.ImageIndex -DestinationImagePath $Paths.InstallWim -CompressionType max | Out-Null
            $newIndex++
            $editions += [pscustomobject]@{ Index = $newIndex; SourceIndex = [int]$e.ImageIndex; Name = $e.ImageName }
        }
        Remove-Item -LiteralPath $esd -Force
        return $editions
    }
    @($kept | ForEach-Object { [pscustomobject]@{ Index = [int]$_.ImageIndex; SourceIndex = [int]$_.ImageIndex; Name = $_.ImageName } })
}

function Update-RecoveryImage {
    <# .SYNOPSIS  Services a copy of winre.wim (Microsoft steps 1-8) and returns the serviced file. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$SourceFile, [Parameter(Mandatory)][string]$Tag, [Parameter(Mandatory)][hashtable]$Files)
    Write-Step "  WinRE ($Tag)"
    $work   = Join-Path $Paths.Temp "winre-$Tag.wim"
    $result = Join-Path $Paths.Temp "winre-$Tag-serviced.wim"
    Copy-Item -LiteralPath $SourceFile -Destination $work -Force
    (Get-Item -LiteralPath $work -Force).Attributes = 'Normal'
    $needBaseline = $Files.Baseline -and ((Get-ImageUBR $work 1) -lt $Files.BaselineMinUBR)
    Mount-WindowsImage -ImagePath $work -Index 1 -Path $Paths.MountRE | Out-Null
    try {
        if ($needBaseline) { Add-ImagePackage $Paths.MountRE $Files.Baseline 'WinRE (baseline)' -IgnoreCombinedUpdateError }
        Add-ImagePackage $Paths.MountRE $Files.LCU    'WinRE (servicing stack via LCU)' -IgnoreCombinedUpdateError   # step 1
        Add-ImagePackage $Paths.MountRE $Files.SafeOS 'WinRE (Safe OS Dynamic Update)'                                # step 6
        Invoke-ComponentCleanup -MountPath $Paths.MountRE -Label 'WinRE' -ResetBase -Defer                         # step 7
        Dismount-WindowsImage -Path $Paths.MountRE -Save | Out-Null
    } catch { Dismount-WindowsImage -Path $Paths.MountRE -Discard -ErrorAction SilentlyContinue | Out-Null; throw }
    Export-WindowsImage -SourceImagePath $work -SourceIndex 1 -DestinationImagePath $result | Out-Null              # step 8
    Write-Note "  WinRE now $((Get-WindowsImage -ImagePath $result -Index 1).Version)"
    $result
}

function Update-InstallEdition {
    <# .SYNOPSIS  Services one edition of install.wim and its WinRE (Microsoft steps 1-15). #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Edition, [Parameter(Mandatory)][hashtable]$Files, [Parameter(Mandatory)][hashtable]$RecoveryCache)
    $i = $Edition.Index
    $needBaseline = $Files.Baseline -and ((Get-ImageUBR $Paths.InstallWim $i) -lt $Files.BaselineMinUBR)
    Mount-WindowsImage -ImagePath $Paths.InstallWim -Index $i -Path $Paths.MountOS | Out-Null
    try {
        # WinRE: identical copies across editions are serviced once and reused (smaller install.wim)
        $winre = Join-Path $Paths.MountOS 'Windows\System32\Recovery\winre.wim'
        if (Test-Path -LiteralPath $winre) {
            $hash = (Get-FileHash -LiteralPath $winre -Algorithm SHA256).Hash
            if (-not $RecoveryCache.ContainsKey($hash)) { $RecoveryCache[$hash] = Update-RecoveryImage -SourceFile $winre -Tag "$i" -Files $Files }
            else { Write-Note '  WinRE identical to an already-serviced copy - reusing it' }
            Copy-Item -LiteralPath $RecoveryCache[$hash] -Destination $winre -Force
        } else { Write-Warning "Edition $i has no winre.wim - skipping WinRE." }

        if ($needBaseline) { Add-ImagePackage $Paths.MountOS $Files.Baseline "edition $i (baseline)" }
        Add-ImagePackage $Paths.MountOS $Files.LCU "edition $i (cumulative update)"                         # steps 9 + 13
        Invoke-ComponentCleanup -MountPath $Paths.MountOS -Label "edition $i" -ResetBase:$ResetBase            # step 14
        if ($EnableNetFx3) {
            Write-Note "  + .NET Framework 3.5 -> edition $i"
            Enable-WindowsOptionalFeature -Path $Paths.MountOS -FeatureName NetFx3 -All -LimitAccess `
                -Source (Join-Path $Paths.Media 'sources\sxs') -LogPath $Paths.DismLog | Out-Null
        }
        Add-ImagePackage $Paths.MountOS $Files.DotNet "edition $i (.NET cumulative update)"                 # step 15
        Dismount-WindowsImage -Path $Paths.MountOS -Save | Out-Null
    } catch { Dismount-WindowsImage -Path $Paths.MountOS -Discard -ErrorAction SilentlyContinue | Out-Null; throw }
}

function Add-DefenderUpdate {
    <# .SYNOPSIS  Applies the Defender platform/definitions update to each edition (non-fatal). #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Editions, [Parameter(Mandatory)][hashtable]$Kit)
    foreach ($e in $Editions) {
        Write-Step "Defender update -> edition $($e.Index): $($e.Name)"
        $dir = Join-Path $Paths.Temp "defender-$($e.Index)"
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        try { & $Kit.Script -WorkingDirectory $dir -Action AddUpdate -ImagePath $Paths.InstallWim -ImageIndex $e.Index -Package $Kit.Package }
        catch { Write-Warning "Defender update failed on edition $($e.Index): $($_.Exception.Message)"; Clear-StaleMount }
    }
}

function Export-KeptEdition {
    <# .SYNOPSIS  Exports the kept editions into a fresh install.wim (step 16); removed editions are left out. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Editions)
    Write-Step 'Writing a clean install.wim with the kept editions'
    $new = Join-Path $Paths.Temp 'install.wim'
    if (Test-Path -LiteralPath $new) { Remove-Item -LiteralPath $new -Force }
    foreach ($e in $Editions) {
        Write-Note "  export: $($e.Name)"
        Export-WindowsImage -SourceImagePath $Paths.InstallWim -SourceIndex $e.Index -DestinationImagePath $new -CompressionType max | Out-Null
    }
    Move-Item -LiteralPath $new -Destination $Paths.InstallWim -Force
}

function Update-BootImage {
    <# .SYNOPSIS  Services every boot.wim image (steps 17-25) and saves the setup/boot files of the last one. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Files)
    $images = @(Get-WindowsImage -ImagePath $Paths.BootWim)
    $newBoot = Join-Path $Paths.Temp 'boot.wim'
    if (Test-Path -LiteralPath $newBoot) { Remove-Item -LiteralPath $newBoot -Force }
    foreach ($img in $images) {
        $i = [int]$img.ImageIndex
        Write-Step "boot.wim index ${i}: $($img.ImageName)"
        $needBaseline = $Files.Baseline -and ((Get-ImageUBR $Paths.BootWim $i) -lt $Files.BaselineMinUBR)
        Mount-WindowsImage -ImagePath $Paths.BootWim -Index $i -Path $Paths.MountPE | Out-Null
        try {
            if ($needBaseline) { Add-ImagePackage $Paths.MountPE $Files.Baseline "boot.wim $i (baseline)" -IgnoreCombinedUpdateError }
            Add-ImagePackage $Paths.MountPE $Files.LCU "boot.wim $i (cumulative update)" -IgnoreCombinedUpdateError   # steps 17 + 23
            Invoke-ComponentCleanup -MountPath $Paths.MountPE -Label "boot.wim $i" -ResetBase -Defer                   # step 24
            if ($i -eq [int]$images[-1].ImageIndex) {
                # Windows Setup image: its setup binaries and boot manager must match the media (steps 27-28)
                Copy-Item -LiteralPath (Join-Path $Paths.MountPE 'sources\setup.exe') -Destination $Paths.Temp -Force
                if ([version](Get-WindowsImage -ImagePath $Paths.BootWim -Index $i).Version -ge [version]'10.0.26100') {
                    Copy-Item -LiteralPath (Join-Path $Paths.MountPE 'sources\setuphost.exe') -Destination $Paths.Temp -Force
                }
                foreach ($f in 'bootmgfw.efi', 'bootmgr.efi') {
                    Copy-Item -LiteralPath (Join-Path $Paths.MountPE "Windows\Boot\EFI\$f") -Destination $Paths.Temp -Force
                }
                $stl = Join-Path $Paths.MountPE 'Windows\Boot\EFI\boot.stl'
                if (Test-Path -LiteralPath $stl) { Copy-Item -LiteralPath $stl -Destination $Paths.Temp -Force }
                else { Write-Warning 'boot.stl not found in the serviced WinPE - media may not boot with Secure Boot (error 0xc0430001).' }
            }
            Dismount-WindowsImage -Path $Paths.MountPE -Save | Out-Null
        } catch { Dismount-WindowsImage -Path $Paths.MountPE -Discard -ErrorAction SilentlyContinue | Out-Null; throw }
        Export-WindowsImage -SourceImagePath $Paths.BootWim -SourceIndex $i -DestinationImagePath $newBoot | Out-Null   # step 25
    }
    Move-Item -LiteralPath $newBoot -Destination $Paths.BootWim -Force
}

function Update-SetupFile {
    <# .SYNOPSIS  Setup Dynamic Update + setup/boot files from the serviced WinPE onto the media (steps 26-28). #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Files)
    Write-Step 'Updating setup files on the media'
    $code = Invoke-NativeTool -FilePath (Join-Path $env:SystemRoot 'System32\expand.exe') `
            -ArgumentList @($Files.SetupDU, '-F:*', (Join-Path $Paths.Media 'sources')) -LogName 'expand-setup-du'
    if ($code -ne 0) { throw "Expanding the Setup Dynamic Update failed (exit $code)." }
    Copy-Item -LiteralPath (Join-Path $Paths.Temp 'setup.exe') -Destination (Join-Path $Paths.Media 'sources\setup.exe') -Force
    $setupHost = Join-Path $Paths.Temp 'setuphost.exe'
    if (Test-Path -LiteralPath $setupHost) { Copy-Item -LiteralPath $setupHost -Destination (Join-Path $Paths.Media 'sources\setuphost.exe') -Force }
    Get-ChildItem -LiteralPath $Paths.Media -Recurse -Force -Filter 'b*.efi' | ForEach-Object {
        if ($_.Name -in 'bootmgfw.efi', 'bootx64.efi') { Copy-Item -LiteralPath (Join-Path $Paths.Temp 'bootmgfw.efi') -Destination $_.FullName -Force }
        elseif ($_.Name -eq 'bootmgr.efi')            { Copy-Item -LiteralPath (Join-Path $Paths.Temp 'bootmgr.efi')  -Destination $_.FullName -Force }
    }
    $stl = Join-Path $Paths.Temp 'boot.stl'
    if (Test-Path -LiteralPath $stl) { Copy-Item -LiteralPath $stl -Destination (Join-Path $Paths.Media 'efi\microsoft\boot\boot.stl') -Force }
}

function New-StandardIso {
    <# .SYNOPSIS  Builds a BIOS + UEFI bootable ISO from the media folder with oscdimg. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Label, [Parameter(Mandatory)][string]$Oscdimg)
    Write-Step 'Building the standard ISO (PCA 2011 boot manager)'
    $etfs = Join-Path $Paths.Media 'boot\etfsboot.com'
    $efis = Join-Path $Paths.Media 'efi\microsoft\boot\efisys.bin'
    $code = Invoke-NativeTool -FilePath $Oscdimg -LogName 'oscdimg' -ArgumentList @(
        '-m', '-o', '-u2', '-udfver102', "-l$Label", "-bootdata:2#p0,e,b$etfs#pEF,e,b$efis", $Paths.Media, $Path)
    if ($code -ne 0) { throw "oscdimg failed (exit $code) - see $(Join-Path $Paths.Logs 'oscdimg.err.log')." }
}

function New-Pca2023Iso {
    <# .SYNOPSIS  Builds the Windows UEFI CA 2023 ISO with Microsoft's Make2023BootableMedia.ps1. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$ScriptPath, [Parameter(Mandatory)][string]$Oscdimg)
    Write-Step "Building the 'Windows UEFI CA 2023' ISO with Microsoft's Make2023BootableMedia.ps1"
    # Microsoft's script doesn't quote paths for oscdimg, so it works on space-free paths inside
    # the work folder; the result is moved to its final name afterwards. It must also never reach
    # one of its interactive prompts: the output doesn't exist and oscdimg is on PATH.
    $staged = Join-Path $WorkDir 'pca2023-output.iso'
    if (Test-Path -LiteralPath $staged) { Remove-Item -LiteralPath $staged -Force }
    $env:PATH = (Split-Path $Oscdimg) + ';' + $env:PATH
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    [void](Invoke-NativeTool -FilePath $ps -LogName 'make2023' -ArgumentList @(
        '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $ScriptPath,
        '-MediaPath', $Paths.Media, '-TargetType', 'ISO', '-ISOPath', $staged, '-StagingDir', $Paths.Stage23))
    Get-Content -LiteralPath (Join-Path $Paths.Logs 'make2023.out.log') -ErrorAction SilentlyContinue |
        Where-Object { $_.Trim() -and $_ -notmatch '% complete' } | ForEach-Object { Write-Note "    $($_.Trim())" }
    if (-not (Test-Path -LiteralPath $staged) -or (Get-Item -LiteralPath $staged).Length -lt 1GB) {
        throw "Make2023BootableMedia.ps1 did not produce an ISO - see $(Join-Path $Paths.Logs 'make2023.out.log')."
    }
    Move-Item -LiteralPath $staged -Destination $Path
}

function Get-IsoBootManagerIssuer {
    <# .SYNOPSIS  Mounts an ISO read-only and returns the signer issuer of \efi\boot\bootx64.efi. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $volume = Mount-IsoReadOnly -Path $Path
    try { Get-BootManagerIssuer -Path "$($volume.DriveLetter):\efi\boot\bootx64.efi" }
    finally { Dismount-DiskImage -ImagePath $Path | Out-Null }
}

function Write-Verification {
    <# .SYNOPSIS  Prints every image's build and checks it against the expected UBR. #>
    [CmdletBinding()]
    param($ExpectedUBR, [string]$KB)
    Write-Step 'Verification'
    $report = foreach ($wim in $Paths.InstallWim, $Paths.BootWim) {
        foreach ($img in @(Get-WindowsImage -ImagePath $wim)) {
            $detail = Get-WindowsImage -ImagePath $wim -Index $img.ImageIndex
            [pscustomobject]@{ File = Split-Path $wim -Leaf; Index = $img.ImageIndex; Name = $img.ImageName; Version = $detail.Version; UBR = [int]$detail.SPBuild }
        }
    }
    Write-Host ($report | Format-Table -AutoSize | Out-String -Width 200)
    if ($ExpectedUBR) {
        $behind = @($report | Where-Object { $_.UBR -lt $ExpectedUBR })
        if ($behind.Count) { Write-Warning "$($behind.Count) image(s) are below UBR $ExpectedUBR ($KB) - check $($Paths.DismLog)." }
        else { Write-Host "All images at UBR $ExpectedUBR or newer ($KB)." -ForegroundColor Green }
    } elseif ($KB) { Write-Host "Check the UBR column against the $KB article." }
}

#endregion

#region ---- Modes ------------------------------------------------------------------------------

function Initialize-Path {
    <# .SYNOPSIS  Fills $Paths with every location this script uses. #>
    $script:Paths = @{
        Media      = Join-Path $WorkDir 'media'
        Packages   = Join-Path $WorkDir 'packages'
        Temp       = Join-Path $WorkDir 'temp'
        Logs       = Join-Path $WorkDir 'logs'
        Gui        = Join-Path $WorkDir 'gui'
        MountOS    = Join-Path $WorkDir 'mount\os'
        MountRE    = Join-Path $WorkDir 'mount\re'
        MountPE    = Join-Path $WorkDir 'mount\pe'
        Stage23    = Join-Path $WorkDir 'pca2023'
        Dism       = Join-Path $env:SystemRoot 'System32\dism.exe'
    }
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $Paths.DismLog    = Join-Path $Paths.Logs "dism-$stamp.log"
    $Paths.CleanupLog = Join-Path $Paths.Logs "dism-cleanup-$stamp.log"
    $Paths.InstallWim = Join-Path $Paths.Media 'sources\install.wim'
    $Paths.BootWim    = Join-Path $Paths.Media 'sources\boot.wim'
}

function New-MediaPlan {
    <# .SYNOPSIS  -PlanOnly: describes the ISO and the packages it needs (nothing is serviced). #>
    [CmdletBinding()]
    param()
    Write-Step "Checking $SourceIso"
    $volume = Mount-IsoReadOnly -Path $SourceIso
    try {
        $image = "$($volume.DriveLetter):\sources\install.wim"
        if (-not (Test-Path -LiteralPath $image)) { $image = "$($volume.DriveLetter):\sources\install.esd" }
        if (-not (Test-Path -LiteralPath $image)) { throw 'No sources\install.wim or install.esd on this ISO.' }
        $osProfile = Resolve-OsProfile -ImagePath $image
        $editions  = @(Get-WindowsImage -ImagePath $image | ForEach-Object { [pscustomobject]@{ Index = [int]$_.ImageIndex; Name = $_.ImageName } })
        $first     = Get-WindowsImage -ImagePath $image -Index 1
        $current   = [int]$first.SPBuild
        $version   = "$($first.Version)"
    } finally { Dismount-DiskImage -ImagePath $SourceIso | Out-Null }
    Write-Note "  $($osProfile.Label), build $version, $($editions.Count) edition(s)"

    $source = 'Microsoft Update Catalog'
    if ($UsePinnedUpdates) { $packages = $osProfile.Pinned; $source = 'built-in list (October 2026)' }
    else {
        try { $packages = Find-LatestPackages -OsProfile $osProfile }
        catch {
            Write-Warning "Catalog lookup failed ($($_.Exception.Message)); using the built-in October 2026 list."
            $packages = $osProfile.Pinned; $source = 'built-in list (October 2026)'
        }
    }
    $target = Get-TargetUBR -OsProfile $osProfile -Packages $packages
    $list = @()
    if ($osProfile.Baseline -and $current -lt $osProfile.Baseline.MinUBR) {
        $list += [pscustomobject]@{ Key = 'Baseline'; KB = $osProfile.Baseline.KB; Title = $osProfile.Baseline.Title; Urls = @($osProfile.Baseline.Urls) }
    }
    foreach ($key in $packages.Keys) { $list += [pscustomobject]@{ Key = $key; KB = $packages[$key].KB; Title = $packages[$key].Title; Urls = @($packages[$key].Urls) } }
    $upToDate = [bool]($target -and $current -ge $target)
    if ($upToDate) { Write-Note "  Already at UBR $current (newest: $target) - no updates needed." }
    else { $list | ForEach-Object { Write-Note ("  {0,-8} {1}" -f $_.Key, $_.Title) } }

    $iso = Get-Item -LiteralPath $SourceIso
    [pscustomobject]@{
        PlanVersion = 2; Iso = $SourceIso; IsoSize = $iso.Length; IsoModified = $iso.LastWriteTimeUtc.ToString('o')
        Os = $osProfile.Os; Label = $osProfile.Label; Version = $version; CurrentUBR = $current; TargetUBR = $target
        UpToDate = $upToDate; Editions = $editions; Packages = $list; Source = $source
        CreatedUtc = (Get-Date).ToUniversalTime().ToString('o')
    }
}

function Invoke-MountCleanup {
    <# .SYNOPSIS  -CleanupOnly: discards mounted images and dismounts ISOs left by an interrupted run. #>
    [CmdletBinding()]
    param()
    Write-Step "Cleaning up after an interrupted run in $WorkDir"
    Clear-StaleMount
    $isos = @($SourceIso) + @(Get-ChildItem -LiteralPath $WorkDir -Filter '*.iso' -File -ErrorAction SilentlyContinue | ForEach-Object FullName)
    foreach ($iso in $isos) {
        $disk = Get-DiskImage -ImagePath $iso -ErrorAction SilentlyContinue
        if ($disk -and $disk.Attached) { Write-Note "  dismounting $iso"; Dismount-DiskImage -ImagePath $iso | Out-Null }
    }
    Write-Step 'Cleanup finished'
}

function Resolve-OutputPath {
    <# .SYNOPSIS  Returns @{ Standard; Pca2023 } output paths, never overwriting an existing ISO. #>
    [CmdletBinding()]
    param([bool]$Want2011, [bool]$Want2023)
    if ($OutputIso) {
        $standard = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputIso)
        $pca2023  = Join-Path (Split-Path $standard) ([IO.Path]::GetFileNameWithoutExtension($standard) + ' - PCA2023.iso')
        foreach ($o in @($(if ($Want2011) { $standard }), $(if ($Want2023) { $pca2023 })) | Where-Object { $_ }) {
            if (Test-Path -LiteralPath $o) { throw "Output ISO already exists: $o - delete or rename it first." }
        }
        return @{ Standard = $standard; Pca2023 = $pca2023 }
    }
    $folder = if ($OutputDir) { $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDir) } else { Split-Path -LiteralPath $SourceIso }
    New-Item -ItemType Directory -Path $folder -Force | Out-Null
    $base = '{0} - Updated {1:yyyy-MM}' -f [IO.Path]::GetFileNameWithoutExtension($SourceIso), (Get-Date)
    for ($n = 1; ; $n++) {
        $suffix = if ($n -gt 1) { " ($n)" } else { '' }
        $candidate = @{ Standard = Join-Path $folder "$base$suffix.iso"; Pca2023 = Join-Path $folder "$base$suffix - PCA2023.iso" }
        if (-not (Test-Path -LiteralPath $candidate.Standard) -and -not (Test-Path -LiteralPath $candidate.Pca2023)) { return $candidate }
    }
}

function Get-RunPackageList {
    <# .SYNOPSIS  The packages to apply: from the reviewed plan, the catalog, or the built-in list. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$OsProfile, $Plan)
    if ($Plan) {
        if ($Plan.Os -ne $OsProfile.Os) { throw "The plan is for $($Plan.Label) but the media is $($OsProfile.Label)." }
        Write-Note "  using the reviewed list from $($Plan.CreatedUtc) ($($Plan.Source))"
        $packages = [ordered]@{}
        foreach ($p in @($Plan.Packages)) {
            if ($p.Key -ne 'Baseline') { $packages[$p.Key] = @{ KB = [string]$p.KB; Title = [string]$p.Title; Urls = @($p.Urls) } }
        }
        foreach ($key in $OsProfile.Rules.Keys) { if (-not $packages.Contains($key)) { throw "The plan is missing the $key package." } }
        return $packages
    }
    if ($UsePinnedUpdates) { return $OsProfile.Pinned }
    try { return (Find-LatestPackages -OsProfile $OsProfile) }
    catch { Write-Warning "Catalog lookup failed ($($_.Exception.Message)); using the built-in October 2026 list."; return $OsProfile.Pinned }
}

function Invoke-MediaRefresh {
    <# .SYNOPSIS  Default mode: service the media and build the ISO(s). #>
    [CmdletBinding()]
    param($Plan)

    # ---- preparation ----
    $oscdimg = Find-Oscdimg
    if (-not $oscdimg) { throw "oscdimg.exe not found. Install the Windows ADK 'Deployment Tools' feature (winget install --id Microsoft.WindowsADK), then run again." }
    $want2011 = $BootMedia -in 'PCA2011', 'Both'
    $want2023 = $BootMedia -in 'PCA2023', 'Both'
    $outputs  = Resolve-OutputPath -Want2011 $want2011 -Want2023 $want2023
    $needGB   = if ($want2023) { $MinFreeGB.TwoIsos } else { $MinFreeGB.OneIso }
    $freeGB   = (Get-PSDrive -Name $WorkDir.Substring(0, 1)).Free / 1GB
    if ($freeGB -lt $needGB) { throw ('{0:N0} GB free on {1}: - at least {2} GB is needed.' -f $freeGB, $WorkDir.Substring(0, 1), $needGB) }
    $keep = @()
    if ($KeepEditions) { $keep = @($KeepEditions -split ',' | ForEach-Object { [int]$_.Trim() } | Sort-Object -Unique) }
    # The GUI may rebuild an already-current ISO just to remove editions: then nothing is serviced.
    $serviceImages = -not ($Plan -and $Plan.UpToDate)

    Clear-StaleMount                                               # before the ACL reset walks the mount folders
    Initialize-WorkDirectory -Path $WorkDir -ResetChildren       # admin-only, no junctions, no foreign ACLs
    foreach ($d in $Paths.Media, $Paths.Temp, $Paths.Stage23) { if (Test-Path -LiteralPath $d) { Remove-Item -LiteralPath $d -Recurse -Force } }
    foreach ($d in $Paths.Media, $Paths.Packages, $Paths.Temp, $Paths.Logs, $Paths.MountOS, $Paths.MountRE, $Paths.MountPE) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
    Get-ChildItem -LiteralPath $Paths.Logs -File | Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-$LogRetentionDays) } | Remove-Item -Force -ErrorAction SilentlyContinue

    Start-Transcript -Path (Join-Path $Paths.Logs ('run-{0:yyyyMMdd-HHmmss}.log' -f (Get-Date))) | Out-Null
    try {
        $label = Copy-SourceMedia
        $editions = @(Select-InstallEdition -Keep $keep)
        $osProfile = Resolve-OsProfile -ImagePath $Paths.InstallWim
        Write-Step "Detected: $($osProfile.Label) - $($editions.Count) edition(s) kept"
        if ($ExpectedOs -and $osProfile.Os -ne $ExpectedOs) { throw "This ISO is $($osProfile.Label), not $ExpectedOs - use the matching launcher script." }
        $hostBuild = Get-HostBuild
        if ($serviceImages -and $hostBuild -lt $osProfile.MinHostBuild) {
            throw "Servicing $($osProfile.Label) needs Windows build $($osProfile.MinHostBuild) or newer on this PC (it is $hostBuild) - e.g. Windows 11 24H2+."
        }

        $packages = $null
        if ($serviceImages) {
            # ---- download + verify everything before touching any image ----
            Write-Step 'Resolving update packages'
            $packages = Get-RunPackageList -OsProfile $osProfile -Plan $Plan
            if ($osProfile.Baseline) { Write-Note ("  {0,-8} {1} (only on images older than UBR {2})" -f 'Baseline', $osProfile.Baseline.Title, $osProfile.Baseline.MinUBR) }
            $packages.GetEnumerator() | ForEach-Object { Write-Note ("  {0,-8} {1}" -f $_.Key, $_.Value.Title) }
            $files = @{}
            if ($osProfile.Baseline) { $files.Baseline = Save-UpdatePackage -Package $osProfile.Baseline; $files.BaselineMinUBR = $osProfile.Baseline.MinUBR }
            foreach ($key in $packages.Keys) { $files[$key] = Save-UpdatePackage -Package $packages[$key] }
            $defenderKit = if ($SkipDefender) { $null } else { Get-DefenderKit }
        } else {
            Write-Step 'ISO is already up to date - only removing editions, no updates applied'
        }
        $make2023 = if ($want2023) { Get-Make2023Script } else { $null }

        # ---- service ----
        if ($serviceImages) {
            $recoveryCache = @{}
            $n = 0
            foreach ($e in $editions) {
                $n++
                Write-Step "Edition $n of $($editions.Count): $($e.Name)"
                Update-InstallEdition -Edition $e -Files $files -RecoveryCache $recoveryCache
            }
            if ($defenderKit) { Add-DefenderUpdate -Editions $editions -Kit $defenderKit }
        }
        Export-KeptEdition -Editions $editions
        if ($serviceImages) {
            Update-BootImage -Files $files
            Update-SetupFile -Files $files
        }

        # ---- ISOs ----
        $made = @()
        if ($want2011) {
            New-StandardIso -Path $outputs.Standard -Label $label -Oscdimg $oscdimg
            $made += [pscustomobject]@{ Iso = $outputs.Standard; BootManagerSignedBy = Get-BootManagerIssuer (Join-Path $Paths.Media 'efi\boot\bootx64.efi') }
        }
        if ($want2023) {
            New-Pca2023Iso -Path $outputs.Pca2023 -ScriptPath $make2023 -Oscdimg $oscdimg
            $issuer = Get-IsoBootManagerIssuer -Path $outputs.Pca2023
            if ($issuer -notmatch 'UEFI CA 2023') { Write-Warning "The PCA2023 ISO's boot manager is signed by '$issuer', not Windows UEFI CA 2023." }
            $made += [pscustomobject]@{ Iso = $outputs.Pca2023; BootManagerSignedBy = $issuer }
        }

        # ---- report ----
        if ($serviceImages) {
            Write-Verification -ExpectedUBR (Get-TargetUBR -OsProfile $osProfile -Packages $packages) -KB $packages['LCU'].KB
        } else { Write-Verification }
        Write-Host ($made | Format-Table -AutoSize | Out-String -Width 250)
        foreach ($m in $made) { Write-Host "OUTPUT: $($m.Iso)" }      # parsed by the GUI
        Write-Host "Logs: $($Paths.Logs)"

        if (-not $KeepWorkFiles) {
            foreach ($d in $Paths.Media, $Paths.Temp) { Remove-Item -LiteralPath $d -Recurse -Force -ErrorAction SilentlyContinue }
            Write-Note 'Removed the working copy of the media (use -KeepWorkFiles to keep it).'
        }
    } catch {
        Write-Host "`nFAILED: $($_.Exception.Message)" -ForegroundColor Red
        Write-Host 'Discarding any mounted images. The original ISO is untouched.' -ForegroundColor Red
        foreach ($m in $Paths.MountOS, $Paths.MountRE, $Paths.MountPE) {
            if (Get-WindowsImage -Mounted | Where-Object Path -eq $m) { Dismount-WindowsImage -Path $m -Discard -ErrorAction SilentlyContinue | Out-Null }
        }
        throw
    } finally {
        $disk = Get-DiskImage -ImagePath $SourceIso -ErrorAction SilentlyContinue
        if ($disk -and $disk.Attached) { Dismount-DiskImage -ImagePath $SourceIso | Out-Null }
        Stop-Transcript | Out-Null
    }
}

function Read-Plan {
    <# .SYNOPSIS  Loads and validates a plan written by -PlanOnly. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $plan = Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json
    if ($plan.PlanVersion -notin 1, 2)              { throw "Unsupported plan file version $($plan.PlanVersion)." }
    if ($plan.Iso -ne $SourceIso)                    { throw "The plan $Path is for $($plan.Iso), not $SourceIso." }
    if ($plan.IsoSize -ne (Get-Item -LiteralPath $SourceIso).Length) { throw 'The ISO has changed since it was checked - check for updates again.' }
    foreach ($p in @($plan.Packages)) { foreach ($u in @($p.Urls)) { Assert-TrustedUrl -Url $u } }
    $plan
}

#endregion

#region ---- Entry point -------------------------------------------------------------------------

function Invoke-Main {
    $script:SourceIso = (Resolve-Path -LiteralPath $SourceIso).ProviderPath
    $script:WorkDir   = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($WorkDir).TrimEnd('\')
    Initialize-Path
    Initialize-WorkDirectory -Path $WorkDir                        # create + restrict to administrators
    New-Item -ItemType Directory -Path $Paths.Logs -Force | Out-Null
    if ($CleanupOnly) { Invoke-MountCleanup; return }
    if ($PlanOnly) {
        if (-not $PlanPath) { throw '-PlanOnly needs -PlanPath.' }
        $plan = New-MediaPlan
        $plan | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $PlanPath -Encoding UTF8
        return
    }
    $plan = if ($PlanPath) { Read-Plan -Path $PlanPath } else { $null }
    Invoke-MediaRefresh -Plan $plan
}

# Dot-sourcing (". .\Update-WindowsMedia.ps1 -SourceIso x") only loads the functions, for testing.
if ($MyInvocation.InvocationName -ne '.') {
    Invoke-Main
    exit 0
}

#endregion
