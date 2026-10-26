#Requires -RunAsAdministrator
#Requires -Version 5.1
<#
.SYNOPSIS
    Slipstreams the latest updates into Windows Server 2022, Windows Server 2025 or Windows 11
    (24H2 / 25H2 / 26H2) installation media, and can build a "Windows UEFI CA 2023" bootable ISO
    with Microsoft's Make2023BootableMedia.ps1 (KB5053484).

.DESCRIPTION
    The OS is detected from install.wim / install.esd. Every image on the disc is serviced
    separately and kept:
      install.wim  - every edition on the disc
      winre.wim    - the recovery environment inside each edition
      boot.wim     - WinPE and Windows Setup
      media files  - Setup Dynamic Update, setup.exe / setuphost.exe, boot manager, boot.stl

    Order follows Microsoft Learn "Update Windows installation media with Dynamic Update":
      WinRE   : LCU (servicing stack) -> Safe OS DU -> cleanup -> export
      Main OS : LCU -> cleanup -> [.NET 3.5] -> .NET CU -> export
      WinPE   : LCU -> cleanup -> export
      Media   : Setup DU -> setup.exe/setuphost.exe + boot manager + boot.stl from serviced WinPE
    Windows 11 24H2+ and Server 2025 cumulative updates can need checkpoint cumulative updates
    (for example KB5043080). They are downloaded into the same folder as the target update so DISM
    installs whichever ones the image needs, as Microsoft documents.
    Windows Server 2022 RTM media first gets KB5030216 (Sept 2023), which current updates require.

    Boot media output (-BootMedia):
      PCA2011  standard ISO (boot manager signed by Microsoft Windows Production PCA 2011)
      PCA2023  ISO built by Microsoft's Make2023BootableMedia.ps1 (boot manager signed by
               Windows UEFI CA 2023), for PCs where the 2011 certificate is revoked
      Both     (default) both ISOs

.PARAMETER SourceIso
    Original ISO. Never modified.
.PARAMETER OutputIso
    Path for the PCA2011 ISO. Default: "<source name> - Updated yyyy-MM.iso" next to the source.
    The PCA2023 ISO gets the same name with " - PCA2023" added.
.PARAMETER WorkDir
    Scratch folder on a local NTFS drive, no spaces. Needs ~45 GB (60 GB with -BootMedia Both/PCA2023).
.PARAMETER ExpectedOs
    Used by the launcher scripts: stop if the ISO isn't this OS (WS2022, WS2025, Win11).
.PARAMETER UsePinnedUpdates
    Use the October 2026 package list in this script instead of looking up the newest on the catalog.
.PARAMETER Make2023ScriptPath
    Use this local copy of Make2023BootableMedia.ps1 instead of downloading the latest from Microsoft.
.PARAMETER EnableNetFx3
    Also enable .NET Framework 3.5 in every edition (source: \sources\sxs on the media).
.PARAMETER SkipDefender
    Don't apply the Microsoft Defender update for OS installation images.
.PARAMETER ResetBase
    /ResetBase on the editions (smaller; updates can't be uninstalled afterwards).
.PARAMETER OutputDir
    Folder for the new ISO(s) when -OutputIso isn't given. Default: the source ISO's folder.
    Names are numbered " (2)", " (3)" ... instead of overwriting an existing ISO.
.PARAMETER PlanOnly
    Don't service anything: detect the OS/build of the ISO, look up the packages it needs and write
    them to -PlanPath as JSON (used by the GUI's review step).
.PARAMETER PlanPath
    With -PlanOnly: where to write the plan. Without it: apply exactly the packages in this plan.
.PARAMETER UiLog
    Also append every progress line to this file (the GUI shows it live).
.PARAMETER CleanupOnly
    Discard any images left mounted under -WorkDir and dismount the ISOs (used after Cancel).
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$SourceIso,
    [string]$OutputIso,
    [string]$OutputDir,
    [switch]$PlanOnly,
    [string]$PlanPath,
    [string]$UiLog,
    [switch]$CleanupOnly,
    [string]$WorkDir = 'C:\WinMediaRefresh',
    [ValidateSet('PCA2011','PCA2023','Both')][string]$BootMedia = 'Both',
    [ValidateSet('WS2022','WS2025','Win11')][string]$ExpectedOs,
    [switch]$UsePinnedUpdates,
    [string]$Make2023ScriptPath,
    [switch]$EnableNetFx3,
    [switch]$SkipDefender,
    [switch]$ResetBase
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

function Get-TS { '{0:HH:mm:ss}' -f (Get-Date) }
function Write-Step([string]$m) { Write-Host "$(Get-TS)  $m" -ForegroundColor Cyan }
function Write-Note([string]$m) { Write-Host "$(Get-TS)  $m" -ForegroundColor DarkGray }

# With -UiLog, everything shown on screen (including the Defender kit's output) is also appended
# to that file, which the GUI reads live.
if ($UiLog) {
    function Write-UiLog([string]$Text) {
        for ($try = 0; $try -lt 5; $try++) {
            try { [IO.File]::AppendAllText($UiLog, $Text + [Environment]::NewLine); return } catch { Start-Sleep -Milliseconds 50 }
        }
    }
    function Write-Host {
        param([Parameter(Position = 0, ValueFromRemainingArguments = $true)]$Object, $ForegroundColor, $BackgroundColor, [switch]$NoNewline, $Separator = ' ')
        $text = (@($Object) | ForEach-Object { "$_" }) -join $Separator
        Write-UiLog $text
        $p = @{ Object = $text }
        if ($ForegroundColor) { $p.ForegroundColor = $ForegroundColor }
        if ($NoNewline) { $p.NoNewline = $true }
        Microsoft.PowerShell.Utility\Write-Host @p
    }
    function Write-Warning {
        param([Parameter(Position = 0)][string]$Message)
        Write-UiLog "WARNING: $Message"
        Microsoft.PowerShell.Utility\Write-Warning $Message
    }
}

$DefenderKitUrl   = 'https://go.microsoft.com/fwlink/?linkid=2144531'   # defender-update-kit-x64.zip
$Make2023Url      = 'https://go.microsoft.com/fwlink/?linkid=2312820'   # Make2023BootableMedia.ps1 (KB5053484)
$Make2023Reviewed = '49223606EE8C57D2806D8F25C5BCAF56FB70D9D4CC1B54E168F3F52875C8F1AD'   # v1.4, reviewed 2026-10-26
$CDN              = 'https://catalog.sf.dl.delivery.mp.microsoft.com/filestreamingservice/files'

# =============================================================================================
# OS profiles: catalog title rules + October 2026 packages (verified on the catalog 2026-10-26)
# =============================================================================================
function Get-OsProfile([string]$Os, [string]$Ver) {
    switch ($Os) {
    'WS2022' {
        $p = 'Microsoft server operating system,? version 21H2'
        @{  Os = 'WS2022'; Label = 'Windows Server 2022'; Query = '{0} Microsoft server operating system version 21H2'
            MinHostBuild = 20348
            Rules = [ordered]@{
                LCU     = [scriptblock]::Create("`$_.Title -match '^\d{4}-\d{2} Cumulative Update for $p for x64-based Systems \(KB\d+\)'")
                SafeOS  = [scriptblock]::Create("`$_.Title -match '^\d{4}-\d{2} Dynamic Update for $p for x64' -and `$_.Products -match 'Safe OS'")
                SetupDU = [scriptblock]::Create("`$_.Title -match '^\d{4}-\d{2} Dynamic Update for $p for x64' -and `$_.Products -notmatch 'Safe OS'")
                DotNet  = [scriptblock]::Create("`$_.Title -match '^\d{4}-\d{2} Cumulative Update for \.NET Framework 3\.5 and 4\.8 for $p for x64'")
            }
            Baseline = @{ KB='KB5030216'; MinUBR=1970; Title='2023-09 Cumulative Update for Microsoft server operating system version 21H2 for x64-based Systems (KB5030216)'
                          Urls=@('https://catalog.s.download.windowsupdate.com/c/msdownload/update/software/secu/2023/09/windows10.0-kb5030216-x64_cbe587155f9818548b75f65d5cd41d341ed2fc61.msu') }
            ExpectedUBR = @{ KB5126655 = 5761 }
            Pinned = [ordered]@{
                LCU     = @{ KB='KB5126655'; Title='2026-10 Cumulative Update for Microsoft server operating system version 21H2 for x64-based Systems (KB5126655)'
                             Urls=@('https://catalog.s.download.windowsupdate.com/c/msdownload/update/software/secu/2026/10/windows10.0-kb5126655-x64_8053239cdb4c4264e6d76017d863cea4a2230804.msu') }
                SafeOS  = @{ KB='KB5126667'; Title='2026-10 Dynamic Update for Microsoft server operating system version 21H2 for x64-based Systems (KB5126667) [Safe OS]'
                             Urls=@('https://catalog.s.download.windowsupdate.com/d/msdownload/update/software/crup/2026/10/windows10.0-kb5126667-x64_8990d143fad056f8cdc7c0307cf7c318a27f64ac.cab') }
                SetupDU = @{ KB='KB5126658'; Title='2026-10 Dynamic Update for Microsoft server operating system version 21H2 for x64-based Systems (KB5126658) [Setup]'
                             Urls=@('https://catalog.s.download.windowsupdate.com/c/msdownload/update/software/crup/2026/10/windows10.0-kb5126658-x64_0ec6b8330918dc17226562ea155e7357acf46249.cab') }
                DotNet  = @{ KB='KB5127687'; Title='2026-10 Cumulative Update for .NET Framework 3.5 and 4.8 for Microsoft server operating system version 21H2 for x64 (KB5127687)'
                             Urls=@('https://catalog.s.download.windowsupdate.com/d/msdownload/update/software/secu/2026/10/windows10.0-kb5127687-x64-ndp48_ea99577fc39bf62051a7a4c0bdf4ddd69820e62d.msu') }
            }
        }
    }
    'WS2025' {
        $p = 'Microsoft server operating system,? version 24H2'
        @{  Os = 'WS2025'; Label = 'Windows Server 2025'; Query = '{0} Microsoft server operating system version 24H2'
            MinHostBuild = 26100
            Rules = [ordered]@{
                LCU     = [scriptblock]::Create("`$_.Title -match '^\d{4}-\d{2} Cumulative Update for $p for x64-based Systems \(KB\d+\)'")
                SafeOS  = [scriptblock]::Create("`$_.Title -match '^\d{4}-\d{2} Safe OS Dynamic Update for $p for x64'")
                SetupDU = [scriptblock]::Create("`$_.Title -match '^\d{4}-\d{2} Setup Dynamic Update for $p for x64'")
                DotNet  = [scriptblock]::Create("`$_.Title -match '^\d{4}-\d{2} Cumulative Update for \.NET Framework 3\.5 and 4\.8\.1 for $p for x64'")
            }
            Baseline = $null
            ExpectedUBR = @{ KB5126646 = 33650 }
            Pinned = [ordered]@{
                LCU     = @{ KB='KB5126646'; Title='2026-10 Cumulative Update for Microsoft server operating system version 24H2 for x64-based Systems (KB5126646) (26100.33650)'
                             Urls=@("$CDN/e61b291e-e9ed-402e-904a-2f97a63d9903/public/windows11.0-kb5126646-x64_1c4904f50bb65dd132a8f4c024de8d5fd91ff3b1.msu",
                                    "$CDN/d8b7f92b-bd35-4b4c-96e5-46ce984b31e0/public/windows11.0-kb5043080-x64_953449672073f8fb99badb4cc6d5d7849b9c83e8.msu") }
                SafeOS  = @{ KB='KB5126660'; Title='2026-10 Safe OS Dynamic Update for Microsoft server operating system version 24H2 for x64-based Systems (KB5126660)'
                             Urls=@("$CDN/90c8ab9b-d635-4f9d-acc3-34c28cf58205/public/windows11.0-kb5126660-x64_a9a10df97394035d5b319a76fc623747a0d0bf3e.cab") }
                SetupDU = @{ KB='KB5127359'; Title='2026-10 Setup Dynamic Update for Microsoft server operating system version 24H2 for x64-based Systems (KB5127359)'
                             Urls=@("$CDN/80770849-cfb0-49d6-b64d-82df54b65663/public/windows11.0-kb5127359-x64_5083811829660154413d2f031f6c7f813924b9d0.cab") }
                DotNet  = @{ KB='KB5127690'; Title='2026-10 Cumulative Update for .NET Framework 3.5 and 4.8.1 for Microsoft server operating system version 24H2 for x64 (KB5127690)'
                             Urls=@("$CDN/160d2d32-f1f8-42d8-8c04-db9b7c3cdb71/public/windows11.0-kb5127690-x64-ndp481_2799c97224d973d4b106f7b02cf27a493c38ed95.msu") }
            }
        }
    }
    'Win11' {
        $p = "Windows 11,? [Vv]ersion $Ver"
        $dotnet = if ($Ver -eq '26H2') {
            @{ KB='KB5127694'; Urls=@("$CDN/c1521a9e-28f5-4040-8a13-b8df59c3b2a8/public/windows11.0-kb5127694-x64-ndp481_a1a6f6d3c61e46a77278881fc5f7245bcf09ce3f.msu") }
        } else {
            @{ KB='KB5127690'; Urls=@("$CDN/160d2d32-f1f8-42d8-8c04-db9b7c3cdb71/public/windows11.0-kb5127690-x64-ndp481_2799c97224d973d4b106f7b02cf27a493c38ed95.msu") }
        }
        $dotnet.Title = "2026-10 Cumulative Update for .NET Framework 3.5 and 4.8.1 for Windows 11, version $Ver for x64 ($($dotnet.KB))"
        @{  Os = 'Win11'; Label = "Windows 11, version $Ver"; Query = "{0} Windows 11 Version $Ver"
            MinHostBuild = 26100
            Rules = [ordered]@{
                LCU     = [scriptblock]::Create("`$_.Title -match '^\d{4}-\d{2} Cumulative Update for $p for x64-based Systems \(KB\d+\)'")
                SafeOS  = [scriptblock]::Create("`$_.Title -match '^\d{4}-\d{2} Safe OS Dynamic Update for $p for x64'")
                SetupDU = [scriptblock]::Create("`$_.Title -match '^\d{4}-\d{2} Setup Dynamic Update for $p for x64'")
                DotNet  = [scriptblock]::Create("`$_.Title -match '^\d{4}-\d{2} Cumulative Update for \.NET Framework 3\.5 and 4\.8\.1 for $p for x64'")
            }
            Baseline = $null
            ExpectedUBR = @{ KB5127648 = 9711 }
            Pinned = [ordered]@{
                LCU     = @{ KB='KB5127648'; Title="2026-10 Cumulative Update for Windows 11, version $Ver for x64-based Systems (KB5127648)"
                             Urls=@("$CDN/4225b261-8248-43e5-a808-34f3faafe3f6/public/windows11.0-kb5127648-x64_2b88d2d308adc938fcd4d2876a68ee0b2a3c4c09.msu",
                                    "$CDN/d8b7f92b-bd35-4b4c-96e5-46ce984b31e0/public/windows11.0-kb5043080-x64_953449672073f8fb99badb4cc6d5d7849b9c83e8.msu") }
                SafeOS  = @{ KB='KB5127654'; Title="2026-10 Safe OS Dynamic Update for Windows 11, version $Ver for x64-based Systems (KB5127654)"
                             Urls=@("$CDN/f8397943-4d37-43cb-a167-74b567556f37/public/windows11.0-kb5127654-x64_87d6bc65b7b39cdd33e9570c7aff97e28ba31c2b.cab") }
                SetupDU = @{ KB='KB5127650'; Title="2026-10 Setup Dynamic Update for Windows 11, version $Ver for x64-based Systems (KB5127650)"
                             Urls=@("$CDN/019a2022-8528-44c7-ae4b-8089ccd0e996/public/windows11.0-kb5127650-x64_1e7fa0c7483710dcab60ee0ef8fe15cfeabd190f.cab") }
                DotNet  = $dotnet
            }
        }
    }
    }
}

function Resolve-OsProfile([string]$Wim) {
    $d = Get-WindowsImage -ImagePath $Wim -Index 1
    $build = ([version]$d.Version).Build
    if ("$($d.Architecture)" -notin '9','x64','amd64') { throw "Only x64 media is supported (image architecture: $($d.Architecture))." }
    if ($d.InstallationType -like 'Server*') {
        switch ($build) {
            20348   { return (Get-OsProfile 'WS2022') }
            26100   { return (Get-OsProfile 'WS2025') }
            default { throw "Unsupported Windows Server build $build (supported: 20348 = 2022, 26100 = 2025)." }
        }
    }
    switch ($build) {
        26100   { return (Get-OsProfile 'Win11' '24H2') }
        26200   { return (Get-OsProfile 'Win11' '25H2') }
        26300   { return (Get-OsProfile 'Win11' '26H2') }
        default { throw "Unsupported Windows client build $build (supported: Windows 11 24H2 / 25H2 / 26H2)." }
    }
}

# =============================================================================================
# Microsoft Update Catalog
# =============================================================================================
function Search-Catalog([string]$Query) {
    $uri  = 'https://www.catalog.update.microsoft.com/Search.aspx?q=' + [uri]::EscapeDataString($Query)
    $html = (Invoke-WebRequest -Uri $uri -UseBasicParsing).Content
    $us   = [Globalization.CultureInfo]::GetCultureInfo('en-US')
    foreach ($m in [regex]::Matches($html, '<tr id="([0-9a-f\-]{36})_R\d+"[\s\S]*?</tr>')) {
        $row = $m.Value
        $title = [regex]::Match($row, '_link[''"][^>]*>\s*([^<]+?)\s*</a>').Groups[1].Value
        $prod  = [regex]::Match($row, '_C2_R\d+">\s*([^<]*?)\s*</td>').Groups[1].Value
        $date  = [regex]::Match($row, '_C4_R\d+">\s*([^<]*?)\s*</td>').Groups[1].Value
        [pscustomobject]@{
            Id = $m.Groups[1].Value; Title = [Net.WebUtility]::HtmlDecode($title); Products = $prod
            Date = [datetime]::Parse($date, $us); KB = [regex]::Match($title, 'KB\d+').Value
        }
    }
}
function Get-CatalogUrls([string]$UpdateId) {
    $json = '[{"size":0,"languages":"","uidInfo":"' + $UpdateId + '","updateID":"' + $UpdateId + '"}]'
    $html = (Invoke-WebRequest -Uri 'https://www.catalog.update.microsoft.com/DownloadDialog.aspx' -Method Post `
             -ContentType 'application/x-www-form-urlencoded' -Body ('updateIDs=' + [uri]::EscapeDataString($json)) -UseBasicParsing).Content
    [regex]::Matches($html, "\.url\s*=\s*'([^']+)'") | ForEach-Object { $_.Groups[1].Value }
}
function Find-LatestPackages($OsProf) {
    $rows = @(); $seen = @{}
    for ($back = 0; $back -lt 4; $back++) {
        $q = $OsProf.Query -f (Get-Date).AddMonths(-$back).ToString('yyyy-MM')
        foreach ($r in @(Search-Catalog $q)) { if (-not $seen.ContainsKey($r.Id)) { $seen[$r.Id] = 1; $rows += $r } }
    }
    $found = [ordered]@{}
    foreach ($k in $OsProf.Rules.Keys) {
        $hit = $rows | Where-Object $OsProf.Rules[$k] | Sort-Object Date -Descending | Select-Object -First 1
        if (-not $hit) { throw "Catalog lookup found no package for $k." }
        $urls = @(Get-CatalogUrls $hit.Id)
        if ($urls.Count -lt 1) { throw "Catalog returned no download for $($hit.KB)." }
        $found[$k] = @{ KB = $hit.KB; Title = $hit.Title; Urls = $urls }
    }
    $found
}

# Downloads every file of a package (target + any checkpoint CUs) into packages\<KB>\ and returns
# the target file. Only that package's files live in the folder, as DISM checkpoint discovery requires.
function Get-Package([hashtable]$Pkg) {
    $dir = Join-Path $PkgDir $Pkg.KB
    New-Item -ItemType Directory -Path $dir -Force | Out-Null
    $names = @(); $target = $null
    foreach ($u in $Pkg.Urls) {
        $name = [IO.Path]::GetFileName(([uri]$u).AbsolutePath); $names += $name
        $dest = Join-Path $dir $name
        $sha1 = [regex]::Match($name, '_([0-9a-f]{40})\.(msu|cab)$').Groups[1].Value
        if (-not (Test-Path -LiteralPath $dest)) {
            Write-Note "Downloading $name"
            try   { Start-BitsTransfer -Source $u -Destination $dest -ErrorAction Stop }
            catch { Invoke-WebRequest -Uri $u -OutFile $dest -UseBasicParsing }
        }
        if ($sha1) {
            $actual = (Get-FileHash -LiteralPath $dest -Algorithm SHA1).Hash.ToLower()
            if ($actual -ne $sha1) { Remove-Item -LiteralPath $dest -Force; throw "SHA1 mismatch for $name (got $actual)." }
        }
        if ($name -match [regex]::Escape($Pkg.KB.ToLower())) { $target = $dest }
    }
    Get-ChildItem -LiteralPath $dir -File | Where-Object { $names -notcontains $_.Name } | Remove-Item -Force
    if (-not $target) {
        if ($Pkg.Urls.Count -eq 1) { $target = Join-Path $dir $names[0] } else { throw "Couldn't identify the $($Pkg.KB) file among its downloads." }
    }
    if ($names.Count -gt 1) { Write-Note "  $($Pkg.KB): $($names.Count - 1) checkpoint update(s) alongside - DISM installs what the image needs" }
    $target
}

# =============================================================================================
# Servicing helpers
# =============================================================================================
function Get-UBR([string]$Wim, [int]$Index) { [int](Get-WindowsImage -ImagePath $Wim -Index $Index).SPBuild }
function Add-Pkg([string]$Mount, [string]$Package, [string]$Label, [switch]$IgnoreCombinedLcu7E) {
    Write-Note "  + $(Split-Path $Package -Leaf) -> $Label"
    try {
        Add-WindowsPackage -Path $Mount -PackagePath $Package -LogPath (Join-Path $LogDir 'dism.log') -ErrorAction Stop | Out-Null
    } catch {
        if ($IgnoreCombinedLcu7E -and "$($_.Exception)" -like '*0x8007007e*') {
            Write-Warning "0x8007007e on $Label - known combined cumulative update issue in WinPE/WinRE; ignoring per Microsoft guidance."
        } else { throw }
    }
}
function Invoke-Cleanup([string]$Mount, [string]$Label, [switch]$Reset, [switch]$Defer) {
    Write-Note "  cleanup -> $Label"
    $a = @("/Image:$Mount", '/Cleanup-Image', '/StartComponentCleanup')
    if ($Reset) { $a += '/ResetBase' }
    if ($Defer) { $a += '/Defer' }
    & dism.exe @a "/LogPath:$(Join-Path $LogDir 'dism-cleanup.log')" | Out-Null
    if ($LASTEXITCODE -eq -2146498554) { Write-Warning "Cleanup deferred on $Label (pending operations need first boot)." }
    elseif ($LASTEXITCODE -ne 0) { throw "Component cleanup failed on $Label (exit $LASTEXITCODE)." }
}
function Clear-StaleMounts {
    Get-WindowsImage -Mounted -ErrorAction SilentlyContinue | Where-Object { $_.Path -like "$WorkDir*" } |
        ForEach-Object { Write-Warning "Discarding stale mount $($_.Path)"; Dismount-WindowsImage -Path $_.Path -Discard | Out-Null }
    & dism.exe /Cleanup-Mountpoints | Out-Null
}
function Get-EfiIssuer([string]$Path) {
    try { $c = (Get-AuthenticodeSignature -LiteralPath $Path).SignerCertificate; if ($c) { ($c.Issuer -split ',')[0] -replace '^CN=' } else { '(unsigned or unreadable)' } }
    catch { '(unreadable)' }
}
function Get-Make2023Script {
    if ($Make2023ScriptPath) { return (Resolve-Path -LiteralPath $Make2023ScriptPath).ProviderPath }
    $dest = Join-Path $PkgDir 'Make2023BootableMedia.ps1'
    try {
        Write-Note 'Downloading latest Make2023BootableMedia.ps1 from Microsoft (KB5053484)'
        $tmp = "$dest.download"
        Invoke-WebRequest -Uri $Make2023Url -OutFile $tmp -UseBasicParsing
        $head = [IO.File]::ReadAllBytes($tmp)[0..1]
        if ($head[0] -eq 0x50 -and $head[1] -eq 0x4B) {   # zip
            $x = Join-Path $TempDir 'make2023'; Expand-Archive -LiteralPath $tmp -DestinationPath $x -Force
            $f = Get-ChildItem $x -Recurse -Filter 'Make2023BootableMedia.ps1' | Select-Object -First 1
            if (-not $f) { throw 'Make2023BootableMedia.ps1 not found in the download.' }
            Move-Item -LiteralPath $f.FullName -Destination $dest -Force; Remove-Item $tmp -Force
        } else { Move-Item -LiteralPath $tmp -Destination $dest -Force }
        if ((Get-Content -LiteralPath $dest -TotalCount 12 | Out-String) -notmatch 'Windows UEFI CA 2023') {
            Remove-Item -LiteralPath $dest -Force; throw 'Downloaded file is not Make2023BootableMedia.ps1.'
        }
    } catch {
        $local = Join-Path $PSScriptRoot 'Make2023BootableMedia.ps1'
        if (Test-Path -LiteralPath $local) { Write-Warning "Download failed ($($_.Exception.Message)); using $local"; return $local }
        if (Test-Path -LiteralPath $dest)  { Write-Warning "Download failed ($($_.Exception.Message)); using cached $dest"; return $dest }
        throw
    }
    $dest
}

# =============================================================================================
# Plan / cleanup helpers (GUI)
# =============================================================================================
function Mount-IsoLetter([string]$Iso) {
    $img = Mount-DiskImage -ImagePath $Iso -Access ReadOnly -PassThru
    for ($t = 0; $t -lt 20; $t++) {
        $vol = $img | Get-Volume -ErrorAction SilentlyContinue
        if ($vol -and $vol.DriveLetter) { return $vol }
        Start-Sleep -Milliseconds 500
    }
    Dismount-DiskImage -ImagePath $Iso | Out-Null
    throw "Mounted $Iso but Windows gave it no drive letter."
}
function Get-TargetUBR($Prof, $Pkgs) {
    $kb = $Pkgs['LCU'].KB
    if ($Prof.ExpectedUBR.ContainsKey($kb)) { return [int]$Prof.ExpectedUBR[$kb] }
    $m = [regex]::Match($Pkgs['LCU'].Title, '\(\d{5}\.(\d+)\)\s*$')
    if ($m.Success) { return [int]$m.Groups[1].Value }
    $null
}
function New-MediaPlan {
    Write-Step "Checking $SourceIso"
    $vol = Mount-IsoLetter $SourceIso
    try {
        $wim = "$($vol.DriveLetter):\sources\install.wim"
        if (-not (Test-Path -LiteralPath $wim)) { $wim = "$($vol.DriveLetter):\sources\install.esd" }
        if (-not (Test-Path -LiteralPath $wim)) { throw 'No sources\install.wim or install.esd on this ISO.' }
        $prof = Resolve-OsProfile $wim
        $eds  = @(Get-WindowsImage -ImagePath $wim | ForEach-Object { [pscustomobject]@{ Index = $_.ImageIndex; Name = $_.ImageName } })
        $d1   = Get-WindowsImage -ImagePath $wim -Index 1
        $cur  = [int]$d1.SPBuild
        $ver  = "$($d1.Version)"
    } finally { Dismount-DiskImage -ImagePath $SourceIso | Out-Null }
    Write-Note "  $($prof.Label), build $ver, $($eds.Count) edition(s)"

    $source = 'Microsoft Update Catalog'
    if ($UsePinnedUpdates) { $pk = $prof.Pinned; $source = 'built-in October 2026 list' }
    else {
        try { $pk = Find-LatestPackages $prof }
        catch { Write-Warning "Catalog lookup failed ($($_.Exception.Message)); using the built-in October 2026 list."; $pk = $prof.Pinned; $source = 'built-in October 2026 list' }
    }
    $target = Get-TargetUBR $prof $pk
    $list = @()
    if ($prof.Baseline -and $cur -lt $prof.Baseline.MinUBR) {
        $list += [pscustomobject]@{ Key = 'Baseline'; KB = $prof.Baseline.KB; Title = $prof.Baseline.Title; Urls = @($prof.Baseline.Urls) }
    }
    foreach ($k in $pk.Keys) { $list += [pscustomobject]@{ Key = $k; KB = $pk[$k].KB; Title = $pk[$k].Title; Urls = @($pk[$k].Urls) } }
    $up = [bool]($target -and $cur -ge $target)
    if ($up) { Write-Note "  Already at UBR $cur (target $target) - nothing to do." }
    else { $list | ForEach-Object { Write-Note ("  {0,-8} {1}" -f $_.Key, $_.Title) } }
    $f = Get-Item -LiteralPath $SourceIso
    [pscustomobject]@{
        PlanVersion = 1; Iso = $SourceIso; IsoSize = $f.Length; IsoModified = $f.LastWriteTimeUtc.ToString('o')
        Os = $prof.Os; Label = $prof.Label; Version = $ver; CurrentUBR = $cur; TargetUBR = $target; UpToDate = $up
        Editions = $eds; Packages = $list; Source = $source; CreatedUtc = (Get-Date).ToUniversalTime().ToString('o')
    }
}
function Invoke-MountCleanup {
    Write-Step "Cleaning up after an interrupted run in $WorkDir"
    Get-WindowsImage -Mounted -ErrorAction SilentlyContinue | Where-Object { $_.Path -like "$WorkDir*" } |
        ForEach-Object { Write-Note "  discarding mount $($_.Path)"; Dismount-WindowsImage -Path $_.Path -Discard -ErrorAction SilentlyContinue | Out-Null }
    & dism.exe /Cleanup-Mountpoints | Out-Null
    foreach ($iso in @($SourceIso) + @(Get-ChildItem -LiteralPath $WorkDir -Filter *.iso -ErrorAction SilentlyContinue | ForEach-Object FullName)) {
        $di = Get-DiskImage -ImagePath $iso -ErrorAction SilentlyContinue
        if ($di -and $di.Attached) { Write-Note "  dismounting $iso"; Dismount-DiskImage -ImagePath $iso | Out-Null }
    }
    Write-Step 'Cleanup finished'
}

# =============================================================================================
# Pre-flight
# =============================================================================================
$SourceIso = (Resolve-Path -LiteralPath $SourceIso).ProviderPath
$WorkDir   = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($WorkDir).TrimEnd('\')

if ($CleanupOnly) { Invoke-MountCleanup; exit 0 }
if ($PlanOnly) {
    if (-not $PlanPath) { throw '-PlanOnly needs -PlanPath.' }
    $plan = New-MediaPlan
    $plan | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $PlanPath -Encoding UTF8
    exit 0
}
$Plan = $null
if ($PlanPath) {
    $Plan = Get-Content -LiteralPath $PlanPath -Raw | ConvertFrom-Json
    if ($Plan.Iso -ne $SourceIso) { throw "Plan $PlanPath is for $($Plan.Iso), not $SourceIso." }
    if ($Plan.IsoSize -ne (Get-Item -LiteralPath $SourceIso).Length) { throw 'The ISO has changed since it was checked - check for updates again.' }
}

$Oscdimg = @(
    "${env:ProgramFiles(x86)}\Windows Kits\10\Assessment and Deployment Kit\Deployment Tools\amd64\Oscdimg\oscdimg.exe",
    "$env:ProgramFiles\Windows Kits\10\Assessment and Deployment Kit\Deployment Tools\amd64\Oscdimg\oscdimg.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $Oscdimg) { throw "oscdimg.exe not found. Install the Windows ADK 'Deployment Tools' feature (winget install --id Microsoft.WindowsADK), then rerun." }
if ($WorkDir -match '\s') { throw "-WorkDir must not contain spaces (oscdimg boot arguments can't quote them)." }

$want2011 = $BootMedia -in 'PCA2011','Both'
$want2023 = $BootMedia -in 'PCA2023','Both'
if ($OutputIso) {
    $OutputIso   = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputIso)
    $OutputIso23 = Join-Path (Split-Path $OutputIso) ([IO.Path]::GetFileNameWithoutExtension($OutputIso) + ' - PCA2023.iso')
    foreach ($o in @($(if ($want2011) { $OutputIso }), $(if ($want2023) { $OutputIso23 })) | Where-Object { $_ }) {
        if (Test-Path -LiteralPath $o) { throw "Output ISO already exists: $o - delete or rename it first." }
    }
} else {
    $outDir = if ($OutputDir) { $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDir) } else { Split-Path -LiteralPath $SourceIso }
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    $base = "{0} - Updated {1:yyyy-MM}" -f [IO.Path]::GetFileNameWithoutExtension($SourceIso), (Get-Date)
    $n = 1
    do {
        $sfx = if ($n -gt 1) { " ($n)" } else { '' }
        $OutputIso   = Join-Path $outDir "$base$sfx.iso"
        $OutputIso23 = Join-Path $outDir "$base$sfx - PCA2023.iso"
        $n++
    } while ((Test-Path -LiteralPath $OutputIso) -or (Test-Path -LiteralPath $OutputIso23))
}

$drive = (Split-Path -Qualifier $WorkDir).TrimEnd(':')
$needGB = if ($want2023) { 60 } else { 45 }
$free = (Get-PSDrive $drive).Free / 1GB
if ($free -lt $needGB) { throw ("{0:N0} GB free on {1}: - at least {2} GB is needed for -WorkDir." -f $free, $drive, $needGB) }
if ((Get-Volume -DriveLetter $drive).FileSystem -ne 'NTFS') { throw "-WorkDir must be on an NTFS volume (WIM mounting needs it)." }

$MediaDir = Join-Path $WorkDir 'media'
$PkgDir   = Join-Path $WorkDir 'packages'
$TempDir  = Join-Path $WorkDir 'temp'
$LogDir   = Join-Path $WorkDir 'logs'
$MntOS    = Join-Path $WorkDir 'mount\os'
$MntRE    = Join-Path $WorkDir 'mount\re'
$MntPE    = Join-Path $WorkDir 'mount\pe'
$Stage23  = Join-Path $WorkDir 'pca2023'

Clear-StaleMounts
foreach ($d in $MediaDir, $TempDir, $Stage23) { if (Test-Path $d) { Remove-Item $d -Recurse -Force } }
foreach ($d in $MediaDir, $PkgDir, $TempDir, $LogDir, $MntOS, $MntRE, $MntPE) { New-Item -ItemType Directory -Path $d -Force | Out-Null }

Start-Transcript -Path (Join-Path $LogDir ("run-{0:yyyyMMdd-HHmmss}.log" -f (Get-Date))) | Out-Null
$isoMounted = $false
try {
    # -----------------------------------------------------------------------------------------
    Write-Step 'Copying original media'
    $vol = Mount-IsoLetter $SourceIso; $isoMounted = $true
    $Label = if ($vol.FileSystemLabel) { $vol.FileSystemLabel } else { 'WIN_UPDATED' }
    Copy-Item -Path "$($vol.DriveLetter):\*" -Destination $MediaDir -Recurse -Force
    Dismount-DiskImage -ImagePath $SourceIso | Out-Null; $isoMounted = $false
    Get-ChildItem $MediaDir -Recurse -File | Where-Object IsReadOnly | ForEach-Object { $_.IsReadOnly = $false }

    $InstallWim = Join-Path $MediaDir 'sources\install.wim'
    $InstallEsd = Join-Path $MediaDir 'sources\install.esd'
    $BootWim    = Join-Path $MediaDir 'sources\boot.wim'
    if (-not (Test-Path $InstallWim) -and (Test-Path $InstallEsd)) {
        Write-Step 'install.esd found - converting every edition to install.wim (DISM can only service WIM)'
        foreach ($e in Get-WindowsImage -ImagePath $InstallEsd) {
            Write-Note "  export index $($e.ImageIndex): $($e.ImageName)"
            Export-WindowsImage -SourceImagePath $InstallEsd -SourceIndex $e.ImageIndex -DestinationImagePath $InstallWim -CompressionType max | Out-Null
        }
        Remove-Item -LiteralPath $InstallEsd -Force
    }
    if (-not (Test-Path $InstallWim)) { throw 'No sources\install.wim or install.esd on this media (split .swm media is not supported).' }

    $OsProf = Resolve-OsProfile $InstallWim
    Write-Step "Detected: $($OsProf.Label)"
    if ($ExpectedOs -and $OsProf.Os -ne $ExpectedOs) { throw "This ISO is $($OsProf.Label), not $ExpectedOs - use the matching launcher script." }
    $hostBuild = [Environment]::OSVersion.Version.Build
    if ($hostBuild -lt $OsProf.MinHostBuild) {
        throw "Servicing $($OsProf.Label) needs a host running Windows build $($OsProf.MinHostBuild) or newer (this PC is build $hostBuild) - e.g. Windows 11 24H2+."
    }

    # -----------------------------------------------------------------------------------------
    Write-Step 'Resolving update packages'
    $Pkgs = $OsProf.Pinned
    if ($Plan) {
        if ($Plan.Os -ne $OsProf.Os) { throw "Plan is for $($Plan.Label) but the media is $($OsProf.Label)." }
        Write-Note "  using the reviewed list from $($Plan.CreatedUtc) ($($Plan.Source))"
        $Pkgs = [ordered]@{}
        foreach ($p in $Plan.Packages) {
            if ($p.Key -ne 'Baseline') { $Pkgs[$p.Key] = @{ KB = $p.KB; Title = $p.Title; Urls = @($p.Urls) } }
        }
        foreach ($k in 'LCU','SafeOS','SetupDU','DotNet') { if (-not $Pkgs.Contains($k)) { throw "Plan is missing the $k package." } }
    }
    elseif (-not $UsePinnedUpdates) {
        try { $Pkgs = Find-LatestPackages $OsProf }
        catch { Write-Warning "Catalog discovery failed ($($_.Exception.Message)); using the pinned October 2026 list."; $Pkgs = $OsProf.Pinned }
    }
    if ($OsProf.Baseline) { Write-Note ("  {0,-8} {1} (only if an image is older than UBR {2})" -f 'Baseline', $OsProf.Baseline.Title, $OsProf.Baseline.MinUBR) }
    $Pkgs.GetEnumerator() | ForEach-Object { Write-Note ("  {0,-8} {1}" -f $_.Key, $_.Value.Title) }

    $File = @{}
    if ($OsProf.Baseline) { $File.Baseline = Get-Package $OsProf.Baseline }
    foreach ($k in $Pkgs.Keys) { $File[$k] = Get-Package $Pkgs[$k] }

    $DefenderScript = $null; $DefenderCab = $null
    if (-not $SkipDefender) {
        try {
            $zip = Join-Path $PkgDir 'defender-update-kit-x64.zip'
            Write-Note 'Downloading Microsoft Defender update kit for OS images'
            Invoke-WebRequest -Uri $DefenderKitUrl -OutFile $zip -UseBasicParsing
            $kit = Join-Path $TempDir 'defender-kit'
            Expand-Archive -LiteralPath $zip -DestinationPath $kit -Force
            $DefenderScript = (Get-ChildItem $kit -Recurse -Filter 'DefenderUpdateWinImage.ps1' | Select-Object -First 1).FullName
            $DefenderCab    = (Get-ChildItem $kit -Recurse -Filter 'defender-dism-x64.cab'      | Select-Object -First 1).FullName
            $sig = Get-AuthenticodeSignature -LiteralPath $DefenderScript
            if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'Microsoft') {
                Write-Warning 'Defender kit script is not validly Microsoft-signed - skipping Defender update.'; $DefenderScript = $null
            }
        } catch { Write-Warning "Defender kit unavailable ($($_.Exception.Message)) - skipping Defender update."; $DefenderScript = $null }
    }

    $Make2023 = $null
    if ($want2023) {
        $Make2023 = Get-Make2023Script
        $h = (Get-FileHash -LiteralPath $Make2023 -Algorithm SHA256).Hash
        $v = (Select-String -LiteralPath $Make2023 -Pattern 'Version\s*:\s*([\d.]+)' | Select-Object -First 1).Matches.Groups[1].Value
        Write-Note "  Make2023BootableMedia.ps1 version $v  SHA256 $h"
        if ($h -ne $Make2023Reviewed) { Write-Note '  (newer than the v1.4 copy this script was tested with - it is Microsoft-published but unsigned)' }
    }

    # -----------------------------------------------------------------------------------------
    # Main OS editions + WinRE (Microsoft steps 1-16)
    # -----------------------------------------------------------------------------------------
    $editions = Get-WindowsImage -ImagePath $InstallWim
    $ServicedRE = @{}
    foreach ($ed in $editions) {
        $i = $ed.ImageIndex
        Write-Step "install.wim index ${i} of $($editions.Count): $($ed.ImageName)"
        $needBaseline = $OsProf.Baseline -and ((Get-UBR $InstallWim $i) -lt $OsProf.Baseline.MinUBR)
        Mount-WindowsImage -ImagePath $InstallWim -Index $i -Path $MntOS | Out-Null

        $reInOS = Join-Path $MntOS 'Windows\System32\Recovery\winre.wim'
        if (Test-Path -LiteralPath $reInOS) {
            $reHash = (Get-FileHash -LiteralPath $reInOS -Algorithm SHA256).Hash
            if (-not $ServicedRE.ContainsKey($reHash)) {
                Write-Step "  WinRE for index $i"
                $reWork = Join-Path $TempDir "winre-$i.wim"; $reOut = Join-Path $TempDir "winre-$i-serviced.wim"
                Copy-Item -LiteralPath $reInOS -Destination $reWork -Force
                (Get-Item $reWork).Attributes = 'Normal'
                $reBaseline = $OsProf.Baseline -and ((Get-UBR $reWork 1) -lt $OsProf.Baseline.MinUBR)
                Mount-WindowsImage -ImagePath $reWork -Index 1 -Path $MntRE | Out-Null
                if ($reBaseline) { Add-Pkg $MntRE $File.Baseline 'WinRE (baseline)' -IgnoreCombinedLcu7E }
                Add-Pkg $MntRE $File.LCU    'WinRE (servicing stack via LCU)' -IgnoreCombinedLcu7E   # step 1
                Add-Pkg $MntRE $File.SafeOS 'WinRE (Safe OS DU)'                                      # step 6
                Invoke-Cleanup $MntRE 'WinRE' -Reset -Defer                                            # step 7
                Dismount-WindowsImage -Path $MntRE -Save | Out-Null
                Export-WindowsImage -SourceImagePath $reWork -SourceIndex 1 -DestinationImagePath $reOut | Out-Null  # step 8
                Write-Note "  WinRE now $((Get-WindowsImage -ImagePath $reOut -Index 1).Version)"
                $ServicedRE[$reHash] = $reOut
            } else { Write-Note '  WinRE identical to an already-serviced copy - reusing it' }
            Copy-Item -LiteralPath $ServicedRE[$reHash] -Destination $reInOS -Force
        } else { Write-Warning "  index $i has no winre.wim - skipping WinRE" }

        if ($needBaseline) { Add-Pkg $MntOS $File.Baseline "index $i (baseline $($OsProf.Baseline.KB))" }
        Add-Pkg $MntOS $File.LCU "index $i (LCU)"                                                 # steps 9 + 13
        Invoke-Cleanup $MntOS "index $i" -Reset:$ResetBase                                         # step 14
        if ($EnableNetFx3) {
            Write-Note "  + NetFx3 -> index $i"
            Enable-WindowsOptionalFeature -Path $MntOS -FeatureName NetFx3 -All -LimitAccess `
                -Source (Join-Path $MediaDir 'sources\sxs') -LogPath (Join-Path $LogDir 'dism.log') | Out-Null
        }
        Add-Pkg $MntOS $File.DotNet "index $i (.NET CU)"                                          # step 15
        Dismount-WindowsImage -Path $MntOS -Save | Out-Null
    }

    if ($DefenderScript) {
        foreach ($ed in $editions) {
            Write-Step "Defender update -> install.wim index $($ed.ImageIndex)"
            $dw = Join-Path $TempDir "defender-$($ed.ImageIndex)"; New-Item -ItemType Directory $dw -Force | Out-Null
            try { & $DefenderScript -WorkingDirectory $dw -Action AddUpdate -ImagePath $InstallWim -ImageIndex $ed.ImageIndex -Package $DefenderCab }
            catch { Write-Warning "Defender update failed on index $($ed.ImageIndex): $($_.Exception.Message)"; Clear-StaleMounts }
        }
    }

    Write-Step 'Exporting all editions to a clean install.wim'
    $newInstall = Join-Path $TempDir 'install.wim'
    foreach ($ed in $editions) {
        Write-Note "  export index $($ed.ImageIndex): $($ed.ImageName)"
        Export-WindowsImage -SourceImagePath $InstallWim -SourceIndex $ed.ImageIndex -DestinationImagePath $newInstall -CompressionType max | Out-Null
    }
    Move-Item -LiteralPath $newInstall -Destination $InstallWim -Force

    # -----------------------------------------------------------------------------------------
    # WinPE / Setup - boot.wim (Microsoft steps 17-25)
    # -----------------------------------------------------------------------------------------
    $peImages = @(Get-WindowsImage -ImagePath $BootWim)
    foreach ($pe in $peImages) {
        $i = $pe.ImageIndex
        Write-Step "boot.wim index ${i}: $($pe.ImageName)"
        $needBaseline = $OsProf.Baseline -and ((Get-UBR $BootWim $i) -lt $OsProf.Baseline.MinUBR)
        Mount-WindowsImage -ImagePath $BootWim -Index $i -Path $MntPE | Out-Null
        if ($needBaseline) { Add-Pkg $MntPE $File.Baseline "boot.wim $i (baseline)" -IgnoreCombinedLcu7E }
        Add-Pkg $MntPE $File.LCU "boot.wim $i (LCU)" -IgnoreCombinedLcu7E                        # steps 17 + 23
        Invoke-Cleanup $MntPE "boot.wim $i" -Reset -Defer                                         # step 24
        if ($i -eq $peImages[-1].ImageIndex) {
            Copy-Item (Join-Path $MntPE 'sources\setup.exe') $TempDir -Force
            if ([version](Get-WindowsImage -ImagePath $BootWim -Index $i).Version -ge [version]'10.0.26100') {
                Copy-Item (Join-Path $MntPE 'sources\setuphost.exe') $TempDir -Force
            }
            Copy-Item (Join-Path $MntPE 'Windows\Boot\EFI\bootmgfw.efi') $TempDir -Force
            Copy-Item (Join-Path $MntPE 'Windows\Boot\EFI\bootmgr.efi')  $TempDir -Force
            $stl = Join-Path $MntPE 'Windows\Boot\EFI\boot.stl'
            if (Test-Path $stl) { Copy-Item $stl $TempDir -Force } else { Write-Warning 'boot.stl not found in serviced WinPE.' }
        }
        Dismount-WindowsImage -Path $MntPE -Save | Out-Null
        Export-WindowsImage -SourceImagePath $BootWim -SourceIndex $i -DestinationImagePath (Join-Path $TempDir 'boot.wim') | Out-Null   # step 25
    }
    Move-Item -LiteralPath (Join-Path $TempDir 'boot.wim') -Destination $BootWim -Force

    # -----------------------------------------------------------------------------------------
    # Media files (Microsoft steps 26-28)
    # -----------------------------------------------------------------------------------------
    Write-Step 'Updating setup files on the media'
    & "$env:SystemRoot\System32\expand.exe" $File.SetupDU -F:* (Join-Path $MediaDir 'sources') | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "Expanding Setup Dynamic Update failed (exit $LASTEXITCODE)." }
    Copy-Item (Join-Path $TempDir 'setup.exe') (Join-Path $MediaDir 'sources\setup.exe') -Force
    if (Test-Path (Join-Path $TempDir 'setuphost.exe')) { Copy-Item (Join-Path $TempDir 'setuphost.exe') (Join-Path $MediaDir 'sources\setuphost.exe') -Force }
    Get-ChildItem $MediaDir -Recurse -Force -Filter 'b*.efi' | ForEach-Object {
        if ($_.Name -in 'bootmgfw.efi','bootx64.efi') { Copy-Item (Join-Path $TempDir 'bootmgfw.efi') $_.FullName -Force }
        elseif ($_.Name -eq 'bootmgr.efi')            { Copy-Item (Join-Path $TempDir 'bootmgr.efi')  $_.FullName -Force }
    }
    if (Test-Path (Join-Path $TempDir 'boot.stl')) { Copy-Item (Join-Path $TempDir 'boot.stl') (Join-Path $MediaDir 'efi\microsoft\boot\boot.stl') -Force }

    # -----------------------------------------------------------------------------------------
    # ISO(s)
    # -----------------------------------------------------------------------------------------
    $made = @()
    if ($want2011) {
        Write-Step 'Building standard ISO (PCA 2011 boot manager)'
        $etfs = Join-Path $MediaDir 'boot\etfsboot.com'
        $efis = Join-Path $MediaDir 'efi\microsoft\boot\efisys.bin'
        & $Oscdimg -m -o -u2 -udfver102 "-l$Label" "-bootdata:2#p0,e,b$etfs#pEF,e,b$efis" $MediaDir $OutputIso
        if ($LASTEXITCODE -ne 0) { throw "oscdimg failed (exit $LASTEXITCODE)." }
        $made += [pscustomobject]@{ Iso = $OutputIso; BootX64Issuer = (Get-EfiIssuer (Join-Path $MediaDir 'efi\boot\bootx64.efi')) }
    }
    if ($want2023) {
        Write-Step "Building 'Windows UEFI CA 2023' ISO with Microsoft's Make2023BootableMedia.ps1"
        # Built under WorkDir (no spaces/brackets - the script doesn't quote or escape paths), then moved.
        $tmp23 = Join-Path $WorkDir 'pca2023-output.iso'
        if (Test-Path -LiteralPath $tmp23) { Remove-Item -LiteralPath $tmp23 -Force }
        $env:PATH = (Split-Path $Oscdimg) + ';' + $env:PATH
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $Make2023 -MediaPath $MediaDir -TargetType ISO -ISOPath $tmp23 -StagingDir $Stage23 | ForEach-Object { Write-Host "    $_" }
        if (-not (Test-Path -LiteralPath $tmp23) -or (Get-Item -LiteralPath $tmp23).Length -lt 1GB) {
            throw 'Make2023BootableMedia.ps1 did not produce an ISO - see its messages above.'
        }
        Move-Item -LiteralPath $tmp23 -Destination $OutputIso23
        $m = Mount-DiskImage -ImagePath $OutputIso23 -PassThru
        try { $iss = Get-EfiIssuer ("{0}:\efi\boot\bootx64.efi" -f ($m | Get-Volume).DriveLetter) }
        finally { Dismount-DiskImage -ImagePath $OutputIso23 | Out-Null }
        if ($iss -notmatch '2023') { Write-Warning "PCA2023 ISO boot manager issuer reads '$iss' - check the output above." }
        $made += [pscustomobject]@{ Iso = $OutputIso23; BootX64Issuer = $iss }
    }

    # -----------------------------------------------------------------------------------------
    Write-Step 'Verification'
    $report = foreach ($w in 'install.wim','boot.wim') {
        Get-WindowsImage -ImagePath (Join-Path $MediaDir "sources\$w") | ForEach-Object {
            $d = Get-WindowsImage -ImagePath (Join-Path $MediaDir "sources\$w") -Index $_.ImageIndex
            [pscustomobject]@{ File = $w; Index = $_.ImageIndex; Name = $_.ImageName; Version = $d.Version; UBR = [int]$d.SPBuild }
        }
    }
    Write-Host ($report | Format-Table -AutoSize | Out-String -Width 200)
    $exp = $OsProf.ExpectedUBR[$Pkgs['LCU'].KB]
    if (-not $exp) { $mm = [regex]::Match($Pkgs['LCU'].Title, '\(\d{5}\.(\d+)\)\s*$'); if ($mm.Success) { $exp = [int]$mm.Groups[1].Value } }
    if ($exp) {
        $bad = @($report | Where-Object { $_.UBR -ne $exp })
        if ($bad.Count) { Write-Warning "$($bad.Count) image(s) are not at UBR $exp ($($Pkgs['LCU'].KB)) - check the log." }
        else { Write-Host "All images at UBR $exp ($($Pkgs['LCU'].KB))." -ForegroundColor Green }
    } else { Write-Host "Check the UBR column against the $($Pkgs['LCU'].KB) article." }
    Write-Host ($made | Format-Table -AutoSize | Out-String -Width 250)
    foreach ($x in $made) { Write-Host "OUTPUT: $($x.Iso)" }
    Write-Host "Logs: $LogDir"
}
catch {
    Write-Host "`nFAILED: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host 'Discarding any mounted images. The original ISO is untouched.' -ForegroundColor Red
    foreach ($m in $MntOS, $MntRE, $MntPE) {
        if (Get-WindowsImage -Mounted | Where-Object Path -eq $m) { Dismount-WindowsImage -Path $m -Discard | Out-Null }
    }
    throw
}
finally {
    if ($isoMounted) { Dismount-DiskImage -ImagePath $SourceIso -ErrorAction SilentlyContinue | Out-Null }
    Stop-Transcript | Out-Null
}
exit 0
