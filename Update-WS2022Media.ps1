#Requires -RunAsAdministrator
#Requires -Version 5.1
<#
.SYNOPSIS
    Slipstreams the latest updates into Windows Server 2022 installation media,
    following Microsoft's "Update Windows installation media with Dynamic Update" process.

.DESCRIPTION
    Every image on the disc is serviced separately and kept:
      install.wim  - all editions (Standard/Datacenter, Core and Desktop Experience)
      winre.wim    - the recovery environment inside each edition
      boot.wim     - index 1 (WinPE) and index 2 (Windows Setup)
      media files  - Setup Dynamic Update, setup.exe, boot manager, boot.stl

    Order of operations follows the Microsoft Learn sequence table:
      WinRE   : (baseline LCU if needed) -> LCU (servicing stack) -> Safe OS DU -> cleanup -> export
      Main OS : (baseline LCU if needed) -> LCU -> cleanup -> [.NET 3.5] -> .NET CU -> export
      WinPE   : (baseline LCU if needed) -> LCU -> cleanup -> export
      Media   : Setup DU -> setup.exe + boot manager + boot.stl from serviced WinPE
    Then optional Microsoft Defender platform/definitions update for each edition, and a new bootable ISO.

    RTM Server 2022 media (build 20348.169) must first receive an update released on/after
    September 12, 2023 (KB5030216) before current cumulative updates can be added offline
    (see KB5126655 "Install this update" notes). The script detects this and applies the baseline
    automatically.

.PARAMETER SourceIso
    Path to the original Windows Server 2022 ISO. It is never modified.

.PARAMETER OutputIso
    Path for the new ISO. Defaults to "<source name> - Updated yyyy-MM.iso" next to the source.

.PARAMETER WorkDir
    Scratch folder (needs ~45 GB free). Keep it short and on a local NTFS drive.

.PARAMETER UsePinnedUpdates
    Skip Microsoft Update Catalog discovery and use the October 2026 package list baked into this script.

.PARAMETER EnableNetFx3
    Also enable .NET Framework 3.5 in every edition (from \sources\sxs on the media). Off by default,
    because it isn't enabled on stock Windows Server.

.PARAMETER SkipDefender
    Don't apply the Microsoft Defender update for OS installation images.

.PARAMETER ResetBase
    Run /ResetBase on the main OS editions (smaller image, but updates in the image can no longer be
    uninstalled). Off by default, matching Microsoft's sample.

.EXAMPLE
    .\Update-WS2022Media.ps1 -SourceIso "D:\ISO\Server 2022 x64 [X22-74290].ISO"
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$SourceIso,
    [string]$OutputIso,
    [string]$WorkDir = 'C:\WS2022Refresh',
    [switch]$UsePinnedUpdates,
    [switch]$EnableNetFx3,
    [switch]$SkipDefender,
    [switch]$ResetBase
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'   # makes Invoke-WebRequest far faster on PS 5.1
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

function Get-TS { '{0:HH:mm:ss}' -f (Get-Date) }
function Write-Step([string]$m) { Write-Host "$(Get-TS)  $m" -ForegroundColor Cyan }
function Write-Note([string]$m) { Write-Host "$(Get-TS)  $m" -ForegroundColor DarkGray }

# ---------------------------------------------------------------------------------------------
# Package list. Verified against the Microsoft Update Catalog on 2026-10-25.
# Used as-is with -UsePinnedUpdates, or as the fallback if catalog discovery fails.
# ---------------------------------------------------------------------------------------------
$Pinned = [ordered]@{
    Baseline = @{ KB='KB5030216'; Title='2023-09 Cumulative Update for Microsoft server operating system version 21H2 for x64-based Systems (KB5030216)'
                  Url='https://catalog.s.download.windowsupdate.com/c/msdownload/update/software/secu/2023/09/windows10.0-kb5030216-x64_cbe587155f9818548b75f65d5cd41d341ed2fc61.msu' }
    LCU      = @{ KB='KB5126655'; Title='2026-10 Cumulative Update for Microsoft server operating system version 21H2 for x64-based Systems (KB5126655)'
                  Url='https://catalog.s.download.windowsupdate.com/c/msdownload/update/software/secu/2026/10/windows10.0-kb5126655-x64_8053239cdb4c4264e6d76017d863cea4a2230804.msu' }
    SafeOS   = @{ KB='KB5126667'; Title='2026-10 Dynamic Update for Microsoft server operating system version 21H2 for x64-based Systems (KB5126667) [Safe OS]'
                  Url='https://catalog.s.download.windowsupdate.com/d/msdownload/update/software/crup/2026/10/windows10.0-kb5126667-x64_8990d143fad056f8cdc7c0307cf7c318a27f64ac.cab' }
    SetupDU  = @{ KB='KB5126658'; Title='2026-10 Dynamic Update for Microsoft server operating system version 21H2 for x64-based Systems (KB5126658) [Setup]'
                  Url='https://catalog.s.download.windowsupdate.com/c/msdownload/update/software/crup/2026/10/windows10.0-kb5126658-x64_0ec6b8330918dc17226562ea155e7357acf46249.cab' }
    DotNet   = @{ KB='KB5127687'; Title='2026-10 Cumulative Update for .NET Framework 3.5 and 4.8 for Microsoft server operating system version 21H2 for x64 (KB5127687)'
                  Url='https://catalog.s.download.windowsupdate.com/d/msdownload/update/software/secu/2026/10/windows10.0-kb5127687-x64-ndp48_ea99577fc39bf62051a7a4c0bdf4ddd69820e62d.msu' }
}
$DefenderKitUrl  = 'https://go.microsoft.com/fwlink/?linkid=2144531'   # defender-update-kit-x64.zip
$BaselineMinUBR  = 1970                                                # KB5030216 = 20348.1970

# ---------------------------------------------------------------------------------------------
# Microsoft Update Catalog helpers
# ---------------------------------------------------------------------------------------------
function Search-Catalog([string]$Query) {
    $uri  = 'https://www.catalog.update.microsoft.com/Search.aspx?q=' + [uri]::EscapeDataString($Query)
    $html = (Invoke-WebRequest -Uri $uri -UseBasicParsing).Content
    $us   = [Globalization.CultureInfo]::GetCultureInfo('en-US')
    foreach ($m in [regex]::Matches($html, '<tr id="([0-9a-f\-]{36})_R\d+"[\s\S]*?</tr>')) {
        $row = $m.Value; $id = $m.Groups[1].Value
        $title = [regex]::Match($row, '_link[''"][^>]*>\s*([^<]+?)\s*</a>').Groups[1].Value
        $prod  = [regex]::Match($row, '_C2_R\d+">\s*([^<]*?)\s*</td>').Groups[1].Value
        $date  = [regex]::Match($row, '_C4_R\d+">\s*([^<]*?)\s*</td>').Groups[1].Value
        [pscustomobject]@{
            Id = $id; Title = [Net.WebUtility]::HtmlDecode($title); Products = $prod
            Date = [datetime]::Parse($date, $us)
            KB = [regex]::Match($title, 'KB\d+').Value
        }
    }
}
function Get-CatalogUrls([string]$UpdateId) {
    $json = '[{"size":0,"languages":"","uidInfo":"' + $UpdateId + '","updateID":"' + $UpdateId + '"}]'
    $body = 'updateIDs=' + [uri]::EscapeDataString($json)
    $html = (Invoke-WebRequest -Uri 'https://www.catalog.update.microsoft.com/DownloadDialog.aspx' -Method Post `
             -ContentType 'application/x-www-form-urlencoded' -Body $body -UseBasicParsing).Content
    [regex]::Matches($html, "\.url\s*=\s*'([^']+)'") | ForEach-Object { $_.Groups[1].Value }
}
function Find-LatestPackages {
    $rules = [ordered]@{
        LCU     = { $_.Title -match '^\d{4}-\d{2} Cumulative Update for Microsoft server operating system version 21H2 for x64-based Systems \(KB\d+\)$' }
        SafeOS  = { $_.Title -match 'Dynamic Update for Microsoft server operating system version 21H2 for x64' -and $_.Products -match 'Safe OS' }
        SetupDU = { $_.Title -match 'Dynamic Update for Microsoft server operating system version 21H2 for x64' -and $_.Products -notmatch 'Safe OS' }
        DotNet  = { $_.Title -match 'Cumulative Update for \.NET Framework 3\.5 and 4\.8 for Microsoft server operating system version 21H2 for x64' }
    }
    $found = [ordered]@{}
    for ($back = 0; $back -lt 6 -and $found.Count -lt $rules.Count; $back++) {
        $ym = (Get-Date).AddMonths(-$back).ToString('yyyy-MM')
        $rows = @(Search-Catalog "$ym Microsoft server operating system version 21H2")
        foreach ($k in $rules.Keys) {
            if ($found.Contains($k)) { continue }
            $hit = $rows | Where-Object $rules[$k] | Sort-Object Date -Descending | Select-Object -First 1
            if ($hit) {
                $urls = @(Get-CatalogUrls $hit.Id)
                if ($urls.Count -ne 1) { throw "Expected one file for $($hit.KB), catalog returned $($urls.Count)." }
                $found[$k] = @{ KB = $hit.KB; Title = $hit.Title; Url = $urls[0] }
            }
        }
    }
    foreach ($k in $rules.Keys) { if (-not $found.Contains($k)) { throw "Catalog lookup found no package for $k." } }
    $found
}

function Get-Package([hashtable]$Pkg, [string]$Folder) {
    $name = [IO.Path]::GetFileName(([uri]$Pkg.Url).AbsolutePath)
    $dest = Join-Path $Folder $name
    $sha1 = [regex]::Match($name, '_([0-9a-f]{40})\.(msu|cab)$').Groups[1].Value
    if (-not (Test-Path -LiteralPath $dest)) {
        Write-Note "Downloading $name"
        try   { Start-BitsTransfer -Source $Pkg.Url -Destination $dest -ErrorAction Stop }
        catch { Invoke-WebRequest -Uri $Pkg.Url -OutFile $dest -UseBasicParsing }
    }
    if ($sha1) {
        $actual = (Get-FileHash -LiteralPath $dest -Algorithm SHA1).Hash.ToLower()
        if ($actual -ne $sha1) { Remove-Item -LiteralPath $dest -Force; throw "SHA1 mismatch for $name (got $actual)." }
    }
    $dest
}

# ---------------------------------------------------------------------------------------------
# Servicing helpers
# ---------------------------------------------------------------------------------------------
function Get-UBR([string]$Wim, [int]$Index) {
    [int](Get-WindowsImage -ImagePath $Wim -Index $Index).SPBuild
}
function Add-Pkg([string]$Mount, [string]$Package, [string]$Label, [switch]$IgnoreCombinedLcu7E) {
    Write-Note "  + $(Split-Path $Package -Leaf) -> $Label"
    try {
        Add-WindowsPackage -Path $Mount -PackagePath $Package -LogPath (Join-Path $LogDir 'dism.log') -ErrorAction Stop | Out-Null
    } catch {
        # Known, documented and safe to ignore for combined SSU+LCU packages in WinPE / WinRE.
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
    if ($LASTEXITCODE -eq -2146498554) {   # 0x800F0806 CBS_E_PENDING
        Write-Warning "Cleanup deferred on $Label (pending operations need first boot)."
    } elseif ($LASTEXITCODE -ne 0) { throw "Component cleanup failed on $Label (exit $LASTEXITCODE)." }
}
function Clear-StaleMounts {
    Get-WindowsImage -Mounted -ErrorAction SilentlyContinue |
        Where-Object { $_.Path -like "$WorkDir*" } |
        ForEach-Object { Write-Warning "Discarding stale mount $($_.Path)"; Dismount-WindowsImage -Path $_.Path -Discard | Out-Null }
    & dism.exe /Cleanup-Mountpoints | Out-Null
}

# ---------------------------------------------------------------------------------------------
# Pre-flight
# ---------------------------------------------------------------------------------------------
$Oscdimg = @(
    "${env:ProgramFiles(x86)}\Windows Kits\10\Assessment and Deployment Kit\Deployment Tools\amd64\Oscdimg\oscdimg.exe",
    "$env:ProgramFiles\Windows Kits\10\Assessment and Deployment Kit\Deployment Tools\amd64\Oscdimg\oscdimg.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $Oscdimg) {
    throw "oscdimg.exe not found. Install the Windows ADK 'Deployment Tools' feature first (winget install --id Microsoft.WindowsADK), then rerun."
}
if ($WorkDir -match '\s') { throw "-WorkDir must not contain spaces (oscdimg boot arguments can't quote them)." }
$hostBuild = [Environment]::OSVersion.Version.Build
if ($hostBuild -lt 20348) { throw "Run this on Windows 11 / Windows Server 2022 or newer (host build $hostBuild is older than the image)." }

# Mount-DiskImage, oscdimg and DISM all need absolute paths - resolve anything relative now.
$SourceIso = (Resolve-Path -LiteralPath $SourceIso).ProviderPath
$WorkDir   = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($WorkDir)
if (-not $OutputIso) {
    $OutputIso = Join-Path (Split-Path -LiteralPath $SourceIso) ("{0} - Updated {1:yyyy-MM}.iso" -f [IO.Path]::GetFileNameWithoutExtension($SourceIso), (Get-Date))
}
$OutputIso = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputIso)
if (Test-Path -LiteralPath $OutputIso) { throw "Output ISO already exists: $OutputIso - delete or rename it first." }
$drive = (Split-Path -Qualifier $WorkDir).TrimEnd(':')
$free  = (Get-PSDrive $drive).Free / 1GB
if ($free -lt 45) { throw ("{0:N0} GB free on {1}: - at least 45 GB is needed for -WorkDir." -f $free, $drive) }

$MediaDir = Join-Path $WorkDir 'media'
$PkgDir   = Join-Path $WorkDir 'packages'
$TempDir  = Join-Path $WorkDir 'temp'
$LogDir   = Join-Path $WorkDir 'logs'
$MntOS    = Join-Path $WorkDir 'mount\os'
$MntRE    = Join-Path $WorkDir 'mount\re'
$MntPE    = Join-Path $WorkDir 'mount\pe'

Clear-StaleMounts
foreach ($d in $MediaDir, $TempDir) { if (Test-Path $d) { Remove-Item $d -Recurse -Force } }
foreach ($d in $MediaDir, $PkgDir, $TempDir, $LogDir, $MntOS, $MntRE, $MntPE) { New-Item -ItemType Directory -Path $d -Force | Out-Null }

Start-Transcript -Path (Join-Path $LogDir ("run-{0:yyyyMMdd-HHmmss}.log" -f (Get-Date))) | Out-Null
$isoMounted = $false
try {
    # -----------------------------------------------------------------------------------------
    Write-Step 'Resolving update packages'
    $Pkgs = $Pinned
    if (-not $UsePinnedUpdates) {
        try {
            $latest = Find-LatestPackages
            $Pkgs = [ordered]@{ Baseline = $Pinned['Baseline'] }
            foreach ($k in $latest.Keys) { $Pkgs[$k] = $latest[$k] }
        }
        catch { Write-Warning "Catalog discovery failed ($($_.Exception.Message)); using the pinned October 2026 list."; $Pkgs = $Pinned }
    }
    $Pkgs.GetEnumerator() | ForEach-Object { Write-Note ("  {0,-8} {1}" -f $_.Key, $_.Value.Title) }

    $File = @{}
    foreach ($k in $Pkgs.Keys) { $File[$k] = Get-Package $Pkgs[$k] $PkgDir }

    $DefenderScript = $null; $DefenderCab = $null
    if (-not $SkipDefender) {
        $zip = Join-Path $PkgDir 'defender-update-kit-x64.zip'
        Write-Note 'Downloading Microsoft Defender update kit for OS images'
        Invoke-WebRequest -Uri $DefenderKitUrl -OutFile $zip -UseBasicParsing
        $kit = Join-Path $TempDir 'defender-kit'
        Expand-Archive -LiteralPath $zip -DestinationPath $kit -Force
        $DefenderScript = (Get-ChildItem $kit -Recurse -Filter 'DefenderUpdateWinImage.ps1' | Select-Object -First 1).FullName
        $DefenderCab    = (Get-ChildItem $kit -Recurse -Filter 'defender-dism-x64.cab'      | Select-Object -First 1).FullName
        $sig = Get-AuthenticodeSignature -LiteralPath $DefenderScript
        if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'Microsoft') {
            Write-Warning 'Defender kit script signature is not a valid Microsoft signature - skipping Defender update.'
            $DefenderScript = $null
        }
    }

    # -----------------------------------------------------------------------------------------
    Write-Step 'Copying original media'
    $img = Mount-DiskImage -ImagePath $SourceIso -PassThru; $isoMounted = $true
    $vol = $img | Get-Volume
    $Label = if ($vol.FileSystemLabel) { $vol.FileSystemLabel } else { 'WS2022_UPDATED' }
    Copy-Item -Path "$($vol.DriveLetter):\*" -Destination $MediaDir -Recurse -Force
    Dismount-DiskImage -ImagePath $SourceIso | Out-Null; $isoMounted = $false
    Get-ChildItem $MediaDir -Recurse -File | Where-Object IsReadOnly | ForEach-Object { $_.IsReadOnly = $false }

    $InstallWim = Join-Path $MediaDir 'sources\install.wim'
    $BootWim    = Join-Path $MediaDir 'sources\boot.wim'

    # -----------------------------------------------------------------------------------------
    # Main OS editions + WinRE (Microsoft steps 1-16)
    # -----------------------------------------------------------------------------------------
    $editions = Get-WindowsImage -ImagePath $InstallWim
    $ServicedRE = @{}    # original winre.wim hash -> serviced winre.wim path

    foreach ($ed in $editions) {
        $i = $ed.ImageIndex
        Write-Step "install.wim index ${i}: $($ed.ImageName)"
        $needBaseline = (Get-UBR $InstallWim $i) -lt $BaselineMinUBR
        Mount-WindowsImage -ImagePath $InstallWim -Index $i -Path $MntOS | Out-Null

        # ---- WinRE: service once per unique winre.wim, independently if editions differ ----
        $reInOS = Join-Path $MntOS 'Windows\System32\Recovery\winre.wim'
        $reHash = (Get-FileHash -LiteralPath $reInOS -Algorithm SHA256).Hash
        if (-not $ServicedRE.ContainsKey($reHash)) {
            Write-Step "  WinRE for index $i"
            $reWork = Join-Path $TempDir "winre-$i.wim"; $reOut = Join-Path $TempDir "winre-$i-serviced.wim"
            Copy-Item -LiteralPath $reInOS -Destination $reWork -Force
            (Get-Item $reWork).Attributes = 'Normal'
            $reNeedBaseline = (Get-UBR $reWork 1) -lt $BaselineMinUBR
            Mount-WindowsImage -ImagePath $reWork -Index 1 -Path $MntRE | Out-Null
            if ($reNeedBaseline) { Add-Pkg $MntRE $File.Baseline 'WinRE (baseline)' -IgnoreCombinedLcu7E }
            Add-Pkg $MntRE $File.LCU    'WinRE (servicing stack via LCU)' -IgnoreCombinedLcu7E   # step 1
            Add-Pkg $MntRE $File.SafeOS 'WinRE (Safe OS DU)'                                      # step 6
            Invoke-Cleanup $MntRE 'WinRE' -Reset -Defer                                            # step 7
            Dismount-WindowsImage -Path $MntRE -Save | Out-Null
            Export-WindowsImage -SourceImagePath $reWork -SourceIndex 1 -DestinationImagePath $reOut | Out-Null  # step 8
            Write-Note "  WinRE now $((Get-WindowsImage -ImagePath $reOut -Index 1).Version)"
            $ServicedRE[$reHash] = $reOut
        } else {
            Write-Note "  WinRE identical to an already-serviced copy - reusing it"
        }
        Copy-Item -LiteralPath $ServicedRE[$reHash] -Destination $reInOS -Force

        # ---- Main OS ----
        if ($needBaseline) { Add-Pkg $MntOS $File.Baseline "index $i (baseline KB5030216)" }
        Add-Pkg $MntOS $File.LCU "index $i (LCU)"                                                # steps 9 + 13
        Invoke-Cleanup $MntOS "index $i" -Reset:$ResetBase                                         # step 14
        if ($EnableNetFx3) {
            Write-Note "  + NetFx3 -> index $i"
            Enable-WindowsOptionalFeature -Path $MntOS -FeatureName NetFx3 -All -LimitAccess `
                -Source (Join-Path $MediaDir 'sources\sxs') -LogPath (Join-Path $LogDir 'dism.log') | Out-Null
        }
        Add-Pkg $MntOS $File.DotNet "index $i (.NET CU)"                                          # step 15
        Dismount-WindowsImage -Path $MntOS -Save | Out-Null
    }

    # ---- Microsoft Defender update for OS installation images (per edition) ----
    if ($DefenderScript) {
        foreach ($ed in $editions) {
            Write-Step "Defender update -> install.wim index $($ed.ImageIndex)"
            $dw = Join-Path $TempDir "defender-$($ed.ImageIndex)"; New-Item -ItemType Directory $dw -Force | Out-Null
            & $DefenderScript -WorkingDirectory $dw -Action AddUpdate -ImagePath $InstallWim -ImageIndex $ed.ImageIndex -Package $DefenderCab
        }
    }

    # ---- Export every edition into a fresh install.wim (step 16) - all indexes kept ----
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
    $peImages = Get-WindowsImage -ImagePath $BootWim
    foreach ($pe in $peImages) {
        $i = $pe.ImageIndex
        Write-Step "boot.wim index ${i}: $($pe.ImageName)"
        $needBaseline = (Get-UBR $BootWim $i) -lt $BaselineMinUBR
        Mount-WindowsImage -ImagePath $BootWim -Index $i -Path $MntPE | Out-Null
        if ($needBaseline) { Add-Pkg $MntPE $File.Baseline "boot.wim $i (baseline)" -IgnoreCombinedLcu7E }
        Add-Pkg $MntPE $File.LCU "boot.wim $i (LCU)" -IgnoreCombinedLcu7E                         # steps 17 + 23
        Invoke-Cleanup $MntPE "boot.wim $i" -Reset -Defer                                          # step 24
        if ($i -eq $peImages[-1].ImageIndex) {
            # Setup image: keep its setup.exe and boot manager so media files match the serviced WinPE
            Copy-Item (Join-Path $MntPE 'sources\setup.exe') $TempDir -Force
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

    Get-ChildItem $MediaDir -Recurse -Force -Filter 'b*.efi' | ForEach-Object {
        if ($_.Name -in 'bootmgfw.efi','bootx64.efi')  { Copy-Item (Join-Path $TempDir 'bootmgfw.efi') $_.FullName -Force; Write-Note "  updated $($_.FullName.Substring($MediaDir.Length))" }
        elseif ($_.Name -eq 'bootmgr.efi')             { Copy-Item (Join-Path $TempDir 'bootmgr.efi')  $_.FullName -Force; Write-Note "  updated $($_.FullName.Substring($MediaDir.Length))" }
    }
    if (Test-Path (Join-Path $TempDir 'boot.stl')) {
        Copy-Item (Join-Path $TempDir 'boot.stl') (Join-Path $MediaDir 'efi\microsoft\boot\boot.stl') -Force
    }

    # -----------------------------------------------------------------------------------------
    Write-Step 'Building ISO'
    $etfs = Join-Path $MediaDir 'boot\etfsboot.com'
    $efis = Join-Path $MediaDir 'efi\microsoft\boot\efisys.bin'
    & $Oscdimg -m -o -u2 -udfver102 "-l$Label" "-bootdata:2#p0,e,b$etfs#pEF,e,b$efis" $MediaDir $OutputIso
    if ($LASTEXITCODE -ne 0) { throw "oscdimg failed (exit $LASTEXITCODE)." }

    # -----------------------------------------------------------------------------------------
    Write-Step 'Verification'
    $report = foreach ($w in 'install.wim','boot.wim') {
        Get-WindowsImage -ImagePath (Join-Path $MediaDir "sources\$w") | ForEach-Object {
            $d = Get-WindowsImage -ImagePath (Join-Path $MediaDir "sources\$w") -Index $_.ImageIndex
            [pscustomobject]@{ File = $w; Index = $_.ImageIndex; Name = $_.ImageName; Version = $d.Version; Build = [int]$d.SPBuild }
        }
    }
    $report | Format-Table -AutoSize | Out-String | Write-Host
    if ($Pkgs['LCU'].KB -eq $Pinned['LCU'].KB) {
        $bad = $report | Where-Object { $_.Build -ne 5761 }
        if ($bad) { Write-Warning "Some images are not at 20348.5761 - check the log." } else { Write-Host "All images at 20348.5761 (KB5126655)." -ForegroundColor Green }
    } else {
        Write-Host "Expected build for $($Pkgs['LCU'].KB): see its KB article; the Build column above should match it on every row."
    }
    Write-Host "`nNew ISO: $OutputIso" -ForegroundColor Green
    Write-Host "Logs:    $LogDir"
}
catch {
    Write-Host "`nFAILED: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Discarding any mounted images. The original ISO is untouched." -ForegroundColor Red
    foreach ($m in $MntOS, $MntRE, $MntPE) {
        if (Get-WindowsImage -Mounted | Where-Object Path -eq $m) { Dismount-WindowsImage -Path $m -Discard | Out-Null }
    }
    throw
}
finally {
    if ($isoMounted) { Dismount-DiskImage -ImagePath $SourceIso -ErrorAction SilentlyContinue | Out-Null }
    Stop-Transcript | Out-Null
}
