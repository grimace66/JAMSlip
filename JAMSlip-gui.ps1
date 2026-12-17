#Requires -Version 5.1
<#
.SYNOPSIS
    JAMSlip - slipstreams the newest updates into Windows Server 2022, Windows Server 2025 and
    Windows 11 (22H2 / 23H2 / 24H2 / 25H2 / 26H2) installation ISOs. Everything is in this one file.

.DESCRIPTION
    Run it with no parameters to open the GUI (it asks for administrator rights itself):
        right-click JAMSlip-gui.ps1 > Run with PowerShell
        or:  powershell -ExecutionPolicy Bypass -File .\JAMSlip-gui.ps1

    Run it with -SourceIso to use it from the command line (elevated PowerShell).
    The GUI runs this same file with -SourceIso/-PlanOnly/... in a hidden child process for each job.

    What it does: detects the OS of the ISO; looks up the newest cumulative, Safe OS, Setup and .NET
    updates on the Microsoft Update Catalog; services every kept edition, its WinRE and both boot.wim
    images separately (order per Microsoft Learn "Update Windows installation media with Dynamic
    Update"); optionally removes editions; adds the Defender update for images; builds a standard ISO
    and/or a "Windows UEFI CA 2023" ISO with Microsoft's Make2023BootableMedia.ps1 (KB5053484), which
    is embedded at the end of this file. The original ISO is never changed.

    Windows 11 22H2 and 23H2 share one servicing branch, which reached end of servicing on
    2026-11-10: their media get that branch's final (November 2026) updates, with a warning.

    On start the GUI checks for the Windows Assessment and Deployment Kit (ADK, needed for oscdimg.exe)
    and offers to install it (winget package Microsoft.WindowsADK).

    The GUI's Help button shows the full user guide (also in $HelpText near the end of this file).

.PARAMETER SourceIso
    Original ISO (command-line mode). Mounted read-only; never modified.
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
    Stop unless the ISO is this OS (WS2022, WS2025, Win11 = any supported Windows 11 version).
.PARAMETER PlanOnly
    Only write the update plan to -PlanPath: OS, build, editions and exact packages (nothing serviced).
.PARAMETER PlanPath
    With -PlanOnly: where to write the plan. Otherwise: apply exactly the packages in this plan.
.PARAMETER UsePinnedUpdates
    Use the package list built into this file instead of looking up the newest on the catalog.
.PARAMETER Make2023ScriptPath
    Use this copy of Make2023BootableMedia.ps1 instead of the latest from Microsoft / the embedded one.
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
    Discard any images left mounted under -WorkDir and dismount the ISO (used after Cancel).
.PARAMETER InstallAdk
    Install the Windows ADK (winget Microsoft.WindowsADK; Microsoft's adksetup.exe if winget is missing).

.EXAMPLE
    .\JAMSlip-gui.ps1
    Opens the GUI.
.EXAMPLE
    .\JAMSlip-gui.ps1 -SourceIso D:\ISO\Server2022.iso
.EXAMPLE
    .\JAMSlip-gui.ps1 -SourceIso D:\ISO\Win11_25H2.iso -KeepEditions 6 -BootMedia PCA2023 -ExpectedOs Win11

.NOTES
    Embedded third-party file: Microsoft's Make2023BootableMedia.ps1 v1.4 (Microsoft-signed, from
    https://go.microsoft.com/fwlink/?linkid=2312820), (c) Microsoft Corporation, BSD-2-Clause-Patent
    license - see the license text next to the embedded data at the end of this file.
#>
[CmdletBinding()]
param(
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$SourceIso,
    [string]$OutputIso,
    [string]$OutputDir,
    [string]$WorkDir = 'C:\JAMSlip',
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
    [switch]$CleanupOnly,
    [switch]$InstallAdk
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'      # Invoke-WebRequest is many times faster without the progress bar
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$AppName  = 'JAMSlip'
$SelfPath = $PSCommandPath                       # this file: the GUI starts it again for each job

#region ---- Shared helpers: work folder security, argument quoting, oscdimg -------------------
# Why the work folder is locked down: this tool runs elevated and executes or installs files from
# that folder (update packages, Make2023BootableMedia.ps1, the Defender kit script, the GUI's plan
# files). A folder created under C:\ inherits "Authenticated Users: Modify", which would let any
# non-admin program swap those files between download and use.

# Well-known SIDs (language independent - account names differ on non-English Windows).
$script:SidAdministrators = 'S-1-5-32-544'
$script:SidSystem         = 'S-1-5-18'
$script:SidUsers          = 'S-1-5-32-545'

# File that marks a folder as ours, so the ACL reset is never applied to an unrelated folder.
# (.windowsmediarefresh = marker written by earlier versions of this tool.)
$script:MarkerName    = '.jamslip'
$script:LegacyMarkers = @('.windowsmediarefresh')
# Sub-items a work folder created by earlier versions may contain before it gets a marker.
$script:KnownItems    = @('gui', 'logs', 'media', 'mount', 'packages', 'temp', 'pca2023', 'pca2023-output.iso', '.jamslip', '.windowsmediarefresh')

function Find-Oscdimg {
    <#
    .SYNOPSIS  Returns the full path of oscdimg.exe from the Windows ADK, or $null.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param()
    $relative = 'Windows Kits\10\Assessment and Deployment Kit\Deployment Tools\amd64\Oscdimg\oscdimg.exe'
    foreach ($root in @(${env:ProgramFiles(x86)}, $env:ProgramFiles)) {
        if (-not $root) { continue }
        $candidate = Join-Path $root $relative
        if (Test-Path -LiteralPath $candidate -PathType Leaf) { return $candidate }
    }
    $null
}

function ConvertTo-ProcessArgument {
    <#
    .SYNOPSIS  Quotes one argument for a Windows command line (CommandLineToArgvW rules).
    .NOTES     Double quotes are rejected outright: no path or value this tool passes needs one,
               and refusing them removes any chance of argument injection.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Value)
    if ($Value.Contains('"')) { throw "Argument contains a double quote, which is not allowed: $Value" }
    if ($Value.Length -gt 0 -and $Value -notmatch '\s') { return $Value }
    # Backslashes right before the closing quote must be doubled or they would escape it.
    '"' + ($Value -replace '(\\+)$', '$1$1') + '"'
}

function Join-ProcessArgument {
    <#
    .SYNOPSIS  Builds a command-line string from separate arguments, quoting each as needed.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory)][AllowEmptyCollection()][string[]]$Argument)
    (@($Argument) | ForEach-Object { ConvertTo-ProcessArgument -Value $_ }) -join ' '
}

function Find-ReparsePoint {
    <#
    .SYNOPSIS  Returns the first junction/symlink/mount point found under -Path, or $null.
    .NOTES     Walks the tree itself and never descends into a reparse point, so a planted
               junction can't redirect the scan (Get-ChildItem -Recurse in Windows PowerShell
               5.1 follows junctions).
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Container)) { return $null }
    $stack = New-Object System.Collections.Stack
    $stack.Push($Path)
    while ($stack.Count -gt 0) {
        $dir = [string]$stack.Pop()
        foreach ($entry in [IO.Directory]::EnumerateFileSystemEntries($dir)) {
            $attributes = [IO.File]::GetAttributes($entry)
            if ($attributes -band [IO.FileAttributes]::ReparsePoint) { return $entry }
            if ($attributes -band [IO.FileAttributes]::Directory)    { $stack.Push($entry) }
        }
    }
    $null
}

function Test-IsDriveRoot([string]$Path) {
    [IO.Path]::GetPathRoot($Path).TrimEnd('\') -ieq $Path.TrimEnd('\')
}

function Initialize-WorkDirectory {
    <#
    .SYNOPSIS
        Creates the work folder if needed and restricts it to Administrators and SYSTEM
        (Users get read-only access so logs can still be opened from Explorer).

    .PARAMETER Path
        Absolute path on a local NTFS drive, no spaces, not a drive root.

    .PARAMETER ResetChildren
        Also take ownership of everything already inside and reset it to inherit the new ACL
        (removes explicit permissions anyone may have added). Refuses to continue if a
        junction or symbolic link is found inside. The engine does this at the start of a run,
        after stale image mounts have been discarded.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [switch]$ResetChildren
    )

    # ---- validate the location ----
    if ($Path -match '\s')                    { throw "The work folder must not contain spaces: $Path" }
    if ($Path -match '[\[\]\*\?"<>|]')         { throw "The work folder must not contain [ ] * ? or other special characters: $Path" }
    if ($Path -notmatch '^[A-Za-z]:\\[^\\]')  { throw "The work folder must be a folder on a local drive (for example C:\WinMediaRefresh): $Path" }
    if (Test-IsDriveRoot $Path)               { throw "The work folder can't be the root of a drive: $Path" }
    $target = $Path.TrimEnd('\')
    foreach ($folder in @($env:SystemRoot, $env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:ProgramData, $env:USERPROFILE) | Where-Object { $_ }) {
        if ($target -ieq $folder.TrimEnd('\')) { throw "Choose a dedicated work folder, not $folder itself." }
    }
    foreach ($folder in @($env:SystemRoot, $env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { $_ }) {
        if ($target.StartsWith($folder.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase)) { throw "The work folder can't be inside $folder." }
    }
    $driveLetter = $Path.Substring(0, 1)
    $volume = Get-Volume -DriveLetter $driveLetter -ErrorAction SilentlyContinue
    if ($volume -and $volume.FileSystem -ne 'NTFS') { throw "The work folder must be on an NTFS drive ($($driveLetter): is $($volume.FileSystem))." }

    # ---- create, or confirm an existing folder is ours ----
    $marker = Join-Path $Path $script:MarkerName
    if (Test-Path -LiteralPath $Path) {
        $item = Get-Item -LiteralPath $Path -Force
        if (-not $item.PSIsContainer) { throw "The work folder path is a file: $Path" }
        if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw "The work folder is a junction or symbolic link - refusing to use it: $Path" }
        $hasMarker = @(@($script:MarkerName) + $script:LegacyMarkers | Where-Object { Test-Path -LiteralPath (Join-Path $Path $_) }).Count -gt 0
        if (-not $hasMarker) {
            $unknown = @(Get-ChildItem -LiteralPath $Path -Force | Where-Object { $script:KnownItems -notcontains $_.Name })
            if ($unknown.Count -gt 0) {
                throw "The folder $Path already contains other files ($($unknown[0].Name), ...). Choose an empty or new work folder."
            }
        }
    } else {
        New-Item -ItemType Directory -Path $Path -Force | Out-Null
    }

    # ---- lock down the folder itself ----
    $inherit = [Security.AccessControl.InheritanceFlags]'ContainerInherit, ObjectInherit'
    $none    = [Security.AccessControl.PropagationFlags]::None
    $acl = Get-Acl -LiteralPath $Path
    $acl.SetAccessRuleProtection($true, $false)        # stop inheriting from the parent (drops C:\'s "Authenticated Users: Modify")
    foreach ($existing in @($acl.GetAccessRules($true, $false, [Security.Principal.SecurityIdentifier]))) {
        [void]$acl.RemoveAccessRuleSpecific($existing)  # and drop any explicit entries someone else added
    }
    foreach ($entry in @(@($script:SidAdministrators, 'FullControl'), @($script:SidSystem, 'FullControl'), @($script:SidUsers, 'ReadAndExecute'))) {
        $sid = New-Object Security.Principal.SecurityIdentifier($entry[0])
        $rule = New-Object Security.AccessControl.FileSystemAccessRule($sid, [Security.AccessControl.FileSystemRights]$entry[1], $inherit, $none, 'Allow')
        $acl.AddAccessRule($rule)
    }
    $acl.SetOwner((New-Object Security.Principal.SecurityIdentifier($script:SidAdministrators)))
    Set-Acl -LiteralPath $Path -AclObject $acl
    if (-not (Test-Path -LiteralPath $marker)) {
        Set-Content -LiteralPath $marker -Value 'Work folder of JAMSlip. Only administrators can change its contents.' -Encoding ASCII
    }

    # ---- optionally make everything inside inherit only that ACL ----
    if ($ResetChildren) {
        $link = Find-ReparsePoint -Path $Path
        if ($link) { throw "Found a junction or symbolic link inside the work folder - refusing to continue: $link" }
        $icacls = Join-Path $env:SystemRoot 'System32\icacls.exe'
        foreach ($icArgs in @(@($Path, '/setowner', "*$($script:SidAdministrators)", '/T', '/C', '/Q'),
                              @("$Path\*", '/reset', '/T', '/C', '/Q'))) {
            $outFile = [IO.Path]::GetTempFileName(); $errFile = [IO.Path]::GetTempFileName()
            try {
                $p = Start-Process -FilePath $icacls -ArgumentList (Join-ProcessArgument $icArgs) -NoNewWindow -Wait -PassThru `
                                   -RedirectStandardOutput $outFile -RedirectStandardError $errFile
                if ($p.ExitCode -ne 0) {
                    $detail = (Get-Content -LiteralPath $errFile, $outFile -ErrorAction SilentlyContinue | Select-Object -First 3) -join ' '
                    throw "icacls $($icArgs[1]) failed on $Path (exit $($p.ExitCode)): $detail"
                }
            } finally { Remove-Item -LiteralPath $outFile, $errFile -Force -ErrorAction SilentlyContinue }
        }
    }
}

#endregion

#region ==== ENGINE (command-line mode; the GUI runs it in a child process) ====================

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
# built-in package list (verified on the Microsoft Update Catalog 2026-10-29; Windows 11 22H2/23H2
# on 2026-12-17) used with -UsePinnedUpdates or when the catalog can't be reached.
# Optional profile fields:
#   UbrBuilds         builds that share the branch's UBRs (KB articles and titles may name either)
#   LastCatalogMonth  branch past its end of servicing: the catalog lookup searches back from this
#                     month instead of today, so it keeps finding the final packages
#   EndOfServicing / Notice   shown as a warning and written to the plan
#   PinnedMonth       month of the built-in list (default 'October 2026')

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
            if ($Version -in '22H2', '23H2') {
                # 22H2 (build 22621) and 23H2 (22631 = 22621 + an enablement package) share one servicing
                # branch: same packages, same UBRs. Since 22H2 left servicing, catalog titles name only
                # 23H2. The branch's last updates are from November 2026 (23H2 Enterprise/Education end
                # of servicing, 2026-11-10); there is no November Setup DU or .NET update, so October's
                # are the newest (Microsoft Learn: use the most recent published version of each).
                $name = 'Windows 11,? [Vv]ersion 23H2'
                $end  = @{ '22H2' = @('2025-10-14', '2024-10-08'); '23H2' = @('2026-11-10', '2025-11-11') }[$Version]
                return @{
                    Os = 'Win11'; Label = "Windows 11, version $Version"; Build = @{ '22H2' = 22621; '23H2' = 22631 }[$Version]
                    UbrBuilds = @(22621, 22631); MinHostBuild = 22621
                    Query = '{0} Windows 11 Version 23H2'
                    Rules = [ordered]@{
                        LCU     = New-TitleRule "^\d{4}-\d{2} Cumulative Update for $name for x64-based Systems \(KB\d+\)"
                        SafeOS  = New-TitleRule "^\d{4}-\d{2} Safe OS Dynamic Update for $name for x64"
                        SetupDU = New-TitleRule "^\d{4}-\d{2} Setup Dynamic Update for $name for x64"
                        DotNet  = New-TitleRule "^\d{4}-\d{2} Cumulative Update for \.NET Framework 3\.5 and 4\.8\.1 for $name for x64"
                    }
                    Baseline = $null
                    KnownUBR = @{ KB5131087 = 7711; KB5136483 = 7714 }
                    LastCatalogMonth = [datetime]'2026-11-01'
                    EndOfServicing   = [datetime]$end[0]
                    Notice = ("Windows 11, version $Version reached end of servicing on {0} (Enterprise/Education; Home/Pro on {1}). " +
                              'It gets the final updates of the 22H2/23H2 branch (November 2026) - no newer updates will come. ' +
                              'Consider Windows 11 25H2 or later media.') -f $end[0], $end[1]
                    PinnedMonth = 'November 2026'
                    Pinned = [ordered]@{
                        LCU     = @{ KB = 'KB5136483'; Title = '2026-11 Cumulative Update for Windows 11, version 23H2 for x64-based Systems (KB5136483)'
                                     Urls = @("$CDN/2c9f6072-741f-458b-9656-ce6cbc1ea071/public/windows11.0-kb5136483-x64_ba42710f193f68ab43a4647e96edff6c1bab9e98.msu") }
                        SafeOS  = @{ KB = 'KB5131097'; Title = '2026-11 Safe OS Dynamic Update for Windows 11, version 23H2 for x64-based Systems (KB5131097)'
                                     Urls = @("$CDN/09c3606f-1c3b-47e7-a827-00df0adf95f0/public/windows11.0-kb5131097-x64_d273de729b6b52e3f4c12b9fc2799362683e4f06.cab") }
                        SetupDU = @{ KB = 'KB5127363'; Title = '2026-10 Setup Dynamic Update for Windows 11, version 23H2 for x64-based Systems (KB5127363)'
                                     Urls = @("$CDN/9cbbaca1-ed50-430e-8402-f6a78a5ce222/public/windows11.0-kb5127363-x64_9095568aab857f551a16923da94185f419d355a7.cab") }
                        DotNet  = @{ KB = 'KB5127692'; Title = '2026-10 Cumulative Update for .NET Framework 3.5 and 4.8.1 for Windows 11, version 23H2 for x64 (KB5127692)'
                                     Urls = @("$CDN/7975e95d-2cd3-4091-96a9-a9650f725766/public/windows11.0-kb5127692-x64-ndp481_c8f38afceaa8bb906249ea88e6a1200049572fd3.msu") }
                    }
                }
            }
            if ($Version -notin '24H2', '25H2', '26H2') { throw "Unsupported Windows 11 version '$Version' (supported: 22H2, 23H2, 24H2, 25H2, 26H2)." }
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
    $supported = 'JAMSlip supports Windows Server 2022 / 2025 and Windows 11 22H2 / 23H2 / 24H2 / 25H2 / 26H2'
    $why = ''
    if ($info.InstallationType -like 'Server*') {
        switch ($build) {
            20348   { return (Get-OsProfile -Os 'WS2022') }
            26100   { return (Get-OsProfile -Os 'WS2025') }
            14393   { $what = 'Windows Server 2016' }
            17763   { $what = 'Windows Server 2019' }
            25398   { $what = 'Windows Server, version 23H2' }
            default { $what = 'This Windows Server version' }
        }
        throw "$what (build $build) isn't supported. $supported."
    }
    switch ($build) {
        22621   { return (Get-OsProfile -Os 'Win11' -Version '22H2') }
        22631   { return (Get-OsProfile -Os 'Win11' -Version '23H2') }
        26100   { return (Get-OsProfile -Os 'Win11' -Version '24H2') }
        26200   { return (Get-OsProfile -Os 'Win11' -Version '25H2') }
        26300   { return (Get-OsProfile -Os 'Win11' -Version '26H2') }
        22000   { $what = 'Windows 11, version 21H2'; $why = ' - it reached end of servicing on 2024-10-08' }
        28000   { $what = 'Windows 11, version 26H1' }
        { $_ -ge 10240 -and $_ -le 19045 } { $what = 'Windows 10' }
        default { $what = 'This Windows version' }
    }
    throw "$what (build $build) isn't supported$why. $supported."
}

function Get-PinnedListName([hashtable]$OsProfile) {
    # How the built-in package list is named in the log and the plan.
    $month = if ($OsProfile.PinnedMonth) { $OsProfile.PinnedMonth } else { 'October 2026' }
    "built-in list ($month)"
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
    <#
    .SYNOPSIS  Searches the last four months and returns the newest package for each rule of the profile.
    .PARAMETER Today
        Date the search counts back from (default: now). A branch past its end of servicing counts
        back from its LastCatalogMonth instead, so its final packages are still found years later.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$OsProfile, [datetime]$Today = (Get-Date))
    $anchor = $Today
    if ($OsProfile.LastCatalogMonth -and $OsProfile.LastCatalogMonth -lt $anchor) { $anchor = $OsProfile.LastCatalogMonth }
    $rows = New-Object System.Collections.ArrayList
    $seen = @{}
    for ($monthsBack = 0; $monthsBack -lt 4; $monthsBack++) {
        $query = $OsProfile.Query -f $anchor.AddMonths(-$monthsBack).ToString('yyyy-MM', [Globalization.CultureInfo]::InvariantCulture)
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
    .PARAMETER Build
        The build(s) of the branch: any of them may appear (e.g. "OS Builds 22621.6060 and 22631.6060").
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$KB, [Parameter(Mandatory)][int[]]$Build)
    try {
        $number = $KB -replace '^KB', ''
        $html  = (Invoke-WebRequest -Uri ($KbArticleUrl -f $number) -UseBasicParsing -TimeoutSec 30).Content
        $title = [regex]::Match($html, '<title>([^<]+)</title>', 'IgnoreCase').Groups[1].Value
        if ($title -match [regex]::Escape($KB) -and $title -match "\b(?:$($Build -join '|'))\.(\d+)\b") { return [int]$Matches[1] }
    } catch { Write-Note "  (couldn't read the $KB article: $($_.Exception.Message))" }
    $null
}

function Get-TargetUBR {
    <# .SYNOPSIS  The build revision (UBR) images will have after the cumulative update; $null if unknown. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$OsProfile, [Parameter(Mandatory)]$Packages)
    $lcu = $Packages['LCU']
    if ($OsProfile.KnownUBR.ContainsKey($lcu.KB)) { return [int]$OsProfile.KnownUBR[$lcu.KB] }
    $builds = if ($OsProfile.UbrBuilds) { @($OsProfile.UbrBuilds) } else { @($OsProfile.Build) }   # UBRs are shared across a branch's builds
    $m = [regex]::Match($lcu.Title, "\((?:$($builds -join '|'))\.(\d+)\)\s*$")
    if ($m.Success) { return [int]$m.Groups[1].Value }
    Get-KbArticleUBR -KB $lcu.KB -Build $builds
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
        folder: the latest from Microsoft, else the copy embedded in this file (or -Make2023ScriptPath).
        Every candidate must carry a valid Microsoft signature.
    #>
    [CmdletBinding()]
    param()
    New-Item -ItemType Directory -Path $Paths.Packages, $Paths.Temp -Force | Out-Null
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
        $candidates += (Save-EmbeddedMake2023Script)            # copy embedded in this file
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
    Write-NativeLog -LogName 'make2023'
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
    if ($osProfile.Notice) { Write-Warning $osProfile.Notice }

    $source = 'Microsoft Update Catalog'
    $pinnedName = Get-PinnedListName $osProfile
    if ($UsePinnedUpdates) { $packages = $osProfile.Pinned; $source = $pinnedName }
    else {
        try { $packages = Find-LatestPackages -OsProfile $osProfile }
        catch {
            Write-Warning "Catalog lookup failed ($($_.Exception.Message)); using the $pinnedName."
            $packages = $osProfile.Pinned; $source = $pinnedName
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
        EndOfServicing = $(if ($osProfile.EndOfServicing) { $osProfile.EndOfServicing.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture) } else { $null })
        Notice = $osProfile.Notice                       # end-of-servicing warning, $null for supported versions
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
    catch { Write-Warning "Catalog lookup failed ($($_.Exception.Message)); using the $(Get-PinnedListName $OsProfile)."; return $OsProfile.Pinned }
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
        if ($ExpectedOs -and $osProfile.Os -ne $ExpectedOs) { throw "This ISO is $($osProfile.Label), not $ExpectedOs (-ExpectedOs)." }
        if ($osProfile.Notice) { Write-Warning $osProfile.Notice }
        $hostBuild = Get-HostBuild
        if ($serviceImages -and $hostBuild -lt $osProfile.MinHostBuild) {
            $hostHint = if ($osProfile.MinHostBuild -ge 26100) { 'Windows 11 24H2 or later, or Windows Server 2025' } elseif ($osProfile.MinHostBuild -ge 22621) { 'Windows 11 22H2 or later' } else { 'Windows 11 or Windows Server 2022 or later' }
            throw "Servicing $($osProfile.Label) needs Windows build $($osProfile.MinHostBuild) or newer on this PC (it is $hostBuild) - e.g. $hostHint."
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

#region ---- Windows ADK (provides oscdimg.exe) ----------------------------------------------------

$AdkWingetId = 'Microsoft.WindowsADK'
$AdkSetupUrl = 'https://go.microsoft.com/fwlink/?linkid=2289980'   # ADK 10.1.26100.9457 (Sept 2026) - only used without winget
$AdkInfoUrl  = 'https://learn.microsoft.com/windows-hardware/get-started/adk-install'

function Test-AdkInstalled {
    <# .SYNOPSIS  $true if a Windows 10/11 ADK is registered on this PC (with or without Deployment Tools). #>
    $key = Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows Kits\Installed Roots' -Name KitsRoot10 -ErrorAction SilentlyContinue
    [bool]($key -and $key.KitsRoot10 -and (Test-Path -LiteralPath (Join-Path $key.KitsRoot10 'Assessment and Deployment Kit')))
}

function Find-Winget {
    <# .SYNOPSIS  Full path of winget.exe, or $null (it is often missing on Windows Server). #>
    $cmd = Get-Command -Name 'winget.exe' -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($cmd) { $cmd.Source } else { $null }
}

function Write-NativeLog {
    <# .SYNOPSIS  Copies the readable lines of a tool's out/err logs into the progress output (drops progress bars). #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$LogName)
    foreach ($suffix in 'out', 'err') {
        $file = Join-Path $Paths.Logs "$LogName.$suffix.log"
        if (-not (Test-Path -LiteralPath $file)) { continue }
        foreach ($line in ([IO.File]::ReadAllText($file) -split "[`r`n]+")) {
            $clean = $line.Trim()
            if ($clean -match '[A-Za-z]' -and $clean -notmatch '[\u2580-\u259F]|% complete') { Write-Note "    $clean" }
        }
    }
}

function Install-WindowsAdk {
    <#
    .SYNOPSIS
        -InstallAdk: installs the full Windows ADK - with winget (package Microsoft.WindowsADK) when
        available, otherwise with Microsoft's adksetup.exe after checking its Microsoft signature.
    #>
    [CmdletBinding()]
    param()
    if (Find-Oscdimg) { Write-Step "The Windows ADK Deployment Tools are already installed: $(Find-Oscdimg)"; return }
    $winget = Find-Winget
    if ($winget) {
        Write-Step "Installing the Windows ADK with winget ($AdkWingetId) - downloads 1-2 GB, usually 5-15 minutes..."
        $code = Invoke-NativeTool -FilePath $winget -LogName 'adk-winget' -ArgumentList @(
            'install', '--id', $AdkWingetId, '--exact', '--silent', '--source', 'winget',
            '--accept-package-agreements', '--accept-source-agreements', '--disable-interactivity')
        Write-NativeLog -LogName 'adk-winget'
    } else {
        Write-Step 'winget is not available - downloading the ADK installer from Microsoft'
        $dir = Join-Path $Paths.Temp 'adk'
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        $setup = Join-Path $dir 'adksetup.exe'
        Invoke-WebRequest -Uri $AdkSetupUrl -OutFile $setup -UseBasicParsing -TimeoutSec 600
        [void](Test-MicrosoftSignature -Path $setup -Required)
        Write-Step 'Running adksetup.exe /quiet (all default features) - usually 5-15 minutes...'
        $code = Invoke-NativeTool -FilePath $setup -LogName 'adk-setup' -ArgumentList @(
            '/quiet', '/norestart', '/ceip', 'off', '/log', (Join-Path $Paths.Logs 'adksetup.log'))
    }
    Write-Note "  installer exit code: $code"
    if (-not (Find-Oscdimg)) { throw "The ADK installation did not provide oscdimg.exe (exit code $code) - see the adk-* logs in $($Paths.Logs)." }
    Write-Step "Windows ADK installed - oscdimg.exe: $(Find-Oscdimg)"
}

#endregion

#endregion ==== ENGINE ====

#region ---- Command-line entry ---------------------------------------------------------------

function Assert-Administrator {
    <# .SYNOPSIS  Command-line mode needs an elevated PowerShell (DISM and image mounting require it). #>
    $principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
    if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        throw "$AppName must run in an elevated PowerShell (Run as administrator) for command-line use."
    }
}

function Invoke-Main {
    <# .SYNOPSIS  Runs the mode selected by the parameters: -InstallAdk, -CleanupOnly, -PlanOnly or a full run. #>
    Assert-Administrator
    $script:WorkDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($WorkDir).TrimEnd('\')
    Initialize-Path
    Initialize-WorkDirectory -Path $WorkDir                        # create + restrict to administrators
    New-Item -ItemType Directory -Path $Paths.Logs -Force | Out-Null
    if ($InstallAdk) { Install-WindowsAdk; return }
    $script:SourceIso = (Resolve-Path -LiteralPath $SourceIso).ProviderPath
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

#endregion

#region ==== GUI (default when run without parameters) ============================================

function Show-JAMSlipGui {
    <#
    .SYNOPSIS  The JAMSlip window. Every job runs this same file in engine mode in a hidden child
               process (so the window stays responsive); the engine appends progress to a UI log
               that a timer reads into the Log tab. One job runs at a time.
    #>
    #region ---- Startup: elevation ---------------------------------------------------------------

    # DISM, image mounting and Make2023BootableMedia.ps1 all need administrator rights.
    $principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
    if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        try {
            Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -Verb RunAs `
                -ArgumentList "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File `"$SelfPath`""
        } catch {
            Add-Type -AssemblyName System.Windows.Forms
            [void][System.Windows.Forms.MessageBox]::Show("$AppName needs administrator rights to service images.", $AppName, 'OK', 'Warning')
        }
        return
    }

    Add-Type -AssemblyName System.Windows.Forms, System.Drawing
    # System DPI awareness (before any window exists): crisp text on a high-DPI display; the layout scales itself.
    try {
        if (-not ('JAMSlip.NativeDpi' -as [type])) {
            Add-Type -Namespace JAMSlip -Name NativeDpi -MemberDefinition '[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool SetProcessDPIAware();'
        }
        [void][JAMSlip.NativeDpi]::SetProcessDPIAware()
    } catch { }   # older or unusual hosts: Windows scales the window as a bitmap instead
    # A check box whose text wraps to the width it is given (the standard one only grows wider), and a
    # group box that measures its content at the width it is given (the standard one ignores the width,
    # so wrapped text inside it would be cut off).
    try {
        if (-not ('JAMSlip.AutoGroupBox' -as [type])) {
            Add-Type -ReferencedAssemblies System.Windows.Forms, System.Drawing -TypeDefinition @'
using System; using System.Drawing; using System.Windows.Forms;
namespace JAMSlip {
    public class WrapCheckBox : CheckBox {
        public WrapCheckBox() { CheckAlign = ContentAlignment.TopLeft; TextAlign = ContentAlignment.TopLeft; }
        public override Size GetPreferredSize(Size proposedSize) {
            Size single = base.GetPreferredSize(Size.Empty);
            if (proposedSize.Width <= 1 || proposedSize.Width >= single.Width) { return single; }
            Size line   = TextRenderer.MeasureText(Text, Font);
            int  chrome = Math.Max(0, single.Width - line.Width);
            Size text   = TextRenderer.MeasureText(Text, Font, new Size(Math.Max(1, proposedSize.Width - chrome), int.MaxValue), TextFormatFlags.WordBreak);
            return new Size(proposedSize.Width, Math.Max(single.Height, text.Height + Math.Max(0, single.Height - line.Height)));
        }
    }
    public class AutoGroupBox : GroupBox {
        public override Size GetPreferredSize(Size proposedSize) {
            if (Controls.Count == 0) { return base.GetPreferredSize(proposedSize); }
            Control content = Controls[0];
            Rectangle inside = DisplayRectangle;
            int chromeWidth  = Width - inside.Width + content.Margin.Horizontal;
            int chromeHeight = Height - inside.Height + content.Margin.Vertical;
            bool constrained = proposedSize.Width > 1 && proposedSize.Width < int.MaxValue;
            Size inner = content.GetPreferredSize(new Size(constrained ? Math.Max(1, proposedSize.Width - chromeWidth) : 0, 0));
            return new Size(constrained ? proposedSize.Width : inner.Width + chromeWidth, inner.Height + chromeHeight);
        }
    }
}
'@
        }
    } catch { }   # falls back to the standard check box
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $AppTitle      = $AppName
    $PowerShellExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $SettingsDir   = Join-Path $env:APPDATA $AppName
    $SettingsFile  = Join-Path $SettingsDir 'settings.json'
    $LegacySettingsFile = Join-Path $env:APPDATA 'WindowsMediaRefresh\settings.json'   # earlier versions

    #endregion

    #region ---- Settings (remembered per user in %APPDATA%\JAMSlip) ---------------------------------

    $Settings = [ordered]@{
        WorkDir = 'C:\JAMSlip'; OutputMode = 'Source'; OutputDir = ''
        Standard = $true; Pca2023 = $true; NetFx3 = $false; ResetBase = $false; Defender = $true; LastFolder = ''
    }
    try {
        $settingsSource = @($SettingsFile, $LegacySettingsFile) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
        if ($settingsSource) {
            $saved = Get-Content -LiteralPath $settingsSource -Raw | ConvertFrom-Json
            foreach ($p in $saved.PSObject.Properties) {
                if (-not $Settings.Contains($p.Name)) { continue }
                # keep the type of each default (bool or string) - the file is user-editable
                $Settings[$p.Name] = if ($Settings[$p.Name] -is [bool]) { [bool]$p.Value } else { [string]$p.Value }
            }
        }
    } catch { }   # unreadable settings: start with defaults

    function Save-Settings {
        try {
            $Settings.WorkDir    = $txtWork.Text.Trim()
            $Settings.OutputMode = if ($rbDir.Checked) { 'Folder' } else { 'Source' }
            $Settings.OutputDir  = $txtOut.Text.Trim()
            $Settings.Standard   = $chkStd.Checked
            $Settings.Pca2023    = $chk2023.Checked
            $Settings.NetFx3     = $chkNet.Checked
            $Settings.ResetBase  = $chkReset.Checked
            $Settings.Defender   = $chkDef.Checked
            New-Item -ItemType Directory -Path $SettingsDir -Force | Out-Null
            $Settings | ConvertTo-Json | Set-Content -LiteralPath $SettingsFile -Encoding UTF8
        } catch { }   # settings are a convenience; never fail a job over them
    }

    #endregion

    #region ---- Layout ---------------------------------------------------------------------------------
    # Built from layout panels instead of fixed positions, so the window reflows when it is resized and
    # nothing is clipped at any DPI or text size. The few pixel values go through Px, which scales them
    # with the font's real pixel height (16 px for Segoe UI 9 pt at 100%).

    $font     = New-Object System.Drawing.Font('Segoe UI', 9)
    $fontBold = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $fontMono = New-Object System.Drawing.Font('Consolas', 9)
    $grey     = [System.Drawing.Color]::DimGray
    $UiScale  = [math]::Max(1.0, $font.Height / 16.0)
    function Px([double]$Value) { [int][math]::Round($Value * $UiScale) }
    function New-Padding([double]$Left, [double]$Top, [double]$Right, [double]$Bottom) {
        New-Object System.Windows.Forms.Padding((Px $Left), (Px $Top), (Px $Right), (Px $Bottom))
    }

    function New-Table([string[]]$Columns, [string[]]$Rows) {
        # Columns/Rows: 'AutoSize', 'Percent 50' or 'Absolute 20' (absolute values are scaled).
        $t = New-Object System.Windows.Forms.TableLayoutPanel
        $t.Dock = 'Fill'; $t.Margin = New-Padding 0 0 0 0; $t.Padding = New-Padding 0 0 0 0
        $t.ColumnCount = $Columns.Count; $t.RowCount = $Rows.Count
        foreach ($isColumn in $true, $false) {
            foreach ($spec in $(if ($isColumn) { $Columns } else { $Rows })) {
                $part  = $spec -split ' '
                $kind  = [System.Windows.Forms.SizeType]$part[0]
                $value = if ($part.Count -gt 1) { [single]$part[1] } else { [single]0 }
                if ($kind -eq 'Absolute') { $value = [single](Px $value) }
                if ($isColumn) { [void]$t.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle($kind, $value))) }
                else           { [void]$t.RowStyles.Add((New-Object System.Windows.Forms.RowStyle($kind, $value))) }
            }
        }
        $t
    }
    function New-Label([string]$Text, [switch]$Hint) {
        # Wraps to the width of its table cell.
        $c = New-Object System.Windows.Forms.Label
        $c.Text = $Text; $c.AutoSize = $true; $c.Dock = 'Fill'; $c.Margin = New-Padding 3 2 3 2
        if ($Hint) { $c.ForeColor = $grey; $c.Margin = New-Padding 20 0 3 4 }
        $c
    }
    function New-Check([string]$Type, [string]$Text) {
        $c = if ($Type -eq 'CheckBox' -and ('JAMSlip.WrapCheckBox' -as [type])) { New-Object JAMSlip.WrapCheckBox } else { New-Object "System.Windows.Forms.$Type" }
        $c.Text = $Text; $c.AutoSize = $true; $c.Dock = 'Fill'; $c.Margin = New-Padding 3 2 3 2
        $c
    }
    function New-Button([string]$Text, [int]$MinWidth = 96) {
        $c = New-Object System.Windows.Forms.Button
        $c.Text = $Text; $c.AutoSize = $true; $c.AutoSizeMode = 'GrowOnly'
        $c.MinimumSize = New-Object System.Drawing.Size((Px $MinWidth), (Px 26))
        $c.Padding = New-Padding 6 0 6 0; $c.Margin = New-Padding 3 2 3 2
        $c
    }
    function New-Group([string]$Text, [System.Windows.Forms.Control]$Content) {
        $g = if ('JAMSlip.AutoGroupBox' -as [type]) { New-Object JAMSlip.AutoGroupBox } else { New-Object System.Windows.Forms.GroupBox }
        $g.Text = $Text; $g.AutoSize = $true; $g.AutoSizeMode = 'GrowAndShrink'; $g.Dock = 'Fill'
        $g.Margin = New-Padding 3 3 3 3; $g.Padding = New-Padding 6 4 6 6
        $Content.Dock = 'Fill'; $Content.AutoSize = $true; $Content.AutoSizeMode = 'GrowAndShrink'
        $g.Controls.Add($Content)
        $g
    }

    $Form = New-Object System.Windows.Forms.Form
    $Form.Text = $AppTitle
    $Form.Font = $font
    $Form.AutoScaleMode = 'None'                 # sizes already follow the font (see Px)
    $Form.Padding = New-Padding 6 6 6 4
    $Form.SuspendLayout()

    # -- queue: list + command buttons --
    $lblQueue = New-Label 'ISOs to process - add them (or drag ISO files onto the list), check for updates, choose editions, then Start.'
    $lv = New-Object System.Windows.Forms.ListView
    $lv.Dock = 'Fill'; $lv.Margin = New-Padding 3 3 3 3
    $lv.View = 'Details'; $lv.FullRowSelect = $true; $lv.HideSelection = $false; $lv.MultiSelect = $true; $lv.AllowDrop = $true
    $lv.ShowItemToolTips = $true                 # the ISO column shows the file name; the tooltip the full path
    # column widths fit the header or a typical value; the ISO column takes the rest (Resize-QueueColumns)
    foreach ($column in @(@('ISO', 'SW_DVD9_Win_Server_2022.ISO'), @('Windows', 'Windows 11, version 25H2'), @('Build now -> after', '20348.169 -> 5773'),
                          @('Editions', '10 of 11'), @('Updates', 'none needed'), @('Status', 'Ready (remove only)'))) {
        $width = [math]::Max([System.Windows.Forms.TextRenderer]::MeasureText($column[0], $font).Width,
                             [System.Windows.Forms.TextRenderer]::MeasureText($column[1], $font).Width) + (Px 16)
        [void]$lv.Columns.Add($column[0], $width)
    }
    $btnAdd    = New-Button 'Add ISO...' 150
    $btnRemove = New-Button 'Remove selected' 150
    $btnClear  = New-Button 'Clear list' 150
    $btnCheck  = New-Button '1. Check for updates' 150
    $btnStart  = New-Button '2. Start' 150
    $btnCancel = New-Button 'Cancel' 150
    $btnCheck.Font = $fontBold; $btnStart.Font = $fontBold; $btnCancel.Enabled = $false
    $btnCheck.Margin = New-Padding 3 12 3 3      # gap between list editing and the run steps
    $commands = New-Table @('AutoSize') @('AutoSize', 'AutoSize', 'AutoSize', 'AutoSize', 'AutoSize', 'AutoSize', 'Percent 100')
    $commands.AutoSize = $true; $commands.Dock = 'Fill'
    $row = 0
    foreach ($b in $btnAdd, $btnRemove, $btnClear, $btnCheck, $btnStart, $btnCancel) { $b.Dock = 'Fill'; $commands.Controls.Add($b, 0, $row); $row++ }
    $queue = New-Table @('Percent 100', 'AutoSize') @('Percent 100')
    $queue.Controls.Add($lv, 0, 0); $queue.Controls.Add($commands, 1, 0)

    # -- boot media / Secure Boot --
    $chkStd  = New-Check CheckBox 'Standard ISO (current certificate - Microsoft Windows Production PCA 2011)'
    $chk2023 = New-Check CheckBox 'Insert new Secure Boot certificates (Windows UEFI CA 2023 ISO)'
    $lblBoot = New-Label -Hint ("The 2023 ISO is made by Microsoft's Make2023BootableMedia.ps1 (KB5053484). It boots on PCs whose firmware " +
                                "trusts Windows UEFI CA 2023 - required where the 2011 certificate has been revoked. Keep both ticked if unsure.")
    $bootTable = New-Table @('Percent 100') @('AutoSize', 'AutoSize', 'AutoSize')
    $bootTable.Controls.Add($chkStd, 0, 0); $bootTable.Controls.Add($chk2023, 0, 1); $bootTable.Controls.Add($lblBoot, 0, 2)
    $grpBoot = New-Group 'Boot media / Secure Boot' $bootTable

    # -- options --
    $chkDef   = New-Check CheckBox 'Include Microsoft Defender update for installation images'
    $chkNet   = New-Check CheckBox 'Enable .NET Framework 3.5 in every kept edition'
    $chkReset = New-Check CheckBox 'Reset base (smaller image - installed updates cannot be uninstalled)'
    $lblOpts  = New-Label -Hint 'Each kept edition, its WinRE and both boot images are patched separately.'
    $optsTable = New-Table @('Percent 100') @('AutoSize', 'AutoSize', 'AutoSize', 'AutoSize')
    $optsTable.Controls.Add($chkDef, 0, 0); $optsTable.Controls.Add($chkNet, 0, 1); $optsTable.Controls.Add($chkReset, 0, 2); $optsTable.Controls.Add($lblOpts, 0, 3)
    $grpOpts = New-Group 'Options' $optsTable

    # -- folders --
    # one row: "Save new ISOs: (o) next to each source ISO  ( ) in: [folder] [Browse...]"
    $lblSave = New-Label 'Save new ISOs:'
    $rbSame  = New-Check RadioButton 'next to each source ISO'
    $rbDir   = New-Check RadioButton 'in:'
    $lblWork = New-Label 'Work folder:'
    foreach ($c in $lblSave, $lblWork) { $c.TextAlign = 'MiddleLeft'; $c.Dock = 'Fill' }
    foreach ($c in $rbSame, $rbDir) { $c.Dock = 'None'; $c.Anchor = 'Left' }
    $txtOut  = New-Object System.Windows.Forms.TextBox
    $txtWork = New-Object System.Windows.Forms.TextBox
    foreach ($t in $txtOut, $txtWork) { $t.Anchor = 'Left,Right'; $t.Margin = New-Padding 3 3 3 3 }
    $btnOut  = New-Button 'Browse...' 90
    $btnWork = New-Button 'Browse...' 90
    $dirsTable = New-Table @('AutoSize', 'AutoSize', 'AutoSize', 'Percent 100', 'AutoSize') @('AutoSize', 'AutoSize')
    $dirsTable.Controls.Add($lblSave, 0, 0); $dirsTable.Controls.Add($rbSame, 1, 0); $dirsTable.Controls.Add($rbDir, 2, 0)
    $dirsTable.Controls.Add($txtOut, 3, 0);  $dirsTable.Controls.Add($btnOut, 4, 0)
    $dirsTable.Controls.Add($lblWork, 0, 1); $dirsTable.Controls.Add($txtWork, 1, 1); $dirsTable.SetColumnSpan($txtWork, 3)
    $dirsTable.Controls.Add($btnWork, 4, 1)
    $grpDirs = New-Group 'Folders' $dirsTable

    # Boot media and Options share the width equally; Folders spans both.
    # Its height is set by Update-SettingsHeight (a table measures its own wrapped rows too short).
    $settingsPanel = New-Table @('Percent 50', 'Percent 50') @('AutoSize', 'AutoSize')
    $settingsPanel.Controls.Add($grpBoot, 0, 0); $settingsPanel.Controls.Add($grpOpts, 1, 0)
    $settingsPanel.Controls.Add($grpDirs, 0, 1); $settingsPanel.SetColumnSpan($grpDirs, 2)

    # -- tabs: selected ISO (edition picker + details) and log --
    $tabs       = New-Object System.Windows.Forms.TabControl
    $tabs.Dock  = 'Fill'; $tabs.Margin = New-Padding 3 6 3 3
    $tabDetails = New-Object System.Windows.Forms.TabPage; $tabDetails.Text = 'Selected ISO'
    $tabLog     = New-Object System.Windows.Forms.TabPage; $tabLog.Text = 'Log'

    $split = New-Object System.Windows.Forms.SplitContainer
    $split.Dock = 'Fill'; $split.FixedPanel = 'Panel1'       # widened in Set-InitialLayout, once the window has its size
    $lblEditions = New-Label "Editions on this ISO - ticked: patch and keep, unticked: remove from the new ISO"
    $clbEditions = New-Object System.Windows.Forms.CheckedListBox
    $clbEditions.Dock = 'Fill'; $clbEditions.CheckOnClick = $true; $clbEditions.IntegralHeight = $false; $clbEditions.HorizontalScrollbar = $true
    $btnKeepAll = New-Button 'Keep all editions' 120
    $btnKeepAll.Dock = 'Fill'
    $editionsTable = New-Table @('Percent 100') @('AutoSize', 'Percent 100', 'AutoSize')
    $editionsTable.Controls.Add($lblEditions, 0, 0); $editionsTable.Controls.Add($clbEditions, 0, 1); $editionsTable.Controls.Add($btnKeepAll, 0, 2)
    $split.Panel1.Controls.Add($editionsTable)

    $txtDetails = New-Object System.Windows.Forms.TextBox
    $txtLog     = New-Object System.Windows.Forms.TextBox
    foreach ($t in $txtDetails, $txtLog) {
        $t.Multiline = $true; $t.ReadOnly = $true; $t.ScrollBars = 'Both'; $t.WordWrap = $false
        $t.Dock = 'Fill'; $t.Font = $fontMono; $t.BackColor = [System.Drawing.Color]::White
    }
    $txtDetails.WordWrap = $true; $txtDetails.ScrollBars = 'Vertical'      # details reflow with the width; the log keeps its columns
    $split.Panel2.Controls.Add($txtDetails)
    $tabDetails.Controls.Add($split); $tabLog.Controls.Add($txtLog)
    $tabs.TabPages.AddRange(@($tabDetails, $tabLog))

    # -- queue on top, settings + tabs below; the splitter between them can be dragged --
    $lower = New-Table @('Percent 100') @('Absolute 300', 'Percent 100')
    $lower.Controls.Add($settingsPanel, 0, 0); $lower.Controls.Add($tabs, 0, 1)
    $splitMain = New-Object System.Windows.Forms.SplitContainer
    $splitMain.Dock = 'Fill'; $splitMain.Orientation = 'Horizontal'; $splitMain.Margin = New-Padding 0 0 0 0
    $splitMain.SplitterWidth = Px 6
    $splitMain.Panel1.Controls.Add($queue); $splitMain.Panel2.Controls.Add($lower)

    # -- status bar --
    $lblStatus = New-Object System.Windows.Forms.Label
    $lblStatus.Text = 'Ready.'; $lblStatus.Dock = 'Fill'; $lblStatus.TextAlign = 'MiddleLeft'; $lblStatus.AutoEllipsis = $true
    $btnHelp     = New-Button 'Help' 110
    $btnOpenOut  = New-Button 'Open output folder' 130
    $btnOpenLogs = New-Button 'Open logs folder' 130
    $statusBar = New-Table @('Percent 100', 'AutoSize', 'AutoSize', 'AutoSize') @('AutoSize')
    $statusBar.AutoSize = $true
    $statusBar.Controls.Add($lblStatus, 0, 0); $statusBar.Controls.Add($btnHelp, 1, 0); $statusBar.Controls.Add($btnOpenOut, 2, 0); $statusBar.Controls.Add($btnOpenLogs, 3, 0)

    $root = New-Table @('Percent 100') @('AutoSize', 'Percent 100', 'AutoSize')
    $root.Controls.Add($lblQueue, 0, 0); $root.Controls.Add($splitMain, 0, 1); $root.Controls.Add($statusBar, 0, 2)
    $Form.Controls.Add($root)

    # -- window size: about 1000 x 830 at 100%, never larger than the screen it opens on --
    $area = [System.Windows.Forms.Screen]::FromPoint([System.Windows.Forms.Cursor]::Position).WorkingArea
    $Form.MinimumSize = New-Object System.Drawing.Size([math]::Min((Px 780), $area.Width), [math]::Min((Px 640), $area.Height))
    $width  = [math]::Max($Form.MinimumSize.Width,  [math]::Min((Px 1000), [int]($area.Width * 0.92)))
    $height = [math]::Max($Form.MinimumSize.Height, [math]::Min((Px 830),  [int]($area.Height * 0.92)))
    $Form.StartPosition = 'Manual'
    $Form.Size = New-Object System.Drawing.Size($width, $height)
    $Form.Location = New-Object System.Drawing.Point(($area.X + [int](($area.Width - $width) / 2)), ($area.Y + [int](($area.Height - $height) / 2)))
    $Form.ResumeLayout($true)

    function Resize-QueueColumns {
        # The ISO column takes whatever the other columns leave (never less than ~140 px).
        if ($script:SizingColumns -or $lv.Columns.Count -eq 0) { return }
        $script:SizingColumns = $true
        try {
            $others = 0
            for ($i = 1; $i -lt $lv.Columns.Count; $i++) { $others += $lv.Columns[$i].Width }
            $isoWidth = [math]::Max((Px 140), $lv.ClientSize.Width - $others - 2)
            if ($lv.Columns[0].Width -ne $isoWidth) { $lv.Columns[0].Width = $isoWidth }
        } finally { $script:SizingColumns = $false }
    }

    function Set-SplitterDistance($Splitter, [int]$Distance, [int]$Panel1Min, [int]$Panel2Min) {
        # A SplitContainer whose panel minimums don't fit stops laying out its panels, and it throws on
        # values that don't fit its current size. So when both minimums don't fit (a small screen at a
        # high scale), panel 1 (the queue buttons / edition list) keeps its minimum, up to 45% of the
        # room, and panel 2 gets the rest. Never fails.
        $extent = if ($Splitter.Orientation -eq 'Horizontal') { $Splitter.Height } else { $Splitter.Width }
        $room   = $extent - $Splitter.SplitterWidth - 1
        if ($room -le 0) { return }
        if ($Panel1Min + $Panel2Min -gt $room) {
            $Panel1Min = [math]::Min($Panel1Min, [int]($room * 0.45))
            $Panel2Min = $room - $Panel1Min
        }
        $Distance = [math]::Max($Panel1Min, [math]::Min($Distance, $room - $Panel2Min))
        try { $Splitter.Panel1MinSize = 0; $Splitter.Panel2MinSize = 0 } catch { }
        try { if ($Splitter.SplitterDistance -ne $Distance) { $Splitter.SplitterDistance = $Distance } } catch { }
        try { $Splitter.Panel1MinSize = $Panel1Min } catch { }
        try { $Splitter.Panel2MinSize = $Panel2Min } catch { }
    }
    $script:SplitMinimums = $null      # @{ Main = @(queue, lower); Editions = @(list, details) }, set when the window loads
    $splitMain.Add_SizeChanged({
        if ($script:SplitMinimums) { Set-SplitterDistance $splitMain $splitMain.SplitterDistance $script:SplitMinimums.Main[0] $script:SplitMinimums.Main[1] }
    })
    $split.Add_SizeChanged({
        if ($script:SplitMinimums) { Set-SplitterDistance $split $split.SplitterDistance $script:SplitMinimums.Editions[0] $script:SplitMinimums.Editions[1] }
    })

    function Get-SettingsHeight([int]$Width) {
        # Height the three settings groups need at this width, with their texts wrapped.
        $column = [int]($Width / 2)
        $top = 0
        foreach ($g in $grpBoot, $grpOpts) {
            $top = [math]::Max($top, $g.GetPreferredSize((New-Object System.Drawing.Size(($column - $g.Margin.Horizontal), 0))).Height + $g.Margin.Vertical)
        }
        $top + $grpDirs.GetPreferredSize((New-Object System.Drawing.Size(($Width - $grpDirs.Margin.Horizontal), 0))).Height + $grpDirs.Margin.Vertical
    }

    function Update-SettingsHeight {
        if ($lower.ClientSize.Width -le 0) { return }
        $style = $lower.RowStyles[0]
        $height = Get-SettingsHeight $lower.ClientSize.Width
        if ([int]$style.Height -ne $height) { $style.Height = $height }
    }
    $lower.Add_ClientSizeChanged({ Update-SettingsHeight })

    function Set-InitialLayout {
        # Needs the real window size, so it runs when the window loads: the minimum window height is
        # whatever the queue buttons, the settings (wrapped at the minimum width) and a usable tab area
        # need, and the splitters get their starting positions.
        $queueMin = $commands.PreferredSize.Height + (Px 6)
        $minClient = $Form.MinimumSize.Width - ($Form.Width - $Form.ClientSize.Width) - $Form.Padding.Horizontal
        Update-SettingsHeight
        $lowerMin = (Get-SettingsHeight $minClient) + (Px 210)
        $chrome   = $Form.Height - $splitMain.Height            # title bar, borders, top label and status bar
        $needed   = [math]::Min($chrome + $queueMin + $splitMain.SplitterWidth + $lowerMin, $area.Height)
        if ($Form.MinimumSize.Height -lt $needed) { $Form.MinimumSize = New-Object System.Drawing.Size($Form.MinimumSize.Width, $needed) }
        $script:SplitMinimums = @{ Main = @($queueMin, $lowerMin); Editions = @((Px 170), (Px 200)) }
        Set-SplitterDistance $splitMain ([math]::Max($queueMin, [int]($splitMain.Height * 0.3))) $queueMin $lowerMin
        Set-SplitterDistance $split ([math]::Max((Px 250), [int]($split.Width * 0.36))) (Px 170) (Px 200)
        Resize-QueueColumns
    }
    $lv.Add_ClientSizeChanged({ Resize-QueueColumns })
    $Form.Add_Load({ Set-InitialLayout })

    # -- apply saved settings --
    $txtWork.Text = $Settings.WorkDir
    $txtOut.Text  = $Settings.OutputDir
    if ($Settings.OutputMode -eq 'Folder') { $rbDir.Checked = $true } else { $rbSame.Checked = $true }
    $chkStd.Checked = $Settings.Standard; $chk2023.Checked = $Settings.Pca2023
    $chkNet.Checked = $Settings.NetFx3;   $chkReset.Checked = $Settings.ResetBase; $chkDef.Checked = $Settings.Defender
    $txtOut.Enabled = $rbDir.Checked; $btnOut.Enabled = $rbDir.Checked

    #endregion

    #region ---- General helpers -------------------------------------------------------------------------

    function Show-Message([string]$Text, [string]$Icon = 'Information', [string]$Buttons = 'OK') {
        [System.Windows.Forms.MessageBox]::Show($Form, $Text, $AppTitle,
            [System.Windows.Forms.MessageBoxButtons]$Buttons, [System.Windows.Forms.MessageBoxIcon]$Icon)
    }

    function Invoke-Safely([scriptblock]$Action) {
        # Event handlers must never throw into WinForms (the error would be lost); show it instead.
        try { & $Action } catch { [void](Show-Message $_.Exception.Message 'Error') }
    }

    function Add-Log([string]$Text) {
        if ($txtLog.TextLength -gt 1500000) { $txtLog.Text = $txtLog.Text.Substring($txtLog.TextLength - 1000000) }
        $txtLog.AppendText(($Text -replace "`r?`n", "`r`n"))
    }
    function Add-GuiLog([string]$Text) { Add-Log ("{0:HH:mm:ss}  [GUI] {1}`r`n" -f (Get-Date), $Text) }

    function Get-WorkDir {
        <# Validated work folder; creates it restricted to administrators (see the Common module). #>
        $wd = $txtWork.Text.Trim().TrimEnd('\')
        if (-not $wd) { throw 'Choose a work folder.' }
        Initialize-WorkDirectory -Path $wd
        New-Item -ItemType Directory -Path (Join-Path $wd 'gui') -Force | Out-Null
        $wd
    }

    function Show-HelpWindow {
        $window = New-Object System.Windows.Forms.Form
        $helpArea = [System.Windows.Forms.Screen]::FromControl($Form).WorkingArea
        $window.Text = "$AppName - Help"; $window.StartPosition = 'CenterParent'
        $window.Size = New-Object System.Drawing.Size([math]::Min((Px 940), [int]($helpArea.Width * 0.9)), [math]::Min((Px 720), [int]($helpArea.Height * 0.9)))
        $box = New-Object System.Windows.Forms.TextBox
        $box.Multiline = $true; $box.ReadOnly = $true; $box.ScrollBars = 'Both'; $box.WordWrap = $false
        $box.Dock = 'Fill'; $box.Font = $fontMono; $box.BackColor = [System.Drawing.Color]::White
        $box.Text = $HelpText -replace "`r?`n", "`r`n"
        $window.Controls.Add($box)
        [void]$window.ShowDialog($Form)
        $window.Dispose()
    }

    function Request-AdkInstall {
        <#
        Returns $true when oscdimg.exe (Windows ADK Deployment Tools) is available. Otherwise asks the
        user whether to install the Windows ADK and, if so, queues the install as a background job.
        #>
        if (Find-Oscdimg) { return $true }
        if ($script:Job -and $script:Job.Kind -eq 'AdkInstall') { [void](Show-Message 'The Windows ADK is being installed - see the Log tab.'); return $false }
        if (Test-AdkInstalled) {
            [void](Show-Message ("The Windows ADK is installed, but its Deployment Tools feature (oscdimg.exe, needed to build ISOs) is missing.`n`n" +
                                 "Open Settings > Apps > Installed apps > Windows Assessment and Deployment Kit > Modify, tick " +
                                 "'Deployment Tools', finish the setup, then start $AppName again.") 'Warning')
            return $false
        }
        $method = if (Find-Winget) { "winget install --id $AdkWingetId --exact --silent" } else { "Microsoft's ADK installer (adksetup.exe /quiet), downloaded from Microsoft" }
        $question = "$AppName needs the Windows Assessment and Deployment Kit (ADK) to build ISO files, and it is not installed on this PC.`n`n" +
                    "Install the Windows ADK now?`n`n  $method`n`n" +
                    "This downloads about 1-2 GB from Microsoft, takes 5-15 minutes, and accepts Microsoft's ADK license terms " +
                    "($AdkInfoUrl). Progress is shown on the Log tab."
        if ((Show-Message $question 'Question' 'YesNo') -ne 'Yes') {
            Add-GuiLog 'Windows ADK not installed - Start stays unavailable until it is.'
            return $false
        }
        $script:Pending.Enqueue(@{ Kind = 'AdkInstall'; Item = $null })
        $tabs.SelectedTab = $tabLog
        if (-not $script:Job) { Start-NextJob }
        $false
    }

    function Open-Folder([string]$Path) {
        if ($Path -and (Test-Path -LiteralPath $Path -PathType Container)) {
            Start-Process -FilePath (Join-Path $env:SystemRoot 'explorer.exe') -ArgumentList (Join-ProcessArgument @($Path))
        } else { [void](Show-Message 'That folder does not exist yet.') }
    }

    #endregion

    #region ---- Queue items ----------------------------------------------------------------------------
    # Each ListViewItem.Tag is a hashtable:
    #   Id        short random id used in file names      Path     full ISO path
    #   Plan      result of "Check for updates" (JSON)    PlanFile where that plan is stored
    #   Keep      [int[]] edition indexes to keep         Status   text shown in the Status column
    #   Outputs   ISO paths created by the last run

    function Get-EditionCount($Tag) { if ($Tag.Plan) { @($Tag.Plan.Editions).Count } else { 0 } }
    function Test-RemovesEditions($Tag) { $Tag.Plan -and @($Tag.Keep).Count -lt (Get-EditionCount $Tag) }

    function Test-NeedsRun($Tag) {
        # Patch if updates are needed; an already-current ISO only runs to remove editions.
        $Tag.Plan -and ((-not $Tag.Plan.UpToDate) -or (Test-RemovesEditions $Tag))
    }

    function Update-ReadyStatus($Tag) {
        # Status after a check, or after the edition choice changed (only for items that aren't busy).
        if (-not $Tag.Plan -or $Tag.Status -in 'Checking...', 'Running...', 'Cleaning up...') { return }
        $Tag.Status = if (-not $Tag.Plan.UpToDate) { 'Ready' } elseif (Test-RemovesEditions $Tag) { 'Ready (remove only)' } else { 'Up to date' }
    }

    function Update-Row($Item) {
        $t = $Item.Tag
        $Item.SubItems[0].Text = [IO.Path]::GetFileName($t.Path)      # full path: tooltip and Selected ISO tab
        $Item.ToolTipText = $t.Path
        if ($t.Plan) {
            $p = $t.Plan
            $after = if ($p.TargetUBR) { $p.TargetUBR } else { '?' }
            $Item.SubItems[1].Text = $p.Label
            $Item.SubItems[2].Text = "$($p.CurrentUBR) -> $after"
            $Item.SubItems[3].Text = "$(@($t.Keep).Count) of $(Get-EditionCount $t)"
            $Item.SubItems[4].Text = if ($p.UpToDate) { 'none needed' } else { "$(@($p.Packages).Count)" }
        } else { foreach ($i in 1..4) { $Item.SubItems[$i].Text = '' } }
        $Item.SubItems[5].Text = $t.Status
        $Item.ForeColor = switch -Wildcard ($t.Status) {
            'Done'       { [System.Drawing.Color]::DarkGreen }
            '*failed*'   { [System.Drawing.Color]::Firebrick }
            'Cancelled'  { [System.Drawing.Color]::DarkOrange }
            'Up to date' { [System.Drawing.Color]::DimGray }
            default      { [System.Drawing.Color]::Black }
        }
    }

    function Add-IsoToQueue([string]$Path) {
        $full = [IO.Path]::GetFullPath($Path)
        if ([IO.Path]::GetExtension($full) -ne '.iso') { return }
        if ($full.Contains('"')) { return }                                    # can't be passed safely to the engine
        foreach ($existing in $lv.Items) { if ($existing.Tag.Path -ieq $full) { return } }
        $item = New-Object System.Windows.Forms.ListViewItem($full)
        foreach ($i in 1..5) { [void]$item.SubItems.Add('') }
        $item.Tag = @{ Id = [guid]::NewGuid().ToString('N').Substring(0, 10); Path = $full; Plan = $null; PlanFile = $null
                       Keep = @(); Status = 'Not checked'; Outputs = @() }
        Update-Row $item
        [void]$lv.Items.Add($item)
        if ($lv.SelectedItems.Count -eq 0) { $item.Selected = $true }     # its editions show once it's checked
        $Settings.LastFolder = Split-Path $full
    }

    function Get-SelectedTag { if ($lv.SelectedItems.Count -eq 1) { $lv.SelectedItems[0].Tag } else { $null } }

    #endregion

    #region ---- Selected ISO: edition picker and details -----------------------------------------------

    $script:LoadingEditions = $false     # suppresses ItemCheck while the list is being filled

    function Show-Selection {
        $t = Get-SelectedTag
        $script:LoadingEditions = $true
        try {
            $clbEditions.Items.Clear()
            if ($t -and $t.Plan) {
                foreach ($e in @($t.Plan.Editions)) {
                    [void]$clbEditions.Items.Add(("{0}. {1}" -f $e.Index, $e.Name), (@($t.Keep) -contains [int]$e.Index))
                }
            }
            $clbEditions.Enabled = [bool]($t -and $t.Plan -and -not $script:Job)
            $btnKeepAll.Enabled  = $clbEditions.Enabled
        } finally { $script:LoadingEditions = $false }
        $txtDetails.Text = Get-DetailText $t
    }

    function Get-ErrorSummary([string]$Text) {
        <# The first meaningful line of an engine error (stderr holds a whole PowerShell error record:
           message, "At C:\...:470 char:19", "+ ..." source lines, CategoryInfo, FullyQualifiedErrorId). #>
        foreach ($l in ("$Text" -split "`r?`n")) {
            $s = $l.Trim()
            if (-not $s -or $s -match '^(At (line:\d+|.+:\d+ char:\d+)|\+|~|CategoryInfo\s*:|FullyQualifiedErrorId\s*:)') { continue }
            return ($s -replace '^.+\.ps1\s*:\s*', '')      # "C:\...\JAMSlip-gui.ps1 : message" -> "message"
        }
        ''
    }

    function Get-DetailText($Tag) {
        if (-not $Tag) { return 'Click one ISO in the list above to see its editions (Pro, Enterprise, ...), choose which to keep, and see what will be applied to it.' }
        $sb = New-Object System.Text.StringBuilder
        $line = { param($s) [void]$sb.AppendLine($s) }
        & $line "ISO:      $($Tag.Path)"
        & $line "Status:   $($Tag.Status)"
        if ($Tag.Error) { & $line "Problem:  $($Tag.Error)"; & $line '          (full error on the Log tab)' }
        if (-not $Tag.Plan) {
            if (-not $Tag.Error) { & $line ''; & $line 'Not checked yet - click "1. Check for updates".' }
            return $sb.ToString()
        }
        $p = $Tag.Plan
        & $line "Windows:  $($p.Label)   build $($p.Version)"
        $removed = @($p.Editions | Where-Object { @($Tag.Keep) -notcontains [int]$_.Index })
        & $line ("Editions: keeping {0} of {1}{2}" -f @($Tag.Keep).Count, @($p.Editions).Count, $(if ($removed.Count) { " - removing: " + (($removed | ForEach-Object { $_.Name }) -join ', ') } else { '' }))
        if ($p.Notice) { & $line ''; & $line "NOTE: $($p.Notice)" }
        & $line ''
        if ($p.UpToDate) {
            & $line "Already at UBR $($p.CurrentUBR), the newest available ($($p.TargetUBR)) - no updates needed."
            if ($removed.Count) { & $line 'Start will rebuild the ISO without the unticked editions.' }
            else { & $line 'Nothing to do - this ISO is skipped. Untick editions to remove them.' }
        } else {
            $after = if ($p.TargetUBR) { "UBR $($p.TargetUBR)" } else { 'the newest build' }
            & $line ("Build after patching: {0}   (from {1}, checked {2})" -f $after, $p.Source, ([datetime]$p.CreatedUtc).ToLocalTime().ToString('g'))
            & $line ''
            & $line 'Updates to apply to every kept edition:'
            foreach ($k in @($p.Packages)) {
                $extra = if (@($k.Urls).Count -gt 1) { "  [+ $(@($k.Urls).Count - 1) checkpoint update(s), installed only where needed]" } else { '' }
                $note  = if ($k.Key -eq 'Baseline') { '  [needed first on this older image]' } else { '' }
                & $line ("  {0,-9} {1}{2}{3}" -f $k.Key, $k.Title, $note, $extra)
            }
            if ($chkDef.Checked) { & $line '  Defender  Microsoft Defender update for OS installation images (latest at run time)' }
        }
        if (@($Tag.Outputs).Count) { & $line ''; & $line 'Created:'; foreach ($o in $Tag.Outputs) { & $line "  $o" } }
        $sb.ToString()
    }

    $clbEditions.Add_ItemCheck({
        # Fires before the box changes: work out the new selection from NewValue.
        if ($script:LoadingEditions) { return }
        $item = $lv.SelectedItems[0]; $t = $item.Tag
        $keep = @()
        for ($i = 0; $i -lt $clbEditions.Items.Count; $i++) {
            $checked = if ($i -eq $_.Index) { $_.NewValue -eq 'Checked' } else { $clbEditions.GetItemChecked($i) }
            if ($checked) { $keep += [int]@($t.Plan.Editions)[$i].Index }
        }
        if ($keep.Count -eq 0) {
            $_.NewValue = 'Checked'          # an ISO needs at least one edition
            $lblStatus.Text = 'At least one edition must stay on the ISO.'
            return
        }
        $t.Keep = $keep
        # a finished or skipped ISO becomes runnable again with the new choice
        if ($t.Status -in 'Done', 'Up to date', 'Ready', 'Ready (remove only)') { Update-ReadyStatus $t }
        Update-Row $item
        $txtDetails.Text = Get-DetailText $t
    })

    $btnKeepAll.Add_Click({
        $t = Get-SelectedTag
        if (-not $t -or -not $t.Plan) { return }
        $t.Keep = @($t.Plan.Editions | ForEach-Object { [int]$_.Index })
        Update-ReadyStatus $t
        Update-Row $lv.SelectedItems[0]
        Show-Selection
    })

    #endregion

    #region ---- Background jobs: one engine process at a time --------------------------------------------

    $script:Job = $null                                       # @{ Kind; Item; Proc; UiLog; ErrFile; Pos }
    $script:Pending = New-Object System.Collections.Queue     # queued @{ Kind; Item }
    $script:CancelRequested = $false
    $script:ShowEditionsWhenIdle = $false                     # a check succeeded: show the Selected ISO tab when the queue ends

    function Set-Busy([bool]$Busy) {
        foreach ($c in $btnAdd, $btnRemove, $btnClear, $btnCheck, $btnStart, $grpBoot, $grpOpts, $grpDirs) { $c.Enabled = -not $Busy }
        $btnCancel.Enabled = $Busy
        $lv.AllowDrop = -not $Busy
        $clbEditions.Enabled = -not $Busy -and [bool](Get-SelectedTag) -and [bool](Get-SelectedTag).Plan
        $btnKeepAll.Enabled = $clbEditions.Enabled
    }

    function Get-EngineArgument([string]$Kind, $Tag, [string]$WorkDir, [string]$UiLog) {
        <# Builds the command line that runs this file in engine mode for one job (values go through Join-ProcessArgument). #>
        $a = @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $SelfPath, '-WorkDir', $WorkDir, '-UiLog', $UiLog)
        if ($Tag) { $a += '-SourceIso', $Tag.Path }
        switch ($Kind) {
            'AdkInstall' { $a += '-InstallAdk' }
            'Plan'    { $a += '-PlanOnly', '-PlanPath', $Tag.PlanFile }
            'Cleanup' { $a += '-CleanupOnly' }
            'Run' {
                $bootMedia = if ($chkStd.Checked -and $chk2023.Checked) { 'Both' } elseif ($chk2023.Checked) { 'PCA2023' } else { 'PCA2011' }
                $a += '-PlanPath', $Tag.PlanFile, '-BootMedia', $bootMedia
                if (Test-RemovesEditions $Tag) { $a += '-KeepEditions', ((@($Tag.Keep) | Sort-Object) -join ',') }
                if ($chkNet.Checked)        { $a += '-EnableNetFx3' }
                if ($chkReset.Checked)      { $a += '-ResetBase' }
                if (-not $chkDef.Checked)   { $a += '-SkipDefender' }
                if ($rbDir.Checked)         { $a += '-OutputDir', $txtOut.Text.Trim() }
            }
        }
        Join-ProcessArgument $a
    }

    function Start-EngineJob([string]$Kind, $Item) {
        <# Starts one job. $Item is the queue row, or $null for the ADK install. #>
        $wd = Get-WorkDir
        $t = if ($Item) { $Item.Tag } else { $null }
        $id = if ($t) { $t.Id } else { 'adk' }
        $guiDir = Join-Path $wd 'gui'
        $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
        $uiLog   = Join-Path $guiDir "$Kind-$stamp-$id.log"
        $errFile = Join-Path $guiDir "$Kind-$stamp-$id.err.txt"
        if ($t -and -not $t.PlanFile) { $t.PlanFile = Join-Path $guiDir "plan-$($t.Id).json" }
        if ($t -and $Kind -ne 'Cleanup') { $t.Error = $null }
        switch ($Kind) {
            'Plan'    { if (Test-Path -LiteralPath $t.PlanFile) { Remove-Item -LiteralPath $t.PlanFile -Force }; $t.Status = 'Checking...' }
            'Run'     { $t.Status = 'Running...'; $t.Outputs = @() }
            'Cleanup' { $t.Status = 'Cleaning up...' }
        }
        $arguments = Get-EngineArgument -Kind $Kind -Tag $t -WorkDir $wd -UiLog $uiLog
        $subject = if ($t) { $t.Path } else { 'Windows ADK' }
        if ($Item) { Update-Row $Item }
        Add-GuiLog "$Kind - $subject"
        try   { $proc = Start-Process -FilePath $PowerShellExe -ArgumentList $arguments -WindowStyle Hidden -RedirectStandardError $errFile -PassThru }
        catch { $proc = Start-Process -FilePath $PowerShellExe -ArgumentList $arguments -WindowStyle Minimized -PassThru }
        $null = $proc.Handle          # keeps ExitCode readable after the process exits
        $script:Job = @{ Kind = $Kind; Item = $Item; Proc = $proc; UiLog = $uiLog; ErrFile = $errFile; Pos = 0L }
        $lblStatus.Text = "$Kind`: $(Split-Path $subject -Leaf)"
    }

    function Read-JobLog {
        <# Appends whatever the engine wrote to its UI log since the last read. #>
        $j = $script:Job
        if (-not $j -or -not (Test-Path -LiteralPath $j.UiLog)) { return }
        try {
            $fs = New-Object IO.FileStream($j.UiLog, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
            try {
                if ($fs.Length -le $j.Pos) { return }
                [void]$fs.Seek($j.Pos, [IO.SeekOrigin]::Begin)
                $buffer = New-Object byte[] ($fs.Length - $j.Pos)
                $read = $fs.Read($buffer, 0, $buffer.Length)
                $j.Pos += $read
                $text = [Text.Encoding]::UTF8.GetString($buffer, 0, $read)
                Add-Log $text
                if ($j.Item) { foreach ($m in [regex]::Matches($text, '(?m)^OUTPUT: (.+?)\s*$')) { $j.Item.Tag.Outputs += $m.Groups[1].Value } }
            } finally { $fs.Dispose() }
        } catch { }   # the engine may be writing at this moment; read again on the next tick
    }

    function Complete-Job {
        <# Called when the engine process has exited: record the result and start the next job. #>
        $j = $script:Job
        Read-JobLog
        $code = $j.Proc.ExitCode
        $errText = if (Test-Path -LiteralPath $j.ErrFile) { (Get-Content -LiteralPath $j.ErrFile -Raw -ErrorAction SilentlyContinue) } else { '' }
        $script:Job = $null

        if ($j.Kind -eq 'AdkInstall') {
            $script:CancelRequested = $false
            if (Find-Oscdimg) { Add-GuiLog "Windows ADK installed - you can now Start."; $lblStatus.Text = 'Windows ADK installed.' }
            else {
                if ($errText) { Add-Log "ERROR: $errText`r`n" }
                [void](Show-Message "The Windows ADK installation did not complete (exit code $code). See the Log tab, or install it from $AdkInfoUrl." 'Warning')
            }
            Start-NextJob
            return
        }
        $t = $j.Item.Tag
        if ($script:CancelRequested -and $j.Kind -ne 'Cleanup') {
            $t.Status = 'Cancelled'; Update-Row $j.Item
            Add-GuiLog 'Cancelled - discarding anything left mounted...'
            try { Start-EngineJob 'Cleanup' $j.Item; return }
            catch { Add-GuiLog "Cleanup could not start: $($_.Exception.Message)"; $script:CancelRequested = $false; $script:Pending.Clear() }
        }
        try {
            switch ($j.Kind) {
                'Plan' {
                    if ($code -eq 0 -and (Test-Path -LiteralPath $t.PlanFile)) {
                        $t.Plan = Get-Content -LiteralPath $t.PlanFile -Raw | ConvertFrom-Json
                        # keep an earlier edition choice if those editions still exist, else keep all
                        $available = @($t.Plan.Editions | ForEach-Object { [int]$_.Index })
                        $previous  = @($t.Keep | Where-Object { $available -contains $_ })
                        $t.Keep = if ($previous.Count) { $previous } else { $available }
                        $t.Status = 'Ready'; Update-ReadyStatus $t
                        # show this ISO's editions unless the user has picked one ISO themselves
                        if ($lv.SelectedItems.Count -ne 1 -and $lv.Items.Contains($j.Item)) {
                            foreach ($other in @($lv.SelectedItems)) { $other.Selected = $false }
                            $j.Item.Selected = $true
                        }
                        $script:ShowEditionsWhenIdle = $true
                    } else {
                        $t.Plan = $null; $t.Status = 'Check failed'
                        $t.Error = Get-ErrorSummary $errText
                        if (-not $t.Error) { $t.Error = "the check stopped (exit code $code) - see the Log tab." }
                        if ($errText) { Add-Log "ERROR: $errText`r`n" }
                    }
                }
                'Run' {
                    if ($code -eq 0) { $t.Status = 'Done' }
                    else {
                        $t.Status = 'Failed'
                        $t.Error = Get-ErrorSummary $errText
                        if (-not $t.Error) { $t.Error = "the run stopped (exit code $code) - see the Log tab." }
                        if ($errText) { Add-Log "ERROR: $errText`r`n" }
                    }
                }
                'Cleanup' { $t.Status = 'Cancelled'; $script:CancelRequested = $false; $script:Pending.Clear() }
            }
        } catch {
            $t.Plan = $null; $t.Status = 'Failed'
            Add-GuiLog "Couldn't read the result for $($t.Path): $($_.Exception.Message)"
        } finally {
            try { Update-Row $j.Item } catch { }      # the row may have been removed meanwhile
            if ((Get-SelectedTag) -eq $t) { Show-Selection }
            Start-NextJob
        }
    }

    function Start-NextJob {
        while ($script:Pending.Count -gt 0) {
            $next = $script:Pending.Dequeue()
            if ($next.Item -and -not $lv.Items.Contains($next.Item)) { continue }      # row removed meanwhile
            try { Start-EngineJob $next.Kind $next.Item; Set-Busy $true; return }
            catch {
                if ($next.Item) { $next.Item.Tag.Status = 'Failed'; Update-Row $next.Item }
                Add-GuiLog "Could not start: $($_.Exception.Message)"
            }
        }
        Set-Busy $false
        $done = @($lv.Items | Where-Object { $_.Tag.Status -eq 'Done' }).Count
        $lblStatus.Text = "Idle. $done ISO(s) done."
        Add-GuiLog 'Queue finished.'
        Show-Selection
        if ($script:ShowEditionsWhenIdle) {
            $script:ShowEditionsWhenIdle = $false
            $selected = Get-SelectedTag
            if ($selected -and $selected.Plan) { $tabs.SelectedTab = $tabDetails }      # editions + updates; the log stays one click away
        }
    }

    function Stop-CurrentJob {
        if (-not $script:Job) { return }
        $script:CancelRequested = $true
        $script:Pending.Clear()
        # /T also ends DISM, oscdimg and Make2023BootableMedia.ps1 started by the engine
        try { & (Join-Path $env:SystemRoot 'System32\taskkill.exe') /PID $script:Job.Proc.Id /T /F | Out-Null } catch { }   # already exited
        Add-GuiLog 'Stopping...'
    }

    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 700
    $timer.Add_Tick({
        try {
            if (-not $script:Job) { return }
            Read-JobLog
            if ($script:Job.Proc.HasExited) { Complete-Job }
        } catch { Add-GuiLog "Internal error: $($_.Exception.Message)" }
    })

    #endregion

    #region ---- Event handlers -------------------------------------------------------------------------

    $rbDir.Add_CheckedChanged({ $txtOut.Enabled = $rbDir.Checked; $btnOut.Enabled = $rbDir.Checked })
    $lv.Add_SelectedIndexChanged({ Show-Selection })
    $chkDef.Add_CheckedChanged({ $txtDetails.Text = Get-DetailText (Get-SelectedTag) })

    $btnAdd.Add_Click({ Invoke-Safely {
        $dialog = New-Object System.Windows.Forms.OpenFileDialog
        $dialog.Filter = 'ISO images (*.iso)|*.iso'; $dialog.Multiselect = $true; $dialog.Title = 'Add Windows ISO(s)'
        if ($Settings.LastFolder -and (Test-Path -LiteralPath $Settings.LastFolder)) { $dialog.InitialDirectory = $Settings.LastFolder }
        if ($dialog.ShowDialog($Form) -eq 'OK') { foreach ($f in $dialog.FileNames) { Add-IsoToQueue $f } }
    } })
    $lv.Add_DragEnter({ if ($_.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) { $_.Effect = 'Copy' } })
    $lv.Add_DragDrop({
        $dropped = @($_.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop))     # capture before $_ changes
        Invoke-Safely { foreach ($f in $dropped) { Add-IsoToQueue $f } }
    })
    $btnRemove.Add_Click({ foreach ($it in @($lv.SelectedItems)) { $lv.Items.Remove($it) }; Show-Selection })
    $btnClear.Add_Click({ $lv.Items.Clear(); Show-Selection })

    $btnOut.Add_Click({
        $d = New-Object System.Windows.Forms.FolderBrowserDialog; $d.Description = 'Folder for the new ISOs'
        if ($d.ShowDialog($Form) -eq 'OK') { $txtOut.Text = $d.SelectedPath }
    })
    $btnWork.Add_Click({
        $d = New-Object System.Windows.Forms.FolderBrowserDialog
        $d.Description = 'Work folder: a new or empty folder on a local NTFS drive, no spaces, about 60 GB free'
        if ($d.ShowDialog($Form) -eq 'OK') { $txtWork.Text = $d.SelectedPath }
    })

    $btnCheck.Add_Click({ Invoke-Safely {
        if ($lv.Items.Count -eq 0) { [void](Show-Message 'Add at least one ISO first.'); return }
        $null = Get-WorkDir
        $targets = @($lv.Items | Where-Object { -not $_.Tag.Plan })
        if ($targets.Count -eq 0) { $targets = @($lv.Items) }        # everything checked already: refresh all
        $script:Pending.Clear()
        foreach ($it in $targets) { $script:Pending.Enqueue(@{ Kind = 'Plan'; Item = $it }) }
        Save-Settings
        $tabs.SelectedTab = $tabLog
        Start-NextJob
    } })

    $btnStart.Add_Click({ Invoke-Safely {
        if ($lv.Items.Count -eq 0) { [void](Show-Message 'Add at least one ISO first.'); return }
        $unchecked = @($lv.Items | Where-Object { -not $_.Tag.Plan })
        if ($unchecked.Count) { [void](Show-Message "$($unchecked.Count) ISO(s) haven't been checked yet. Click '1. Check for updates' and review first." 'Warning'); return }
        if (-not $chkStd.Checked -and -not $chk2023.Checked) { [void](Show-Message 'Tick at least one boot media type (standard and/or new Secure Boot certificates).' 'Warning'); return }
        if ($rbDir.Checked -and -not $txtOut.Text.Trim()) { [void](Show-Message 'Choose the output folder.' 'Warning'); return }
        if (-not (Request-AdkInstall)) { return }        # ADK missing: offers to install it
        $wd = Get-WorkDir
        $ready = @($lv.Items | Where-Object { $_.Tag.Status -in 'Ready', 'Ready (remove only)', 'Failed', 'Cancelled' -and (Test-NeedsRun $_.Tag) })
        if ($ready.Count -eq 0) { [void](Show-Message 'Nothing to do - every ISO is up to date (with all editions kept) or already done.'); return }

        $need = if ($chk2023.Checked) { 60 } else { 45 }
        $free = [math]::Floor((Get-PSDrive -Name $wd.Substring(0, 1)).Free / 1GB)
        if ($free -lt $need) { [void](Show-Message "Only $free GB free on the work folder's drive - about $need GB is needed." 'Warning'); return }
        $what = @()
        if ($chkStd.Checked)  { $what += 'standard ISO' }
        if ($chk2023.Checked) { $what += 'new Secure Boot certificate (UEFI CA 2023) ISO' }
        $lines = foreach ($it in $ready) {
            $t = $it.Tag
            $action = if ($t.Plan.UpToDate) { 'remove editions only' } else { "$(@($t.Plan.Packages).Count) updates" }
            "  - $([IO.Path]::GetFileName($t.Path))  ($($t.Plan.Label), keep $(@($t.Keep).Count) of $(Get-EditionCount $t) editions, $action)"
        }
        $message = "Process $($ready.Count) ISO(s), one after another?`n`n$($lines -join "`n")`n`n" +
                   "Output for each: $($what -join ' + ')`nWork folder: $wd  ($free GB free, about $need GB needed)`n`n" +
                   'Server ISOs take about 1.5-3 hours each, Windows 11 ISOs 4-8 hours (less with fewer editions). You can cancel at any time.'
        if ((Show-Message $message 'Question' 'YesNo') -ne 'Yes') { return }

        Save-Settings
        $script:Pending.Clear()
        foreach ($it in $ready) { $script:Pending.Enqueue(@{ Kind = 'Run'; Item = $it }) }
        $tabs.SelectedTab = $tabLog
        Start-NextJob
    } })

    $btnCancel.Add_Click({
        if ((Show-Message 'Stop the current job? Work in progress on that ISO is discarded (the original ISO is never changed).' 'Warning' 'YesNo') -eq 'Yes') { Stop-CurrentJob }
    })

    $btnOpenOut.Add_Click({ Invoke-Safely {
        $dir = $null
        $t = Get-SelectedTag
        if ($t -and @($t.Outputs).Count) { $dir = Split-Path $t.Outputs[-1] }
        elseif ($rbDir.Checked) { $dir = $txtOut.Text.Trim() }
        elseif ($t) { $dir = Split-Path $t.Path }
        elseif ($lv.Items.Count) { $dir = Split-Path $lv.Items[0].Tag.Path }
        Open-Folder $dir
    } })
    $btnHelp.Add_Click({ Invoke-Safely { Show-HelpWindow } })
    $btnOpenLogs.Add_Click({ Invoke-Safely {
        $d = Join-Path (Get-WorkDir) 'logs'
        New-Item -ItemType Directory -Path $d -Force | Out-Null
        Open-Folder $d
    } })

    $Form.Add_FormClosing({
        if ($script:Job) {
            if ((Show-Message 'A job is still running. Stop it and close? Work in progress is discarded.' 'Warning' 'YesNo') -ne 'Yes') { $_.Cancel = $true; return }
            $item = $script:Job.Item
            Stop-CurrentJob
            if ($item) {
                try {   # discard mounted images in the background after the window closes
                    $wd = Get-WorkDir
                    $arguments = Join-ProcessArgument @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $SelfPath,
                                                        '-SourceIso', $item.Tag.Path, '-WorkDir', $wd, '-CleanupOnly')
                    Start-Process -FilePath $PowerShellExe -WindowStyle Hidden -ArgumentList $arguments
                } catch { }   # best effort - the next run discards left-over mounts anyway
            }
        }
        $timer.Stop()
        Save-Settings
    })

    $Form.Add_Shown({
        Show-Selection
        Add-GuiLog "$AppName - $SelfPath"
        $build = [Environment]::OSVersion.Version.Build
        if ($build -lt 26100) {
            $works = if ($build -ge 22621) { 'Server 2022 and Windows 11 22H2 / 23H2 ISOs work' } else { 'Server 2022 ISOs work' }
            Add-GuiLog "This PC is build $build - $works; Server 2025 and Windows 11 24H2 or later ISOs need Windows 11 24H2 or newer on this PC."
        }
        $Form.Activate()
        # Startup check: the Windows ADK provides oscdimg.exe, which builds the ISO files.
        if (Find-Oscdimg) { Add-GuiLog "Windows ADK found: $(Find-Oscdimg)" }
        else { Add-GuiLog 'Windows ADK (oscdimg.exe) not found.'; Invoke-Safely { [void](Request-AdkInstall) } }
    })

    #endregion

    $timer.Start()
    [void]$Form.ShowDialog()
    $timer.Dispose()
    $Form.Dispose()
}

#endregion ==== GUI ====

#region ---- User guide (shown by the GUI's Help button) -----------------------------------------------

$HelpText = @'
JAMSlip
=======
Slipstreams the newest updates into Windows Server 2022, Windows Server 2025 and Windows 11
(22H2 / 23H2 / 24H2 / 25H2 / 26H2) ISOs, lets you remove editions you don't need, and can build an
extra ISO that boots with the new Secure Boot certificate (Windows UEFI CA 2023). Everything is in
JAMSlip-gui.ps1.

Windows 11 22H2 and 23H2 reached end of servicing (the shared branch's last updates came in November
2026). Their ISOs get those final updates and a warning; for new installs prefer 25H2 or later media.

STARTING IT
  Right-click JAMSlip-gui.ps1 > Run with PowerShell (approve the administrator prompt), or from a
  PowerShell prompt:  powershell -ExecutionPolicy Bypass -File .\JAMSlip-gui.ps1
  On start JAMSlip checks for the Windows Assessment and Deployment Kit (ADK). If it is missing it
  offers to install it (winget package Microsoft.WindowsADK; about 1-2 GB, 5-15 minutes).

USING THE GUI
  1. Add ISO...           one or more ISOs, or drag them onto the list. Mixing OSes is fine.
  2. Check for updates    for each ISO: detects OS, build and editions; looks up the newest updates on
                          the Microsoft Update Catalog.
  3. Selected ISO tab     click an ISO in the list:
                            - tick the editions to patch and keep; untick editions to REMOVE them from
                              the new ISO (at least one stays)
                            - the right side shows exactly which updates (KBs) will be applied
                          An ISO that is already current shows "Up to date" and is skipped - unless you
                          untick editions; then it is rebuilt without them ("remove only").
  4. Start                processes the ISOs one after another with exactly the reviewed list.
                          Progress is on the Log tab. Cancel discards the work in progress; the original
                          ISOs are never changed.

  Boot media / Secure Boot (tick one or both):
    Standard ISO                          boot manager signed with Microsoft Windows Production PCA 2011
    Insert new Secure Boot certificates   extra "- PCA2023" ISO made by Microsoft's
                                          Make2023BootableMedia.ps1 (KB5053484): boot manager signed with
                                          Windows UEFI CA 2023, for PCs where the 2011 certificate has
                                          been revoked. Only the ISO's boot files change - never the
                                          firmware of the PCs you install on.
  Options: Defender update for images (on), .NET 3.5 (off), Reset base (off), output folder (next to
  each ISO, or one folder), work folder. Settings are remembered in %APPDATA%\JAMSlip.
  Existing ISOs are never overwritten - " (2)", " (3)" ... is added.

  Time: Server ISOs about 1.5-3 hours, Windows 11 consumer ISOs (about 10 editions) 4-8 hours;
  removing editions makes it faster. Disk: about 60 GB free in the work folder (45 GB for one ISO);
  the ~15 GB working copy is deleted after a successful run.

WHAT A RUN DOES (Microsoft Learn "Update Windows installation media with Dynamic Update")
  WinRE (inside each edition)  cumulative update (with servicing stack), Safe OS Dynamic Update, cleanup
  Each kept edition            cumulative update, cleanup, [.NET 3.5], .NET cumulative update
  boot.wim (WinPE + Setup)     cumulative update, cleanup
  Media                        Setup Dynamic Update; setup.exe/setuphost.exe, boot manager and boot.stl
                               from the serviced WinPE so they match
  Then                         Defender update for OS images, a clean install.wim with only the kept
                               editions, and the ISO(s)
  Also: RTM Server 2022 media first gets KB5030216 (required by current updates offline); Server 2025
  and Windows 11 24H2+ checkpoint updates (KB5043080) are installed only where needed; install.esd media
  is converted to install.wim (kept editions only). At the end every image's build and the signer of
  each ISO's boot manager are reported.
  Windows 11 22H2/23H2: both get the same "version 23H2" updates; a 22H2 ISO stays 22H2 (build 22621).
  Servicing them needs a Windows 11 22H2 or newer PC.

COMMAND LINE (elevated PowerShell)
  .\JAMSlip-gui.ps1 -SourceIso "D:\ISO\Server2022.iso"
  .\JAMSlip-gui.ps1 -SourceIso "D:\ISO\Win11.iso" -KeepEditions 6 -BootMedia PCA2023 -ExpectedOs Win11
  Options: -BootMedia PCA2011|PCA2023|Both  -KeepEditions 2,4  -ExpectedOs WS2022|WS2025|Win11
           -EnableNetFx3  -ResetBase  -SkipDefender  -UsePinnedUpdates  -OutputDir  -WorkDir
           -KeepWorkFiles  -DetailedDismLog  -InstallAdk  -CleanupOnly
  Edition numbers are the index numbers on the source ISO (the Selected ISO tab shows them).
  -ExpectedOs Win11 accepts any supported Windows 11 version.
  Get-Help .\JAMSlip-gui.ps1 -Full describes every parameter.

SECURITY
  JAMSlip runs as administrator and installs/executes downloaded files, so:
  - The work folder is locked to Administrators and SYSTEM (Users may read logs); its contents are
    re-owned and reset at each run, and the run stops if a junction or symbolic link is found inside.
    It must be a new/empty folder or one created by JAMSlip.
  - Downloads only over HTTPS from Microsoft hosts (*.windowsupdate.com, *.microsoft.com).
  - Every update package must match the SHA-1 the Microsoft Update Catalog publishes and is checked for
    a valid Microsoft Authenticode signature (a bad or non-Microsoft signature stops the run).
  - Executed scripts and installers - Make2023BootableMedia.ps1, the Defender kit script, adksetup.exe -
    must carry a valid Microsoft signature (checked on the copy that is run, inside the work folder).
  - The GUI reviews a fixed plan (exact files and URLs); the run applies only that plan.
  - Child-process arguments go through one quoting helper that rejects embedded quotes.
  - Keep JAMSlip-gui.ps1 somewhere only you or administrators can write to (for example
    C:\Tools\JAMSlip): anyone who can edit it can run code as administrator the next time you use it.

TROUBLESHOOTING
  Logs: <work folder>\logs (run-*.log = full transcript, dism-*.log, oscdimg/make2023/adk *.log) and
        <work folder>\gui (what the Log tab showed, per job). The Open logs folder button opens them.
  After a crash, just run again: images left mounted are discarded automatically
  (or: .\JAMSlip-gui.ps1 -SourceIso <iso> -CleanupOnly).
  Test new media in a VM first - one Core and one Desktop Experience edition (or Home and Pro), and a
  VM with Secure Boot for the PCA2023 ISO.
  USB sticks: install.wim is larger than 4 GB - split it with dism /Split-Image for FAT32.
'@

#endregion

#region ==== Embedded: Microsoft's Make2023BootableMedia.ps1 =============================================
# Microsoft's "Windows UEFI CA 2023" media script v1.4, exactly as published (Authenticode-signed by
# Microsoft), from https://go.microsoft.com/fwlink/?linkid=2312820 / github.com/microsoft/secureboot_objects.
# Used only when the latest copy can't be downloaded. It is written to the protected work folder and its
# Microsoft signature is verified before it runs. SHA-256 of the file: 8F8E56DD271D1D12F8FA584D126A1DDD9FD8623538433143F523212B97DE25EA
#
# License of the embedded file:
# Secure Boot Objects
#
# Copyright (C) Microsoft Corporation. All rights reserved.
#
# SPDX-License-Identifier: BSD-2-Clause-Patent
#
# Redistribution and use in source and binary forms, with or without modification, are permitted provided that the
# following conditions are met:
#
# 1. Redistributions of source code must retain the above copyright notice, this list of conditions and the following
#    disclaimer.
#
# 2. Redistributions in binary form must reproduce the above copyright notice, this list of conditions and the following
#    disclaimer in the documentation and/or other materials provided with the distribution.
#
# Subject to the terms and conditions of this license, each copyright holder and contributor hereby grants to those
# receiving rights under this license a perpetual, worldwide, non-exclusive, no-charge, royalty-free, irrevocable
# (except for failure to satisfy the conditions of this license) patent license to make, have made, use, offer to sell,
# sell, import, and otherwise transfer this software, where such license applies only to those patent claims, already
# acquired or hereafter acquired, licensable by such copyright holder or contributor that are necessarily infringed by:
#
# (a) their Contribution(s) (the licensed copyrights of copyright holders and non-copyrightable additions of
#     contributors, in source or binary form) alone; or
#
# (b) combination of their Contribution(s) with the work of authorship to which such Contribution(s) was added by such
#     copyright holder or contributor, if, at the time the Contribution is added, such addition causes such combination
#     to be necessarily infringed. The patent license shall not apply to any other combinations which include the
#     Contribution.
#
# Except as expressly stated above, no rights or licenses from any copyright holder or contributor is granted under this
# license, whether expressly, by implication, estoppel or otherwise.
#
# DISCLAIMER
#
# THIS SOFTWARE IS PROVIDED BY THE COPYRIGHT HOLDERS AND CONTRIBUTORS "AS IS" AND ANY EXPRESS OR IMPLIED WARRANTIES,
# INCLUDING, BUT NOT LIMITED TO, THE IMPLIED WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE ARE
# DISCLAIMED. IN NO EVENT SHALL THE COPYRIGHT HOLDERS OR CONTRIBUTORS BE LIABLE FOR ANY DIRECT, INDIRECT, INCIDENTAL,
# SPECIAL, EXEMPLARY, OR CONSEQUENTIAL DAMAGES (INCLUDING, BUT NOT LIMITED TO, PROCUREMENT OF SUBSTITUTE GOODS OR
# SERVICES; LOSS OF USE, DATA, OR PROFITS; OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND ON ANY THEORY OF LIABILITY,
# WHETHER IN CONTRACT, STRICT LIABILITY, OR TORT (INCLUDING NEGLIGENCE OR OTHERWISE) ARISING IN ANY WAY OUT OF THE USE OF
# THIS SOFTWARE, EVEN IF ADVISED OF THE POSSIBILITY OF SUCH DAMAGE.

$EmbeddedMake2023Sha256 = '8F8E56DD271D1D12F8FA584D126A1DDD9FD8623538433143F523212B97DE25EA'
$EmbeddedMake2023Base64 = @'
PCMNCi5TWU5PUFNJUw0KICAgIE1pY3Jvc29mdCAnV2luZG93cyBVRUZJIENBIDIwMjMnIE1lZGlhIFVwZGF0ZSBTY3JpcHQNCg0K
LkRFU0NSSVBUSU9ODQogICAgVGhpcyBzY3JpcHQgdXBkYXRlcyBXaW5kb3dzIG1lZGlhIHRvIHVzZSBib290IGJpbmFyaWVzIHNp
Z25lZCB3aXRoIHRoZSAnV2luZG93cyBVRUZJIENBIDIwMjMnIGNlcnRpZmljYXRlLg0KDQouTk9URVMNCiAgICBGaWxlIE5hbWUg
IDogTWFrZTIwMjNCb290YWJsZU1lZGlhLnBzMQ0KICAgIEF1dGhvciAgICAgOiBNaWNyb3NvZnQgQ29ycG9yYXRpb24NCiAgICBW
ZXJzaW9uICAgIDogMS40DQogICAgRGF0ZSAgICAgICA6IDIwMjYtMDMtMTMNCg0KLkxJQ0VOU0UNCiAgICBMaWNlbnNlZCB1bmRl
ciB0aGUgQlNEIExpY2Vuc2UuIFNlZSBMaWNlbnNlLnR4dCBpbiB0aGUgcHJvamVjdCByb290IGZvciBmdWxsIGxpY2Vuc2UgaW5m
b3JtYXRpb24uDQoNCi5DT1BZUklHSFQNCiAgICBDb3B5cmlnaHQgKGMpIE1pY3Jvc29mdCBDb3Jwb3JhdGlvbi4gQWxsIHJpZ2h0
cyByZXNlcnZlZC4NCiM+DQoNCnBhcmFtICgNCg0KICAgIFtQYXJhbWV0ZXIoUG9zaXRpb249MCxtYW5kYXRvcnk9JHRydWUpXQ0K
CVtzdHJpbmddICRNZWRpYVBhdGgsDQoNCglbVmFsaWRhdGVTZXQoIklTTyIsICJVU0IiLCAiTE9DQUwiLCBJZ25vcmVDYXNlPSR0
cnVlKV0NCglbUGFyYW1ldGVyKFBvc2l0aW9uID0gMSwgTWFuZGF0b3J5PSRmYWxzZSldDQoJW3N0cmluZ10gJFRhcmdldFR5cGUs
DQoNCglbUGFyYW1ldGVyKFBvc2l0aW9uID0gMixtYW5kYXRvcnk9JGZhbHNlKV0NCglbc3RyaW5nXSAkSVNPUGF0aCwNCg0KCVtQ
YXJhbWV0ZXIoUG9zaXRpb24gPSAzLG1hbmRhdG9yeT0kZmFsc2UpXQ0KICAgIFtzdHJpbmddICRVU0JEcml2ZSwNCg0KICAgIFtQ
YXJhbWV0ZXIoUG9zaXRpb24gPSA0LG1hbmRhdG9yeT0kZmFsc2UpXQ0KICAgIFtzdHJpbmddICRGaWxlU3lzdGVtLA0KDQogICAg
W1BhcmFtZXRlcihQb3NpdGlvbiA9IDUsIE1hbmRhdG9yeT0kZmFsc2UpXQ0KICAgIFtzdHJpbmddICROZXdNZWRpYVBhdGgsDQoN
CiAgICBbUGFyYW1ldGVyKFBvc2l0aW9uID0gNiwgTWFuZGF0b3J5PSRmYWxzZSldDQogICAgW3N0cmluZ10gJFN0YWdpbmdEaXIs
DQoNCiAgICBbUGFyYW1ldGVyKFBvc2l0aW9uID0gNywgTWFuZGF0b3J5PSRmYWxzZSldDQogICAgW2Jvb2xdICREZWJ1Z09uID0g
JGZhbHNlDQopDQoNCmZ1bmN0aW9uIEdldC1UUyB7IHJldHVybiAiezA6SEg6bW06c3N9IiAtZiBbRGF0ZVRpbWVdOjpOb3cgfQ0K
DQpmdW5jdGlvbiBTaG93LVVzYWdlIHsNCiAgICAkc2NyaXB0TmFtZSA9ICRnbG9iYWw6U2NyaXB0TmFtZQ0KICAgIFdyaXRlLUhv
c3QgIlVzYWdlOmByYG4kc2NyaXB0TmFtZSAtTWVkaWFQYXRoIDxwYXRoPiAtVGFyZ2V0VHlwZSA8dHlwZT4gLUlTT1BhdGggPHBh
dGg+IC1VU0JEcml2ZSA8ZHJpdmU6PiAtRmlsZVN5c3RlbSA8dHlwZT4gLU5ld01lZGlhUGF0aCA8cGF0aD4gLVN0YWdpbmdEaXIg
PHBhdGg+IiAtRm9yZWdyb3VuZENvbG9yIEJsdWUNCiAgICBXcml0ZS1Ib3N0ICIgIC1NZWRpYVBhdGggPHBhdGg+IFRoZSBwYXRo
IHRvIHRoZSBtZWRpYSBmb2xkZXIgb3IgSVNPIGZpbGUgdG8gYmUgdXNlZCBhcyBiYXNlbGluZS4iDQogICAgV3JpdGUtSG9zdCAi
ICAtVGFyZ2V0VHlwZSA8dHlwZT4gVGhlIHR5cGUgb2YgbWVkaWEgdG8gYmUgY3JlYXRlZCAoSVNPLCBVU0IsIG9yIExPQ0FMKS4i
DQogICAgV3JpdGUtSG9zdCAiICAgICAgICBJU086IENvbnZlcnQgbWVkaWEgc3BlY2lmaWVkIGluIC1NZWRpYVBhdGggdG8gMjAy
MyBib290YWJsZSBJU08gZmlsZS4gVGFyZ2V0cyAtSVNPUGF0aC4iDQogICAgV3JpdGUtSG9zdCAiICAgICAgICBVU0I6IENvbnZl
cnQgbWVkaWEgc3BlY2lmaWVkIGluIC1NZWRpYVBhdGggdG8gMjAyMyBib290YWJsZSBpbWFnZSBhbmQgd3JpdGVzIGl0IHRvIC1V
U0JEcml2ZS4iDQogICAgV3JpdGUtSG9zdCAiICAgICAgICBMT0NBTDogQ29udmVydCBtZWRpYSBzcGVjaWZpZWQgaW4gLU1lZGlh
UGF0aCB0byAyMDIzIGJvb3RhYmxlIGltYWdlIGNvcGllZCB0byAtTmV3TWVkaWFQYXRoLiINCiAgICBXcml0ZS1Ib3N0ICIgIC1J
U09QYXRoIDxwYXRoPiBUaGUgcGF0aCB0byB0aGUgbmV3IElTTyBmaWxlIHRvIGJlIGNyZWF0ZWQgZnJvbSAtTWVkaWFQYXRoLiIN
CiAgICBXcml0ZS1Ib3N0ICIgIC1VU0JEcml2ZSA8ZHJpdmU6PiBUaGUgZHJpdmUgbGV0dGVyIHRvIGEgdGFyZ2V0IFVTQiBkcml2
ZSAoZXhhbXBsZSBFOikuIg0KICAgIFdyaXRlLUhvc3QgIiAgLUZpbGVTeXN0ZW0gPHR5cGU+IE9wdGlvbmFsLiBUaGUgZmlsZSBz
eXN0ZW0gdG8gZm9ybWF0IHRoZSBVU0IgZHJpdmUgd2l0aCAoRkFUMzIgb3IgRXhGQVQpLiBEZWZhdWx0IGlzIEZBVDMyLiINCiAg
ICBXcml0ZS1Ib3N0ICIgIC1OZXdNZWRpYVBhdGggPHBhdGg+IFJlcXVpcmVkIGZvciBMT0NBTCBUYXJnZXRUeXBlLiAtTWVkaWFQ
YXRoIGNvbnRlbnQgaXMgZHVwbGljYXRlZCBoZXJlIGFuZCB0aGVuIHVwZGF0ZWQuIg0KICAgIFdyaXRlLUhvc3QgIiAgLVN0YWdp
bmdEaXIgKG9wdGlvbmFsKSA8cGF0aD4gT3ZlcnJpZGVzIGRlZmF1bHQgdGVtcCBzdGFnaW5nIHBhdGggdXNlZCBieSB0aGlzIHNj
cmlwdC4gU3lzdGVtICVURU1QJSB1c2VkIGJ5IGRlZmF1bHQgd2l0aCByYW5kb20gc3ViZm9sZGVyLiINCiAgICBXcml0ZS1Ib3N0
ICIiDQogICAgV3JpdGUtSG9zdCAiRXhhbXBsZXM6Ig0KICAgIFdyaXRlLUhvc3QgIiRzY3JpcHROYW1lIC1NZWRpYVBhdGggQzpc
TWVkaWFcV2luMTBNZWRpYSAtVGFyZ2V0VHlwZSBJU08gLUlTT1BhdGggQzpcTWVkaWFcV2luMTBfVXBkYXRlZC5pc28iDQogICAg
V3JpdGUtSG9zdCAiJHNjcmlwdE5hbWUgLU1lZGlhUGF0aCBDOlxNZWRpYVxXaW4xMS5pc28gLVRhcmdldFR5cGUgSVNPIC1JU09Q
YXRoIEM6XE1lZGlhXFdpbjExX1VwZGF0ZWQuaXNvIg0KICAgIFdyaXRlLUhvc3QgIiRzY3JpcHROYW1lIC1NZWRpYVBhdGggXFxz
ZXJ2ZXJcc2hhcmVcV2luMTFfTWVkaWEgLVRhcmdldFR5cGUgSVNPIC1JU09QYXRoIEM6XE1lZGlhXFdpbjExX1VwZGF0ZWQuaXNv
Ig0KICAgIFdyaXRlLUhvc3QgIiRzY3JpcHROYW1lIC1NZWRpYVBhdGggXFxzZXJ2ZXJcc2hhcmVcV2luMTEuaXNvIC1UYXJnZXRU
eXBlIElTTyAtSVNPUGF0aCBDOlxNZWRpYVxXaW4xMV9VcGRhdGVkLmlzbyINCiAgICBXcml0ZS1Ib3N0ICIkc2NyaXB0TmFtZSAt
TWVkaWFQYXRoIEM6XE1lZGlhXFdpbjExMjRIMiAtVGFyZ2V0VHlwZSBVU0IgLVVTQkRyaXZlIEg6Ig0KICAgIFdyaXRlLUhvc3Qg
IiRzY3JpcHROYW1lIC1NZWRpYVBhdGggQzpcTWVkaWFcV2luMTEuaXNvIC1UYXJnZXRUeXBlIFVTQiAtVVNCRHJpdmUgRToiDQog
ICAgV3JpdGUtSG9zdCAiJHNjcmlwdE5hbWUgLU1lZGlhUGF0aCBDOlxNZWRpYVxXaW4xMTI0SDIgLVRhcmdldFR5cGUgTE9DQUwg
LU5ld01lZGlhUGF0aCBDOlxNZWRpYVxXaW4xMTI0SDJfVXBkYXRlZCINCiAgICBXcml0ZS1Ib3N0ICIkc2NyaXB0TmFtZSAtTWVk
aWFQYXRoIEg6XE1lZGlhXFdpbjExLmlzbyAtVGFyZ2V0VHlwZSBMT0NBTCAtTmV3TWVkaWFQYXRoIFI6XFdpbjExX1VwZGF0ZWQi
DQogICAgV3JpdGUtSG9zdCAiJHNjcmlwdE5hbWUgLU1lZGlhUGF0aCBDOlxNZWRpYVxXaW4xMTI0SDIgLVRhcmdldFR5cGUgSVNP
IC1JU09QYXRoIEM6XE1lZGlhXFdpbjExMjRIMl9VcGRhdGVkLmlzbyAtU3RhZ2luZ0RpciBDOlxUZW1wXFdpbjExMjRIMiINCiAg
ICBXcml0ZS1Ib3N0ICJgcmBuSU1QT1JUQU5UISBZb3UgbXVzdCBwcm92aWRlIHRoaXMgc2NyaXB0IHdpdGggYSBtZWRpYSBzb3Vy
Y2UgKC1NZWRpYVBhdGgpIHdoaWNoIGhhcyB0aGUgbGF0ZXN0IDIwMjQtNEIgKG9yIGxhdGVyKSB1cGRhdGVzIGluY2x1ZGVkIWBy
YG4iIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQp9DQoNCmZ1bmN0aW9uIFNob3ctQURLLVJlcSB7DQogICAgV3JpdGUtSG9zdCAiVGhl
IFdpbmRvd3MgQURLIG11c3QgYmUgaW5zdGFsbGVkIG9uIHRoZSBzeXN0ZW0gaWYgdHJ5aW5nIHRvIGNyZWF0ZSBJU08gbWVkaWEu
IEF2YWlsYWJsZSBhdCBodHRwczovL2FrYS5tcy9hZGsiIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgV3JpdGUtSG9zdCAiQWZ0
ZXIgaW5zdGFsbCwgb3BlbiBhbiBhZG1pbi1lbGV2YXRlZCAnRGVwbG95IGFuZCBJbWFnaW5nIFRvb2xzIEVudmlyb25tZW50JyBj
b21tYW5kIHByb21wdCBwcm92aWRlZCB3aXRoIHRoZSBBREsuIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgIFdyaXRlLUhvc3Qg
IlRoZW4gcnVuIFBvd2VyU2hlbGwgZnJvbSB0aGlzIGNvbW1hbmQgcHJvbXB0IGFuZCB5b3Ugc2hvdWxkIGJlIGdvb2QgdG8gZ28u
YHJgbiIgLUZvcmVncm91bmRDb2xvciBSZWQNCn0NCg0KZnVuY3Rpb24gRG93bmxvYWQtT3NjZGltZyB7DQogICAgPCMNCiAgICAu
U1lOT1BTSVMNCiAgICAgICAgRG93bmxvYWRzIG9zY2RpbWcuZXhlIGZyb20gdGhlIE1pY3Jvc29mdCBwdWJsaWMgc3ltYm9sIHNl
cnZlciBmb3IgdGhlIGN1cnJlbnQgYXJjaGl0ZWN0dXJlLiBUaGVzZSBhcmUgbm90IHNpZ25lZCBzbyANCiAgICAgICAgdGhleSBh
cmUgdmFsaWRhdGVkIGFnYWluc3Qga25vd24gU0hBMjU2IGhhc2hlcyBiZWZvcmUgYmVpbmcgdXNlZC4gDQogICAgLk9VVFBVVFMN
CiAgICAgICAgVGhlIGZpbGUgcGF0aCB0byB0aGUgZG93bmxvYWRlZCBvc2NkaW1nLmV4ZSwgb3IgJG51bGwgb24gZmFpbHVyZS4N
CiAgICAjPg0KDQogICAgJGFyY2hVcmxzID0gQHsNCiAgICAgICAgIkFNRDY0IiA9ICJodHRwczovL21zZGwubWljcm9zb2Z0LmNv
bS9kb3dubG9hZC9zeW1ib2xzL29zY2RpbWcuZXhlLzlGMDFBRkI3NjUwMDAvb3NjZGltZy5leGUiDQogICAgICAgICJBUk02NCIg
PSAiaHR0cHM6Ly9tc2RsLm1pY3Jvc29mdC5jb20vZG93bmxvYWQvc3ltYm9scy9vc2NkaW1nLmV4ZS8yMjY3QkYyQzY2MDAwL29z
Y2RpbWcuZXhlIg0KICAgICAgICAieDg2IiAgID0gImh0dHBzOi8vbXNkbC5taWNyb3NvZnQuY29tL2Rvd25sb2FkL3N5bWJvbHMv
b3NjZGltZy5leGUvQ0ZCQ0M5M0E2MDAwMC9vc2NkaW1nLmV4ZSINCiAgICB9DQoNCiAgICAkYXJjaCA9ICRlbnY6UFJPQ0VTU09S
X0FSQ0hJVEVDVFVSRQ0KICAgIGlmICgtbm90ICRhcmNoVXJscy5Db250YWluc0tleSgkYXJjaCkpIHsNCiAgICAgICAgV3JpdGUt
SG9zdCAiVW5zdXBwb3J0ZWQgYXJjaGl0ZWN0dXJlIFskYXJjaF0gZm9yIG9zY2RpbWcgZG93bmxvYWQuIiAtRm9yZWdyb3VuZENv
bG9yIFJlZA0KICAgICAgICByZXR1cm4gJG51bGwNCiAgICB9DQoNCiAgICAkdXJsID0gJGFyY2hVcmxzWyRhcmNoXQ0KICAgICRl
eHBlY3RlZEhhc2ggPSAkZ2xvYmFsOm9zY2RpbWdfa25vd25faGFzaGVzWyRhcmNoXQ0KICAgICRkZXN0UGF0aCA9IEpvaW4tUGF0
aCAtUGF0aCAkZW52OlRFTVAgLUNoaWxkUGF0aCAib3NjZGltZy5leGUiDQoNCiAgICBXcml0ZS1Ib3N0ICJEb3dubG9hZGluZyBv
c2NkaW1nLmV4ZSBmb3IgWyRhcmNoXSBmcm9tIE1pY3Jvc29mdCBzeW1ib2wgc2VydmVyLi4uIiAtRm9yZWdyb3VuZENvbG9yIEJs
dWUNCiAgICBXcml0ZS1EYmctSG9zdCAiRG93bmxvYWQgVVJMOiAkdXJsIg0KICAgIFdyaXRlLURiZy1Ib3N0ICJEZXN0aW5hdGlv
bjogJGRlc3RQYXRoIg0KDQogICAgJHRtcERvd25sb2FkUGF0aCA9ICIkZGVzdFBhdGguZG93bmxvYWQiDQogICAgdHJ5IHsNCiAg
ICAgICAgSW52b2tlLVdlYlJlcXVlc3QgLVVyaSAkdXJsIC1PdXRGaWxlICR0bXBEb3dubG9hZFBhdGggLVVzZUJhc2ljUGFyc2lu
ZyAtRXJyb3JBY3Rpb24gU3RvcA0KICAgIH0gY2F0Y2ggew0KICAgICAgICBXcml0ZS1Ib3N0ICJGYWlsZWQgdG8gZG93bmxvYWQg
b3NjZGltZy5leGU6ICQoJF8uRXhjZXB0aW9uLk1lc3NhZ2UpIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICBSZW1vdmUt
SXRlbSAtUGF0aCAkdG1wRG93bmxvYWRQYXRoIC1Gb3JjZSAtRXJyb3JBY3Rpb24gU2lsZW50bHlDb250aW51ZQ0KICAgICAgICBy
ZXR1cm4gJG51bGwNCiAgICB9DQoNCiAgICBpZiAoLW5vdCAoVGVzdC1QYXRoICR0bXBEb3dubG9hZFBhdGgpKSB7DQogICAgICAg
IFdyaXRlLUhvc3QgIkRvd25sb2FkIGFwcGVhcmVkIHRvIHN1Y2NlZWQgYnV0IGZpbGUgbm90IGZvdW5kIGF0IFskdG1wRG93bmxv
YWRQYXRoXS4iIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgIHJldHVybiAkbnVsbA0KICAgIH0NCg0KICAgICMgVmFsaWRh
dGUgZG93bmxvYWRlZCBmaWxlIGFnYWluc3Qga25vd24gU0hBMjU2IGhhc2gNCiAgICAkYWN0dWFsSGFzaCA9IChHZXQtRmlsZUhh
c2ggLVBhdGggJHRtcERvd25sb2FkUGF0aCAtQWxnb3JpdGhtIFNIQTI1NikuSGFzaA0KICAgIGlmICgkYWN0dWFsSGFzaCAtbmUg
JGV4cGVjdGVkSGFzaCkgew0KICAgICAgICBXcml0ZS1Ib3N0ICJEb3dubG9hZGVkIG9zY2RpbWcuZXhlIGZhaWxlZCBpbnRlZ3Jp
dHkgY2hlY2suIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICBXcml0ZS1Ib3N0ICJFeHBlY3RlZCBTSEEyNTY6ICRleHBl
Y3RlZEhhc2giIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgIFdyaXRlLUhvc3QgIkFjdHVhbCBTSEEyNTY6ICAgJGFjdHVh
bEhhc2giIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgIFJlbW92ZS1JdGVtIC1QYXRoICR0bXBEb3dubG9hZFBhdGggLUZv
cmNlIC1FcnJvckFjdGlvbiBTaWxlbnRseUNvbnRpbnVlDQogICAgICAgIHJldHVybiAkbnVsbA0KICAgIH0NCiAgICBXcml0ZS1E
YmctSG9zdCAiU0hBMjU2IGhhc2ggdmVyaWZpZWQ6ICRhY3R1YWxIYXNoIg0KDQogICAgIyBNb3ZlIHZhbGlkYXRlZCBmaWxlIGlu
dG8gcGxhY2UNCiAgICBNb3ZlLUl0ZW0gLVBhdGggJHRtcERvd25sb2FkUGF0aCAtRGVzdGluYXRpb24gJGRlc3RQYXRoIC1Gb3Jj
ZQ0KDQogICAgJGZpbGVTaXplID0gKEdldC1JdGVtICRkZXN0UGF0aCkuTGVuZ3RoDQogICAgV3JpdGUtSG9zdCAiU3VjY2Vzc2Z1
bGx5IGRvd25sb2FkZWQgb3NjZGltZy5leGUgKCRmaWxlU2l6ZSBieXRlcykgdG8gWyRkZXN0UGF0aF0iIC1Gb3JlZ3JvdW5kQ29s
b3IgR3JlZW4NCiAgICByZXR1cm4gJGRlc3RQYXRoDQp9DQoNCmZ1bmN0aW9uIERlYnVnLVBhdXNlIHsNCg0KICAgIGlmICgkZ2xv
YmFsOkRiZ19QYXVzZSkgew0KICAgICAgICBXcml0ZS1Ib3N0ICJQcmVzcyBhbnkga2V5IHRvIGNvbnRpbnVlIg0KICAgICAgICAk
bnVsbCA9ICRIb3N0LlVJLlJhd1VJLlJlYWRLZXkoIk5vRWNobyxJbmNsdWRlS2V5RG93biIpDQogICAgfQ0KICAgIHJldHVybg0K
fQ0KDQojIFJvdXRpbmUgdG8gaGVscCB3aXRoIHNjcmlwdCBkZWJ1Z2dpbmcNCmZ1bmN0aW9uIFdyaXRlLURiZy1Ib3N0IHsNCiAg
ICBpZiAoJGdsb2JhbDpEYmdfT3V0cHV0KSB7DQogICAgICAgIFdyaXRlLUhvc3QgIiQoR2V0LVRTKTogW0RCR10gJGFyZ3MiIC1G
b3JlZ3JvdW5kQ29sb3IgRGFya01hZ2VudGENCiAgICB9DQp9DQoNCmZ1bmN0aW9uIEV4ZWN1dGUtQ2xlYW51cCB7DQoNCiAgICAj
IFBhdXNlIGhlcmUgdG8gYWxsb3cgdGhlIHVzZXIgdG8gc2VlIHRoZSBtb3VudGVkIFdJTQ0KICAgIERlYnVnLVBhdXNlDQoNCiAg
ICBXcml0ZS1EYmctSG9zdCAiQ2xlYW5pbmcgdXAiDQoNCiAgICBpZiAoJGdsb2JhbDpXSU1fTW91bnRfUGF0aCkgew0KICAgICAg
ICBXcml0ZS1EYmctSG9zdCAiRGlzbW91bnRpbmcgWyRnbG9iYWw6V0lNX01vdW50X1BhdGhdIg0KICAgICAgICB0cnkgew0KICAg
ICAgICAgICAgRGlzbW91bnQtV2luZG93c0ltYWdlIC1QYXRoICRnbG9iYWw6V0lNX01vdW50X1BhdGggLURpc2NhcmQgLUVycm9y
QWN0aW9uIHN0b3AgfCBPdXQtTnVsbA0KICAgICAgICAgICAgdHJ5IHsNCiAgICAgICAgICAgICAgICBXcml0ZS1EYmctSG9zdCAi
UmVtb3ZpbmcgV0lNIG1vdW50IHBhdGggWyRnbG9iYWw6V0lNX01vdW50X1BhdGhdIg0KICAgICAgICAgICAgICAgIFJlbW92ZS1J
dGVtIC1QYXRoICRnbG9iYWw6V0lNX01vdW50X1BhdGggLVJlY3Vyc2UgLUZvcmNlIC1FcnJvckFjdGlvbiBzdG9wIHwgT3V0LU51
bGwNCiAgICAgICAgICAgIH0gY2F0Y2ggew0KICAgICAgICAgICAgICAgIFdyaXRlLUhvc3QgIkZhaWxlZCB0byByZW1vdmUgV0lN
IG1vdW50IHBhdGggWyRnbG9iYWw6V0lNX01vdW50X1BhdGhdIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICAgICAgICAg
IFdyaXRlLUhvc3QgJF8uRXhjZXB0aW9uLk1lc3NhZ2UgLUZvcmVncm91bmRDb2xvciBSZWQNCiAgICAgICAgICAgIH0NCiAgICAg
ICAgfSBjYXRjaCB7DQogICAgICAgICAgICBXcml0ZS1Ib3N0ICJGYWlsZWQgdG8gZGlzbW91bnQgV0lNIFskZ2xvYmFsOldJTV9N
b3VudF9QYXRoXSIgLUZvcmVncm91bmRDb2xvciBSZWQNCiAgICAgICAgICAgIFdyaXRlLUhvc3QgJF8uRXhjZXB0aW9uLk1lc3Nh
Z2UgLUZvcmVncm91bmRDb2xvciBSZWQNCiAgICAgICAgfQ0KICAgIH0NCg0KICAgIGlmICgkZ2xvYmFsOklTT19Nb3VudF9QYXRo
KSB7DQogICAgICAgIFdyaXRlLURiZy1Ib3N0ICJEaXNtb3VudGluZyBbJGdsb2JhbDpJU09fTW91bnRfUGF0aF0iDQoNCiAgICAg
ICAgdHJ5IHsNCiAgICAgICAgICAgIERpc21vdW50LURpc2tJbWFnZSAtSW1hZ2VQYXRoICRnbG9iYWw6SVNPX01vdW50X1BhdGgg
LUVycm9yQWN0aW9uIHN0b3AgfCBPdXQtTnVsbA0KICAgICAgICB9IGNhdGNoIHsNCiAgICAgICAgICAgIFdyaXRlLUhvc3QgIkZh
aWxlZCB0byBkaXNtb3VudCBJU08gWyRnbG9iYWw6SVNPX01vdW50X1BhdGhdIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAg
ICAgICAgV3JpdGUtSG9zdCAkXy5FeGNlcHRpb24uTWVzc2FnZSAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICB9DQogICAg
fQ0KDQogICAgaWYgKCRnbG9iYWw6U3RhZ2luZ0Rpcl9DcmVhdGVkIC1lcSAkdHJ1ZSkgew0KICAgICAgICBXcml0ZS1EYmctSG9z
dCAiUmVtb3Zpbmcgc3RhZ2luZyBkaXJlY3RvcnkgWyRnbG9iYWw6U3RhZ2luZ19EaXJlY3RvcnlfUGF0aF0iDQogICAgICAgIHRy
eSB7DQogICAgICAgICAgICBSZW1vdmUtSXRlbSAtUGF0aCAkZ2xvYmFsOlN0YWdpbmdfRGlyZWN0b3J5X1BhdGggLVJlY3Vyc2Ug
LUZvcmNlIC1FcnJvckFjdGlvbiBzdG9wIHwgT3V0LU51bGwNCiAgICAgICAgfSBjYXRjaCB7DQogICAgICAgICAgICBXcml0ZS1I
b3N0ICJGYWlsZWQgdG8gcmVtb3ZlIFskZ2xvYmFsOlN0YWdpbmdfRGlyZWN0b3J5X1BhdGhdIiAtRm9yZWdyb3VuZENvbG9yIFJl
ZA0KICAgICAgICAgICAgV3JpdGUtSG9zdCAkXy5FeGNlcHRpb24uTWVzc2FnZSAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAg
ICB9DQogICAgfQ0KfQ0KDQpmdW5jdGlvbiBWYWxpZGF0ZS1SZXF1aXJlbWVudHMgew0KICAgIHBhcmFtICgNCiAgICAgICAgW3N0
cmluZ10gJFRhcmdldFR5cGUNCiAgICApDQoNCiAgICAjIElmIHRoZSB0YXJnZXQgdHlwZSBpcyBJU08sIGNoZWNrIGZvciB0aGUg
cmVxdWlyZWQgc3VwcG9ydCB0b29scyBmcm9tIHRoZSBBREsNCiAgICBpZiAoJFRhcmdldFR5cGUgLWVxICJJU08iKSB7DQoNCiAg
ICAgICAgV3JpdGUtSG9zdCAiQ2hlY2tpbmcgZm9yIHJlcXVpcmVkIHN1cHBvcnQgdG9vbHMiIC1Gb3JlZ3JvdW5kQ29sb3IgQmx1
ZQ0KICAgICAgICAjIENoZWNrIGlmIHRoZSBzY3JpcHQgaXMgcnVubmluZyB3aXRoIGFkbWluaXN0cmF0aXZlIHByaXZpbGVnZXMN
CiAgICAgICAgaWYgKC1ub3QgKFtTZWN1cml0eS5QcmluY2lwYWwuV2luZG93c1ByaW5jaXBhbF0gW1NlY3VyaXR5LlByaW5jaXBh
bC5XaW5kb3dzSWRlbnRpdHldOjpHZXRDdXJyZW50KCkpLklzSW5Sb2xlKFtTZWN1cml0eS5QcmluY2lwYWwuV2luZG93c0J1aWx0
SW5Sb2xlXSAiQWRtaW5pc3RyYXRvciIpKSB7DQogICAgICAgICAgICBXcml0ZS1Ib3N0ICJZb3UgZG8gbm90IGhhdmUgQWRtaW5p
c3RyYXRvciByaWdodHMgdG8gcnVuIHRoaXMgc2NyaXB0LmBuUGxlYXNlIHJlLXJ1biB0aGlzIHNjcmlwdCBhcyBhbiBBZG1pbmlz
dHJhdG9yLiIgLUZvcmVncm91bmRDb2xvciBSZWQNCiAgICAgICAgICAgIGV4aXQNCiAgICAgICAgfQ0KICAgICAgICAjIExvb2sg
Zm9yIHRoZSBvc2NkaW1nLmV4ZSB0b29sIGluIHRoZSBjb21tb25seSB1c2VkIGluc3RhbGwgcGF0aCBmb3IgdGhlIEFESy4NCiAg
ICAgICAgJGFka09zQ2RJbWdQYXRoID0gIlxXaW5kb3dzIEtpdHNcMTBcQXNzZXNzbWVudCBhbmQgRGVwbG95bWVudCBLaXRcRGVw
bG95bWVudCBUb29sc1xhbWQ2NFxPc2NkaW1nXG9zY2RpbWcuZXhlIg0KICAgICAgICAkcHJvZ0ZpbGVzUGF0aCA9IEdldC1DaGls
ZEl0ZW0gIkVudjpQcm9ncmFtRmlsZXMoeDg2KSINCiAgICAgICAgaWYgKCRwcm9nRmlsZXNQYXRoIC1uZSAkbnVsbCkgew0KICAg
ICAgICAgICAgJGV4ZWN1dGFibGVQYXRoID0gSm9pbi1QYXRoIC1QYXRoICRwcm9nRmlsZXNQYXRoLlZhbHVlIC1DaGlsZFBhdGgg
JGFka09zQ2RJbWdQYXRoDQogICAgICAgICAgICBpZiAoVGVzdC1QYXRoIC1QYXRoICRleGVjdXRhYmxlUGF0aCkgew0KICAgICAg
ICAgICAgICAgIFdyaXRlLURiZy1Ib3N0ICJGb3VuZCBbb3NjZGltZy5leGVdIGluIFskZXhlY3V0YWJsZVBhdGhdIg0KICAgICAg
ICAgICAgICAgICRnbG9iYWw6b3NjZGltZ19leGUgPSAkZXhlY3V0YWJsZVBhdGgNCiAgICAgICAgICAgICAgICByZXR1cm4gJHRy
dWUNCiAgICAgICAgICAgIH0NCiAgICAgICAgICAgIFdyaXRlLURiZy1Ib3N0ICJbb3NjZGltZy5leGVdIG5vdCBmb3VuZCBpbiBb
JGV4ZWN1dGFibGVQYXRoXSINCiAgICAgICAgfQ0KICAgICAgICAjIEZpbmFsIGF0dGVtcHQgdG8gZmluZCBvc2NkaW1nLmV4ZSBp
biB0aGUgc3lzdGVtIFBBVEgNCiAgICAgICAgJGV4ZWN1dGFibGVQYXRoID0gKHdoZXJlLmV4ZSBvc2NkaW1nLmV4ZSAyPiRudWxs
KQ0KICAgICAgICBpZiAoJG51bGwgLWVxICRleGVjdXRhYmxlUGF0aCkgew0KICAgICAgICAgICAgIyBTZWUgaWYgb3NjZGltZy5l
eGUgZXhpc3RzIGluIHRoZSBjdXJyZW50IHdvcmtpbmcgZGlyZWN0b3J5DQogICAgICAgICAgICAkZXhlY3V0YWJsZVBhdGggPSBK
b2luLVBhdGggLVBhdGggJFBXRC5QYXRoIC1DaGlsZFBhdGggIm9zY2RpbWcuZXhlIg0KICAgICAgICAgICAgaWYgKC1ub3QgKFRl
c3QtUGF0aCAtUGF0aCAkZXhlY3V0YWJsZVBhdGgpKSB7DQogICAgICAgICAgICAgICAgV3JpdGUtRGJnLUhvc3QgIltvc2NkaW1n
LmV4ZV0gbm90IGZvdW5kIGluIFskUFdEXSBvciBpbiB0aGUgc3lzdGVtIFBBVEghIg0KDQogICAgICAgICAgICAgICAgIyBDaGVj
ayBpZiBvc2NkaW1nLmV4ZSB3YXMgcHJldmlvdXNseSBkb3dubG9hZGVkIHRvIHRoZSB0ZW1wIGRpcmVjdG9yeQ0KICAgICAgICAg
ICAgICAgICR0ZW1wT3NjZGltZyA9IEpvaW4tUGF0aCAtUGF0aCAkZW52OlRFTVAgLUNoaWxkUGF0aCAib3NjZGltZy5leGUiDQog
ICAgICAgICAgICAgICAgaWYgKFRlc3QtUGF0aCAtUGF0aCAkdGVtcE9zY2RpbWcpIHsNCiAgICAgICAgICAgICAgICAgICAgIyBW
YWxpZGF0ZSBoYXNoIGJlZm9yZSB0cnVzdGluZyBhIGNhY2hlZCBjb3B5IGZyb20gdXNlci13cml0YWJsZSB0ZW1wIGRpcg0KICAg
ICAgICAgICAgICAgICAgICAkZXhwZWN0ZWRIYXNoID0gJGdsb2JhbDpvc2NkaW1nX2tub3duX2hhc2hlc1skZW52OlBST0NFU1NP
Ul9BUkNISVRFQ1RVUkVdDQogICAgICAgICAgICAgICAgICAgICRhY3R1YWxIYXNoID0gKEdldC1GaWxlSGFzaCAtUGF0aCAkdGVt
cE9zY2RpbWcgLUFsZ29yaXRobSBTSEEyNTYpLkhhc2gNCiAgICAgICAgICAgICAgICAgICAgaWYgKCRleHBlY3RlZEhhc2ggLWFu
ZCAkYWN0dWFsSGFzaCAtZXEgJGV4cGVjdGVkSGFzaCkgew0KICAgICAgICAgICAgICAgICAgICAgICAgV3JpdGUtRGJnLUhvc3Qg
IkZvdW5kIHByZXZpb3VzbHkgZG93bmxvYWRlZCBbb3NjZGltZy5leGVdIGluIFskdGVtcE9zY2RpbWddIHdpdGggdmFsaWQgaGFz
aCINCiAgICAgICAgICAgICAgICAgICAgICAgIFdyaXRlLUhvc3QgIlVzaW5nIHByZXZpb3VzbHkgZG93bmxvYWRlZCBvc2NkaW1n
LmV4ZSBmcm9tIFskdGVtcE9zY2RpbWddIiAtRm9yZWdyb3VuZENvbG9yIEdyZWVuDQogICAgICAgICAgICAgICAgICAgICAgICAk
Z2xvYmFsOm9zY2RpbWdfZXhlID0gJHRlbXBPc2NkaW1nDQogICAgICAgICAgICAgICAgICAgICAgICByZXR1cm4gJHRydWUNCiAg
ICAgICAgICAgICAgICAgICAgfSBlbHNlIHsNCiAgICAgICAgICAgICAgICAgICAgICAgIFdyaXRlLURiZy1Ib3N0ICJDYWNoZWQg
W29zY2RpbWcuZXhlXSBhdCBbJHRlbXBPc2NkaW1nXSBmYWlsZWQgaW50ZWdyaXR5IGNoZWNrLiBSZW1vdmluZy4iDQogICAgICAg
ICAgICAgICAgICAgICAgICBSZW1vdmUtSXRlbSAtUGF0aCAkdGVtcE9zY2RpbWcgLUZvcmNlIC1FcnJvckFjdGlvbiBTaWxlbnRs
eUNvbnRpbnVlDQogICAgICAgICAgICAgICAgICAgIH0NCiAgICAgICAgICAgICAgICB9DQoNCiAgICAgICAgICAgICAgICAjIE9m
ZmVyIHRvIGRvd25sb2FkIG9zY2RpbWcuZXhlIGZyb20gdGhlIE1pY3Jvc29mdCBwdWJsaWMgc3ltYm9sIHNlcnZlcg0KICAgICAg
ICAgICAgICAgIFdyaXRlLUhvc3QgImByYG5vc2NkaW1nLmV4ZSBpcyByZXF1aXJlZCBmb3IgSVNPIG1lZGlhIGNyZWF0aW9uIGFu
ZCB3YXMgbm90IGZvdW5kIG9uIHRoaXMgc3lzdGVtLiIgLUZvcmVncm91bmRDb2xvciBZZWxsb3cNCiAgICAgICAgICAgICAgICBX
cml0ZS1Ib3N0ICJJdCBjYW4gYmUgZG93bmxvYWRlZCBkaXJlY3RseSBmcm9tIHRoZSBNaWNyb3NvZnQgcHVibGljIHN5bWJvbCBz
ZXJ2ZXIgKH40NTAgS0IpLiIgLUZvcmVncm91bmRDb2xvciBZZWxsb3cNCiAgICAgICAgICAgICAgICBXcml0ZS1Ib3N0ICJBbHRl
cm5hdGl2ZWx5LCBpdCBpcyBpbmNsdWRlZCB3aXRoIGFuIGluc3RhbGwgb2YgdGhlIGZ1bGwgV2luZG93cyBBREsgKGh0dHBzOi8v
YWthLm1zL2FkaykuYHJgbiIgLUZvcmVncm91bmRDb2xvciBZZWxsb3cNCiAgICAgICAgICAgICAgICAkcmVzcG9uc2UgPSBSZWFk
LUhvc3QgIkRvd25sb2FkIG9zY2RpbWcuZXhlIGZyb20gTWljcm9zb2Z0PyAoWS9OKSINCiAgICAgICAgICAgICAgICBpZiAoJHJl
c3BvbnNlIC1tYXRjaCAnXltZeV0nKSB7DQogICAgICAgICAgICAgICAgICAgICRkb3dubG9hZGVkUGF0aCA9IERvd25sb2FkLU9z
Y2RpbWcNCiAgICAgICAgICAgICAgICAgICAgaWYgKCRudWxsIC1uZSAkZG93bmxvYWRlZFBhdGgpIHsNCiAgICAgICAgICAgICAg
ICAgICAgICAgICRnbG9iYWw6b3NjZGltZ19leGUgPSAkZG93bmxvYWRlZFBhdGgNCiAgICAgICAgICAgICAgICAgICAgICAgIHJl
dHVybiAkdHJ1ZQ0KICAgICAgICAgICAgICAgICAgICB9DQogICAgICAgICAgICAgICAgICAgIFdyaXRlLUhvc3QgIkRvd25sb2Fk
IGZhaWxlZC4gUGxlYXNlIGluc3RhbGwgdGhlIFdpbmRvd3MgQURLIGluc3RlYWQuIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAg
ICAgICAgICAgICAgIH0NCg0KICAgICAgICAgICAgICAgIFNob3ctQURLLVJlcQ0KICAgICAgICAgICAgICAgIHJldHVybiAkZmFs
c2UNCiAgICAgICAgICAgIH0NCiAgICAgICAgfQ0KDQogICAgICAgIFdyaXRlLURiZy1Ib3N0ICJbb3NjZGltZy5leGVdIGZvdW5k
IGluIFskZXhlY3V0YWJsZVBhdGhdIg0KICAgICAgICAkZ2xvYmFsOm9zY2RpbWdfZXhlID0gJGV4ZWN1dGFibGVQYXRoDQogICAg
fQ0KICAgIHJldHVybiAkdHJ1ZQ0KfQ0KDQpmdW5jdGlvbiBJbml0aWFsaXplLU1lZGlhUGF0aHMgew0KICAgIHBhcmFtICgNCiAg
ICAgICAgIFtzdHJpbmddICRNZWRpYVBhdGgsDQogICAgICAgICBbc3RyaW5nXSAkTmV3TWVkaWFQYXRoLA0KICAgICAgICAgW3N0
cmluZ10gJFN0YWdpbmdEaXINCiAgICAgKQ0KDQogICAgJGlzVU5DUGF0aCA9ICRmYWxzZQ0KICAgICRsb2NhbE1lZGlhUGF0aCA9
ICRNZWRpYVBhdGgNCiAgICAkbW91bnRSZXN1bHQgPSAkbnVsbA0KDQogICAgIyBJZiBOZXdNZWRpYVBhdGggaXMgcHJvdmlkZWQs
IHVzZSBpdCBhcyB0aGUgc3RhZ2luZyBkaXJlY3RvcnkNCiAgICBpZiAoJE5ld01lZGlhUGF0aCkgew0KICAgICAgICB0cnkgew0K
ICAgICAgICAgICAgJHRtcFBhdGggPSBDb252ZXJ0VG8tQWJzb2x1dGVQYXRoIC1QYXRoICROZXdNZWRpYVBhdGgNCiAgICAgICAg
fQ0KICAgICAgICBjYXRjaCB7DQogICAgICAgICAgICBXcml0ZS1Ib3N0ICJFcnJvciBwcm9jZXNzaW5nIFskTmV3TWVkaWFQYXRo
XSAtPiBFcnJvcjogJCgkXy5FeGNlcHRpb24uTWVzc2FnZSkiIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgICAgICByZXR1
cm4gJGZhbHNlDQogICAgICAgIH0NCg0KICAgICAgICBpZiAoJE5ld01lZGlhUGF0aCAtbWF0Y2ggIl5bYS16QS1aXTokIikgew0K
ICAgICAgICAgICAgJHRtcFBhdGggPSAiJE5ld01lZGlhUGF0aFwiDQogICAgICAgIH0NCg0KICAgICAgICAkZ2xvYmFsOlRlbXBf
TWVkaWFfVG9fVXBkYXRlX1BhdGggPSAkdG1wUGF0aA0KICAgICAgICAkZ2xvYmFsOlN0YWdpbmdfRGlyZWN0b3J5X1BhdGggPSAk
dG1wUGF0aA0KDQogICAgfSBlbHNlIHsNCg0KICAgICAgICAjIElmIE5ld01lZGlhUGF0aCBpcyBub3QgcHJvdmlkZWQsIHVzZSB0
aGUgU3RhZ2luZ0RpciBhcyB0aGUgc3RhZ2luZyBkaXJlY3RvcnkNCiAgICAgICAgJHJlc3VsdCA9IEluaXRpYWxpemUtU3RhZ2lu
Z0RpcmVjdG9yeSAkU3RhZ2luZ0Rpcg0KICAgICAgICBpZiAoJHJlc3VsdCAtZXEgJGZhbHNlKSB7DQogICAgICAgICAgICByZXR1
cm4gJGZhbHNlDQogICAgICAgIH0NCiAgICAgICAgJGdsb2JhbDpUZW1wX01lZGlhX1RvX1VwZGF0ZV9QYXRoID0gJGdsb2JhbDpT
dGFnaW5nX0RpcmVjdG9yeV9QYXRoICsgIlxNZWRpYVRvVXBkYXRlIg0KICAgIH0NCg0KICAgIGlmICgtbm90IChUZXN0LVBhdGgg
LVBhdGggJGdsb2JhbDpUZW1wX01lZGlhX1RvX1VwZGF0ZV9QYXRoKSkgew0KICAgICAgICB0cnkgew0KICAgICAgICAgICAgTmV3
LUl0ZW0gLUl0ZW1UeXBlIERpcmVjdG9yeSAtUGF0aCAkZ2xvYmFsOlRlbXBfTWVkaWFfVG9fVXBkYXRlX1BhdGggIC1Gb3JjZSB8
IE91dC1OdWxsDQogICAgICAgICAgICBXcml0ZS1EYmctSG9zdCAiWyRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVfUGF0aF0g
Y3JlYXRlZCINCiAgICAgICAgfSBjYXRjaCB7DQogICAgICAgICAgICBXcml0ZS1Ib3N0ICRfLkV4Y2VwdGlvbi5NZXNzYWdlIC1G
b3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgICAgICByZXR1cm4gJGZhbHNlDQogICAgICAgIH0NCiAgICB9DQoNCiAgICBXcml0
ZS1Ib3N0ICJTdGFnaW5nIG1lZGlhIiAtRm9yZWdyb3VuZENvbG9yIEJsdWUNCiAgICAkZ2xvYmFsOlNyY19NZWRpYV9QYXRoID0g
JE1lZGlhUGF0aA0KICAgICMgU2VlIGlmIE1lZGlhUGF0aCBpcyBhIFVOQyBwYXRoDQogICAgaWYgKCRNZWRpYVBhdGggLW1hdGNo
ICJeXFxcXCIpIHsNCiAgICAgICAgV3JpdGUtRGJnLUhvc3QgIlskTWVkaWFQYXRoXSBpcyBhIFVOQyBwYXRoIg0KICAgICAgICAk
aXNVTkNQYXRoID0gJHRydWUNCiAgICB9DQoNCiAgICAjIE5vdyBkZXRlcm1pbmUgaWYgdGhpcyBpcyBhbiBJU08NCiAgICBpZiAo
JE1lZGlhUGF0aCAtbWF0Y2ggIlwuaXNvJCIpIHsNCg0KICAgICAgICBXcml0ZS1EYmctSG9zdCAiWyRNZWRpYVBhdGhdIGlzIGFu
IElTTyBmaWxlIg0KICAgICAgICBpZiAoJGlzVU5DUGF0aCkgew0KDQogICAgICAgICAgICAkbG9jYWxJc29QYXRoID0gJGdsb2Jh
bDpTdGFnaW5nX0RpcmVjdG9yeV9QYXRoICsgIlwkKChHZXQtSXRlbSAtUGF0aCAkZ2xvYmFsOlNyY19NZWRpYV9QYXRoKS5OYW1l
KSINCiAgICAgICAgICAgIFdyaXRlLUhvc3QgIkNvcHlpbmcgWyRnbG9iYWw6U3JjX01lZGlhX1BhdGhdIHRvIHN0YWdpbmcgZGly
ZWN0b3J5Ig0KICAgICAgICAgICAgV3JpdGUtRGJnLUhvc3QgIkNvcHlpbmcgWyRnbG9iYWw6U3JjX01lZGlhX1BhdGhdIC0tPiBb
JGxvY2FsSXNvUGF0aF0iDQogICAgICAgICAgICB0cnkgew0KICAgICAgICAgICAgICAgIENvcHktTGFyZ2VGaWxlV2l0aFByb2dy
ZXMgLVNvdXJjZVBhdGggJGdsb2JhbDpTcmNfTWVkaWFfUGF0aCAtRGVzdGluYXRpb24gJGxvY2FsSXNvUGF0aCAtRm9yY2UgLUVy
cm9yQWN0aW9uIHN0b3AgfCBPdXQtTnVsbA0KICAgICAgICAgICAgfSBjYXRjaCB7DQogICAgICAgICAgICAgICAgV3JpdGUtSG9z
dCAkXy5FeGNlcHRpb24uTWVzc2FnZSAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICAgICAgICAgIHJldHVybiAkZmFsc2UN
CiAgICAgICAgICAgIH0NCiAgICAgICAgfSBlbHNlew0KICAgICAgICAgICAgIyBHZXQgZnVsbCBwYXRoIGZvciB0aGUgSVNPDQog
ICAgICAgICAgICAkZ2xvYmFsOlNyY19NZWRpYV9QYXRoID0gKEdldC1JdGVtIC1QYXRoICRNZWRpYVBhdGgpLkZ1bGxOYW1lDQog
ICAgICAgICAgICBpZiAoJGdsb2JhbDpTcmNfTWVkaWFfUGF0aCAtZXEgJG51bGwpIHsNCiAgICAgICAgICAgICAgICBXcml0ZS1I
b3N0ICJGYWlsZWQgdG8gZ2V0IGZ1bGwgcGF0aCBmb3IgWyRNZWRpYVBhdGhdIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAg
ICAgICAgICAgIHJldHVybiAkZmFsc2UNCiAgICAgICAgICAgIH0NCiAgICAgICAgICAgICRsb2NhbElzb1BhdGggPSAkZ2xvYmFs
OlNyY19NZWRpYV9QYXRoDQogICAgICAgIH0NCg0KICAgICAgICBXcml0ZS1Ib3N0ICJNb3VudGluZyBJU08gZnJvbSBzdGFnZWQg
bWVkaWEiIC1Gb3JlZ3JvdW5kQ29sb3IgQmx1ZQ0KICAgICAgICBXcml0ZS1EYmctSG9zdCAiTW91bnRpbmcgSVNPIFskbG9jYWxJ
c29QYXRoXSINCiAgICAgICAgJG1vdW50UmVzdWx0ID0gTW91bnQtRGlza0ltYWdlIC1JbWFnZVBhdGggJGxvY2FsSXNvUGF0aCAt
UGFzc1RocnUgLUVycm9yQWN0aW9uIHN0b3ANCiAgICAgICAgaWYgKCRtb3VudFJlc3VsdCAtZXEgJG51bGwpIHsNCiAgICAgICAg
ICAgIFdyaXRlLUhvc3QgIkZhaWxlZCB0byBtb3VudCAkbG9jYWxJc29QYXRoIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAg
ICAgICAgcmV0dXJuICRmYWxzZQ0KICAgICAgICB9DQoNCiAgICAgICAgJGdsb2JhbDpJU09fTW91bnRfUGF0aCA9ICRsb2NhbElz
b1BhdGgNCiAgICAgICAgJGxvY2FsTWVkaWFQYXRoID0gKCRtb3VudFJlc3VsdCB8IEdldC1Wb2x1bWUpLkRyaXZlTGV0dGVyICsg
IjoiDQoNCiAgICAgICAgIyBSZXRyaWV2ZSB0aGUgdm9sdW1lIGxhYmVsIGZyb20gdGhlIG1vdW50ZWQgSVNPIHRvIGJlIHVzZWQg
bGF0ZXIgaWYgYSBuZXcgSVNPIGlzIGNyZWF0ZWQNCiAgICAgICAgJGdsb2JhbDpJU09fTGFiZWwgPSAoR2V0LVZvbHVtZSAtRHJp
dmVMZXR0ZXIgKCRtb3VudFJlc3VsdCB8IEdldC1Wb2x1bWUpLkRyaXZlTGV0dGVyKS5GaWxlU3lzdGVtTGFiZWwNCg0KICAgIH0g
ZWxzZSB7DQoNCiAgICAgICAgV3JpdGUtRGJnLUhvc3QgIlskTWVkaWFQYXRoXSBpcyBhIGRpcmVjdG9yeSINCiAgICAgICAgdHJ5
IHsNCiAgICAgICAgICAgICR0bXBQYXRoID0gQ29udmVydFRvLUFic29sdXRlUGF0aCAtUGF0aCAkTWVkaWFQYXRoIC1BbGxvd1VO
QyAkdHJ1ZQ0KICAgICAgICB9DQogICAgICAgIGNhdGNoIHsNCiAgICAgICAgICAgIFdyaXRlLUhvc3QgIkVycm9yIHByb2Nlc3Np
bmcgWyRNZWRpYVBhdGhdIC0+IEVycm9yOiAkKCRfLkV4Y2VwdGlvbi5NZXNzYWdlKSIgLUZvcmVncm91bmRDb2xvciBSZWQNCiAg
ICAgICAgICAgIHJldHVybiAkZmFsc2UNCiAgICAgICAgfQ0KDQogICAgICAgICRnbG9iYWw6U3JjX01lZGlhX1BhdGggPSAkdG1w
UGF0aA0KICAgICAgICAkbG9jYWxNZWRpYVBhdGggPSAkdG1wUGF0aA0KICAgIH0NCg0KICAgICRib290V2ltUGF0aCA9ICRsb2Nh
bE1lZGlhUGF0aCArICJcc291cmNlc1xib290LndpbSINCiAgICBXcml0ZS1EYmctSG9zdCAiTWFraW5nIHN1cmUgWyRib290V2lt
UGF0aF0gZXhpc3RzIg0KICAgIGlmICgtbm90IChUZXN0LVBhdGggLVBhdGggJGJvb3RXaW1QYXRoKSkgew0KICAgICAgICBXcml0
ZS1Ib3N0ICJbJGxvY2FsTWVkaWFQYXRoXF0gZG9lcyBub3QgYXBwZWFyIHRvIHBvaW50IHRvIHZhbGlkIFdpbmRvd3MgbWVkaWEh
IiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICByZXR1cm4gJGZhbHNlDQogICAgfQ0KDQogICAgIyBHZXQgdGhlIGN1cnJl
bnQgd29ya2luZyBkaXJlY3RvcnkgYW5kIGFkZCAiV2ltTW91bnQiIHRvIGl0DQogICAgJGdsb2JhbDpXSU1fTW91bnRfUGF0aCA9
ICRnbG9iYWw6U3RhZ2luZ19EaXJlY3RvcnlfUGF0aCArICJcV2ltTW91bnQiDQoNCiAgICAjIElmIHRoZSBXSU0gTU9VTlQgZGly
ZWN0b3J5IGRvZXMgbm90IGV4aXN0LCBjcmVhdGUgaXQNCiAgICBpZiAoLW5vdCAoVGVzdC1QYXRoIC1QYXRoICRnbG9iYWw6V0lN
X01vdW50X1BhdGgpKSB7DQogICAgICAgIE5ldy1JdGVtIC1JdGVtVHlwZSBEaXJlY3RvcnkgLVBhdGggJGdsb2JhbDpXSU1fTW91
bnRfUGF0aCAtRm9yY2UgfCBPdXQtTnVsbA0KICAgICAgICBXcml0ZS1EYmctSG9zdCAiQ3JlYXRpbmcgbW91bnQgcGF0aCBbJGds
b2JhbDpXSU1fTW91bnRfUGF0aF0iDQogICAgfWVsc2V7DQogICAgICAgIFdyaXRlLURiZy1Ib3N0ICJNb3VudCBwYXRoIFskZ2xv
YmFsOldJTV9Nb3VudF9QYXRoXSBhbHJlYWR5IGV4aXN0cyINCiAgICB9DQoNCiAgICBXcml0ZS1EYmctSG9zdCAiQ29weWluZyBb
JGxvY2FsTWVkaWFQYXRoXSAtLT4gWyRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVfUGF0aF0iDQogICAgdHJ5IHsNCiAgICAg
ICAgQ29weS1GaWxlc1dpdGhQcm9ncmVzcyAtU291cmNlUGF0aCAkbG9jYWxNZWRpYVBhdGggLURlc3RpbmF0aW9uUGF0aCAkZ2xv
YmFsOlRlbXBfTWVkaWFfVG9fVXBkYXRlX1BhdGgNCiAgICB9IGNhdGNoIHsNCiAgICAgICAgV3JpdGUtSG9zdCAkXy5FeGNlcHRp
b24uTWVzc2FnZSAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICByZXR1cm4gJGZhbHNlDQogICAgfQ0KDQogICAgaWYgKCRt
b3VudFJlc3VsdCAtbmUgJG51bGwpIHsNCiAgICAgICAgV3JpdGUtRGJnLUhvc3QgIlVubW91bnRpbmcgWyRnbG9iYWw6SVNPX01v
dW50X1BhdGhdIg0KICAgICAgICB0cnkgew0KICAgICAgICAgICAgRGlzbW91bnQtRGlza0ltYWdlIC1JbWFnZVBhdGggJGdsb2Jh
bDpJU09fTW91bnRfUGF0aCAtRXJyb3JBY3Rpb24gc3RvcCB8IE91dC1OdWxsDQogICAgICAgIH0gY2F0Y2ggew0KICAgICAgICAg
ICAgV3JpdGUtSG9zdCAiRmFpbGVkIHRvIGRpc21vdW50IElTTyBbJGdsb2JhbDpJU09fTW91bnRfUGF0aF0iIC1Gb3JlZ3JvdW5k
Q29sb3IgUmVkDQogICAgICAgICAgICBXcml0ZS1Ib3N0ICRfLkV4Y2VwdGlvbi5NZXNzYWdlIC1Gb3JlZ3JvdW5kQ29sb3IgUmVk
DQogICAgICAgICAgICByZXR1cm4gJGZhbHNlDQogICAgICAgIH0NCiAgICB9DQoNCiAgICBXcml0ZS1EYmctSG9zdCAiTWVkaWEg
WyRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVfUGF0aF0gcmVhZHkgZm9yIHVwZGF0ZSEiDQoNCiAgICByZXR1cm4gJHRydWUN
Cn0NCg0KZnVuY3Rpb24gSW5pdGlhbGl6ZS1TdGFnaW5nRGlyZWN0b3J5IHsNCiAgICAgcGFyYW0gKA0KICAgICAgICAgW3N0cmlu
Z10gJFN0YWdpbmdEaXINCiAgICAgKQ0KDQogICAgIyBJZiAkU3RhZ2luZ0RpciBkb2VzIG5vdCBleGlzdCwgc2V0IGl0IHRvIHRo
ZSBzeXN0ZW0gJVRFTVAlXCVyYW5kb21kaXIlIGRpcmVjdG9yeQ0KICAgIFdyaXRlLUhvc3QgIkluaXRpYWxpemluZyBzdGFnaW5n
IGRpcmVjdG9yeSIgLUZvcmVncm91bmRDb2xvciBCbHVlDQoNCiAgICBpZiAoLW5vdCAkU3RhZ2luZ0Rpcikgew0KICAgICAgICAk
Z2xvYmFsOlN0YWdpbmdfRGlyZWN0b3J5X1BhdGggPSBbU3lzdGVtLklPLlBhdGhdOjpHZXRUZW1wUGF0aCgpICsgKFtTeXN0ZW0u
SU8uUGF0aF06OkdldFJhbmRvbUZpbGVOYW1lKCkpLlJlcGxhY2UoIi4iLCAiIikNCiAgICAgICAgV3JpdGUtRGJnLUhvc3QgIlVz
aW5nIGRlZmF1bHQgc3RhZ2luZyBkaXJlY3RvcnkgWyRnbG9iYWw6U3RhZ2luZ19EaXJlY3RvcnlfUGF0aF0iDQogICAgICAgIE5l
dy1JdGVtIC1JdGVtVHlwZSBEaXJlY3RvcnkgLVBhdGggJGdsb2JhbDpTdGFnaW5nX0RpcmVjdG9yeV9QYXRoIC1Gb3JjZSB8IE91
dC1OdWxsDQogICAgICAgICRnbG9iYWw6U3RhZ2luZ0Rpcl9DcmVhdGVkID0gJHRydWUNCiAgICB9IGVsc2Ugew0KICAgICAgICBX
cml0ZS1EYmctSG9zdCAiVXNpbmcgcHJvdmlkZWQgc3RhZ2luZyBkaXJlY3RvcnkgWyRTdGFnaW5nRGlyXSINCg0KICAgICAgICB0
cnkgew0KICAgICAgICAgICAgJHRtcFBhdGggPSBDb252ZXJ0VG8tQWJzb2x1dGVQYXRoIC1QYXRoICRTdGFnaW5nRGlyDQogICAg
ICAgICAgICBXcml0ZS1EYmctSG9zdCAiU3RhZ2luZ0RpciBbJFN0YWdpbmdEaXJdIC0+IFskdG1wUGF0aF0iDQogICAgICAgIH0N
CiAgICAgICAgY2F0Y2ggew0KICAgICAgICAgICAgV3JpdGUtSG9zdCAiU3RhZ2luZyBmYWlsdXJlIC0+IEVycm9yOiAkKCRfLkV4
Y2VwdGlvbi5NZXNzYWdlKSBbJFN0YWdpbmdEaXJdIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICAgICAgcmV0dXJuICRm
YWxzZQ0KICAgICAgICB9DQoNCiAgICAgICAgJGdsb2JhbDpTdGFnaW5nX0RpcmVjdG9yeV9QYXRoID0gJHRtcFBhdGgNCg0KICAg
ICAgICAkZHJpdmVMZXR0ZXIgPSAoU3BsaXQtUGF0aCAtUXVhbGlmaWVyICRnbG9iYWw6U3RhZ2luZ19EaXJlY3RvcnlfUGF0aCku
VHJpbUVuZCgnOicpDQogICAgICAgIHRyeSB7DQogICAgICAgICAgICAkZnMgPSAoR2V0LVZvbHVtZSAtRHJpdmVMZXR0ZXIgJGRy
aXZlTGV0dGVyIC1FcnJvckFjdGlvbiBTdG9wKS5GaWxlU3lzdGVtDQogICAgICAgIH0gY2F0Y2ggew0KICAgICAgICAgICAgV3Jp
dGUtSG9zdCAiRHJpdmUgWyRkcml2ZUxldHRlcmA6XSBkb2VzIG5vdCBleGlzdCBvciBpcyBub3QgYWNjZXNzaWJsZS4iIC1Gb3Jl
Z3JvdW5kQ29sb3IgUmVkDQogICAgICAgICAgICByZXR1cm4gJGZhbHNlDQogICAgICAgIH0NCg0KICAgICAgICAjIE1ha2Ugc3Vy
ZSB0aGUgc3RhZ2luZyBkaXJlY3RvcnkgaXMgb24gYW4gTlRGUyBmb3JtYXR0ZWQgZmlsZSBzeXN0ZW0uIFRoaXMgaXMgcmVxdWly
ZWQgZm9yIFdJTSBtb3VudGluZw0KICAgICAgICAjIHdoaWNoIHVzZXMgcmVwYXJzZSBwb2ludHMgbm90IGZ1bGx5IHN1cHBvcnRl
ZCBvbiBSZUZTIG9yIG90aGVyIGZpbGUgc3lzdGVtcy4NCiAgICAgICAgaWYgKCRmcyAtbmUgIk5URlMiKSB7DQogICAgICAgICAg
ICBXcml0ZS1Ib3N0ICJgcmBuU3RhZ2luZ0RpciBbJGdsb2JhbDpTdGFnaW5nX0RpcmVjdG9yeV9QYXRoXSBtdXN0IHRhcmdldCBh
biBOVEZTIGZvcm1hdHRlZCBmaWxlIHN5c3RlbSAocmVxdWlyZWQgZm9yIFdJTSBtb3VudGluZykuYHJgbiIgLUZvcmVncm91bmRD
b2xvciBSZWQNCg0KICAgICAgICAgICAgaWYgKCRnbG9iYWw6U3RhZ2luZ0Rpcl9DcmVhdGVkIC1lcSAkdHJ1ZSkgew0KICAgICAg
ICAgICAgICAgIFdyaXRlLURiZy1Ib3N0ICJSZW1vdmluZyBzdGFnaW5nIGRpcmVjdG9yeSBbJGdsb2JhbDpTdGFnaW5nX0RpcmVj
dG9yeV9QYXRoXSINCiAgICAgICAgICAgICAgICBSZW1vdmUtSXRlbSAtUGF0aCAkZ2xvYmFsOlN0YWdpbmdfRGlyZWN0b3J5X1Bh
dGggLVJlY3Vyc2UgLUZvcmNlIHwgT3V0LU51bGwNCiAgICAgICAgICAgICAgICAkZ2xvYmFsOlN0YWdpbmdEaXJfQ3JlYXRlZCA9
ICRmYWxzZQ0KICAgICAgICAgICAgfQ0KICAgICAgICAgICAgcmV0dXJuICRmYWxzZQ0KICAgICAgICB9DQoNCiAgICAgICAgJGRy
aXZlID0gR2V0LVBTRHJpdmUgLU5hbWUgJGRyaXZlTGV0dGVyIC1QU1Byb3ZpZGVyIEZpbGVTeXN0ZW0NCiAgICAgICAgaWYgKCRk
cml2ZS5GcmVlIC1sdCAxMEdCKSB7DQogICAgICAgICAgICBXcml0ZS1Ib3N0ICJEcml2ZSBbJGRyaXZlXSB1c2VkIGZvciB0ZW1w
IGZpbGUgc3RhZ2luZyBkb2VzIG5vdCBub3QgaGF2ZSBlbm91Z2ggZnJlZSBkaXNrIHNwYWNlISAoMTBHQiByZXF1aXJlZCkiIC1G
b3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgICAgICBXcml0ZS1EYmctSG9zdCAiRHJpdmUgWyRkcml2ZV0gZnJlZSBkaXNrIHNw
YWNlOiAkKCRkcml2ZS5GcmVlIC8gMUdCKUdCIg0KDQogICAgICAgICAgICBpZiAoJGdsb2JhbDpTdGFnaW5nRGlyX0NyZWF0ZWQg
LWVxICR0cnVlKSB7DQogICAgICAgICAgICAgICAgV3JpdGUtRGJnLUhvc3QgIlJlbW92aW5nIHN0YWdpbmcgZGlyZWN0b3J5IFsk
Z2xvYmFsOlN0YWdpbmdfRGlyZWN0b3J5X1BhdGhdIg0KICAgICAgICAgICAgICAgIFJlbW92ZS1JdGVtIC1QYXRoICRnbG9iYWw6
U3RhZ2luZ19EaXJlY3RvcnlfUGF0aCAtUmVjdXJzZSAtRm9yY2UgfCBPdXQtTnVsbA0KICAgICAgICAgICAgfQ0KICAgICAgICAg
ICAgcmV0dXJuICRmYWxzZQ0KICAgICAgICB9DQoNCiAgICAgICAgaWYgKFRlc3QtUGF0aCAtUGF0aCAiJGdsb2JhbDpTdGFnaW5n
X0RpcmVjdG9yeV9QYXRoXCIpIHsNCiAgICAgICAgICAgICMgUHJvdmlkZWQgc3RhZ2luZyBkaXJlY3RvcnkgYWxyZWFkeSBleGlz
dHMsIGFzayB0aGUgdXNlciBpZiB0aGV5IHdhbnQgdG8gb3ZlcndyaXRlIGl0DQogICAgICAgICAgICBXcml0ZS1EYmctSG9zdCAi
U3RhZ2luZyBkaXJlY3RvcnkgWyRnbG9iYWw6U3RhZ2luZ19EaXJlY3RvcnlfUGF0aF0gYWxyZWFkeSBleGlzdHMuIg0KICAgICAg
ICAgICAgV3JpdGUtRGJnLUhvc3QgIkFwcGVuZGluZyByYW5kb20gc3ViZm9sZGVyIHRvIHN0YWdpbmcgZGlyZWN0b3J5IFskZ2xv
YmFsOlN0YWdpbmdfRGlyZWN0b3J5X1BhdGhdIg0KICAgICAgICAgICAgJGdsb2JhbDpTdGFnaW5nX0RpcmVjdG9yeV9QYXRoID0g
IiRnbG9iYWw6U3RhZ2luZ19EaXJlY3RvcnlfUGF0aFwiICsgKFtTeXN0ZW0uSU8uUGF0aF06OkdldFJhbmRvbUZpbGVOYW1lKCkp
LlJlcGxhY2UoIi4iLCAiIikNCg0KICAgICAgICAgICAgdHJ5IHsNCiAgICAgICAgICAgICAgICBOZXctSXRlbSAtSXRlbVR5cGUg
RGlyZWN0b3J5IC1QYXRoICRnbG9iYWw6U3RhZ2luZ19EaXJlY3RvcnlfUGF0aCAtRm9yY2UgfCBPdXQtTnVsbA0KICAgICAgICAg
ICAgICAgICRnbG9iYWw6U3RhZ2luZ0Rpcl9DcmVhdGVkID0gJHRydWUNCiAgICAgICAgICAgIH0gY2F0Y2ggew0KICAgICAgICAg
ICAgICAgIFdyaXRlLUhvc3QgIkZhaWxlZCB0byBjcmVhdGUgc3RhZ2luZyBkaXJlY3RvcnkgWyRnbG9iYWw6U3RhZ2luZ19EaXJl
Y3RvcnlfUGF0aF0iIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgICAgICAgICAgV3JpdGUtSG9zdCAkXy5FeGNlcHRpb24u
TWVzc2FnZSAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICAgICAgICAgIHJldHVybiAkZmFsc2UNCiAgICAgICAgICAgIH0N
CiAgICAgICAgfSBlbHNlIHsNCiAgICAgICAgICAgICMgUHJvdmlkZWQgc3RhZ2luZyBkaXJlY3RvcnkgZG9lcyBub3QgZXhpc3Qs
IGNyZWF0ZSBpdA0KICAgICAgICAgICAgdHJ5IHsNCiAgICAgICAgICAgICAgICBOZXctSXRlbSAtSXRlbVR5cGUgRGlyZWN0b3J5
IC1QYXRoICRnbG9iYWw6U3RhZ2luZ19EaXJlY3RvcnlfUGF0aCAtRm9yY2UgfCBPdXQtTnVsbA0KICAgICAgICAgICAgICAgICRn
bG9iYWw6U3RhZ2luZ0Rpcl9DcmVhdGVkID0gJHRydWUNCiAgICAgICAgICAgICAgICBXcml0ZS1EYmctSG9zdCAiWyRnbG9iYWw6
U3RhZ2luZ19EaXJlY3RvcnlfUGF0aF0gY3JlYXRlZCINCiAgICAgICAgICAgIH0NCiAgICAgICAgICAgIGNhdGNoIHsNCiAgICAg
ICAgICAgICAgICBXcml0ZS1Ib3N0ICJGYWlsZWQgdG8gY3JlYXRlIHN0YWdpbmcgZGlyZWN0b3J5IFskZ2xvYmFsOlN0YWdpbmdf
RGlyZWN0b3J5X1BhdGhdIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICAgICAgICAgIFdyaXRlLUhvc3QgJF8uRXhjZXB0
aW9uLk1lc3NhZ2UgLUZvcmVncm91bmRDb2xvciBSZWQNCiAgICAgICAgICAgICAgICByZXR1cm4gJGZhbHNlDQogICAgICAgICAg
ICB9DQogICAgICAgIH0NCiAgICB9DQoNCiAgICByZXR1cm4gJHRydWUNCn0NCmZ1bmN0aW9uIFZhbGlkYXRlLVBhcmFtZXRlcnMg
ew0KICAgIHBhcmFtICgNCiAgICAgICAgW3N0cmluZ10gJFRhcmdldFR5cGUsDQogICAgICAgIFtzdHJpbmddICRJU09QYXRoLA0K
ICAgICAgICBbc3RyaW5nXSAkVVNCRHJpdmUsDQogICAgICAgIFtzdHJpbmddICROZXdNZWRpYVBhdGgsDQogICAgICAgIFtzdHJp
bmddICRGaWxlU3lzdGVtLA0KICAgICAgICBbc3RyaW5nXSAkU3RhZ2luZ0Rpcg0KICAgICApDQoNCiAgICBpZiAoLW5vdCAkVGFy
Z2V0VHlwZSkgew0KICAgICAgICBXcml0ZS1Ib3N0ICJgcmBuLVRhcmdldFR5cGUgcGFyYW1ldGVyIHJlcXVpcmVkYHJgbiIgLUZv
cmVncm91bmRDb2xvciBSZWQNCiAgICAgICAgcmV0dXJuICRmYWxzZQ0KICAgIH0NCg0KICAgIHN3aXRjaCAoJFRhcmdldFR5cGUp
IHsNCiAgICAgICAgIklTTyIgew0KDQogICAgICAgICAgICBpZiAoJE5ld01lZGlhUGF0aCl7DQogICAgICAgICAgICAgICAgV3Jp
dGUtSG9zdCAiYHJgbi1OZXdNZWRpYVBhdGggcGFyYW1ldGVyIGludmFsaWQgZm9yIFRhcmdldFR5cGUgSVNPLmByYG4iIC1Gb3Jl
Z3JvdW5kQ29sb3IgUmVkDQogICAgICAgICAgICAgICAgcmV0dXJuICRmYWxzZQ0KICAgICAgICAgICAgfQ0KDQogICAgICAgICAg
ICBpZiAoJFVTQkRyaXZlKSB7DQogICAgICAgICAgICAgICAgV3JpdGUtSG9zdCAiYHJgbi1VU0JEcml2ZSBwYXJhbWV0ZXIgaW52
YWxpZCBmb3IgVGFyZ2V0VHlwZSBJU08uYHJgbiIgLUZvcmVncm91bmRDb2xvciBSZWQNCiAgICAgICAgICAgICAgICByZXR1cm4g
JGZhbHNlDQogICAgICAgICAgICB9DQoNCiAgICAgICAgICAgIGlmICgkRmlsZVN5c3RlbSkgew0KICAgICAgICAgICAgICAgIFdy
aXRlLUhvc3QgImByYG4tRmlsZVN5c3RlbSBwYXJhbWV0ZXIgaW52YWxpZCBmb3IgVGFyZ2V0VHlwZSBJU08uYHJgbiIgLUZvcmVn
cm91bmRDb2xvciBSZWQNCiAgICAgICAgICAgICAgICByZXR1cm4gJGZhbHNlDQogICAgICAgICAgICB9DQoNCiAgICAgICAgICAg
IGlmICgtbm90ICRJU09QYXRoKSB7DQogICAgICAgICAgICAgICAgV3JpdGUtSG9zdCAiYHJgbi1JU09QYXRoIHBhcmFtZXRlciBy
ZXF1aXJlZCBmb3IgVGFyZ2V0VHlwZSBJU08uYHJgbiIgLUZvcmVncm91bmRDb2xvciBSZWQNCiAgICAgICAgICAgICAgICByZXR1
cm4gJGZhbHNlDQogICAgICAgICAgICB9DQoNCiAgICAgICAgICAgIGlmICgtbm90ICgkSVNPUGF0aCAtbWF0Y2ggIlwuaXNvJCIp
KSB7DQogICAgICAgICAgICAgICAgV3JpdGUtSG9zdCAiYHJgbi1JU09QYXRoIG11c3Qgc3BlY2lmeSBhICouSVNPIGZpbGUuYHJg
biIgLUZvcmVncm91bmRDb2xvciBSZWQNCiAgICAgICAgICAgICAgICBXcml0ZS1EYmctSG9zdCAiSW52YWxpZCBJU09QYXRoIFsk
SVNPUGF0aF0iDQogICAgICAgICAgICAgICAgcmV0dXJuICRmYWxzZQ0KICAgICAgICAgICAgfQ0KDQogICAgICAgICAgICAjIE5v
cm1hbGl6ZSBJU09QYXRoIHRvIGFuIGFic29sdXRlIHBhdGgNCiAgICAgICAgICAgIHRyeSB7DQogICAgICAgICAgICAgICAgJHNj
cmlwdDpJU09QYXRoID0gQ29udmVydFRvLUFic29sdXRlUGF0aCAtUGF0aCAkSVNPUGF0aA0KICAgICAgICAgICAgICAgIFdyaXRl
LURiZy1Ib3N0ICJJU09QYXRoOiBbJElTT1BhdGhdIC0+IFskc2NyaXB0OklTT1BhdGhdIg0KICAgICAgICAgICAgICAgICRJU09Q
YXRoID0gJHNjcmlwdDpJU09QYXRoDQogICAgICAgICAgICB9IGNhdGNoIHsNCiAgICAgICAgICAgICAgICBXcml0ZS1Ib3N0ICJJ
bnZhbGlkIC1JU09QYXRoICckSVNPUGF0aCc6ICQoJF8uRXhjZXB0aW9uLk1lc3NhZ2UpIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0K
ICAgICAgICAgICAgICAgIHJldHVybiAkZmFsc2UNCiAgICAgICAgICAgIH0NCg0KICAgICAgICAgICAgIyBpZiAkSVNPUGF0aCBl
eGlzdHMsIGFzayB0aGUgdXNlciBpZiB0aGV5IHdhbnQgdG8gb3ZlcndyaXRlIGl0LCBvdGhlcndpc2UgYWJvcnQNCiAgICAgICAg
ICAgIGlmIChUZXN0LVBhdGggLVBhdGggJElTT1BhdGgpIHsNCiAgICAgICAgICAgICAgICBXcml0ZS1Ib3N0ICJJU08gWyRJU09Q
YXRoXSBhbHJlYWR5IGV4aXN0cy4gRG8geW91IHdhbnQgdG8gb3ZlcndyaXRlIGl0PyAoWS9OKSIgLUZvcmVncm91bmRDb2xvciBZ
ZWxsb3cNCiAgICAgICAgICAgICAgICAkcmVzcG9uc2UgPSBSZWFkLUhvc3QNCiAgICAgICAgICAgICAgICBpZiAoJHJlc3BvbnNl
IC1uZSAiWSIpIHsNCiAgICAgICAgICAgICAgICAgICAgV3JpdGUtSG9zdCAiQWJvcnRpbmcgZXhlY3V0aW9uYHJgbiIgLUZvcmVn
cm91bmRDb2xvciBSZWQNCiAgICAgICAgICAgICAgICAgICAgZXhpdA0KICAgICAgICAgICAgICAgIH0gZWxzZSB7DQogICAgICAg
ICAgICAgICAgICAgIFdyaXRlLURiZy1Ib3N0ICJEZWxldGluZyBbJElTT1BhdGhdIg0KICAgICAgICAgICAgICAgICAgICBSZW1v
dmUtSXRlbSAtUGF0aCAkSVNPUGF0aCAtRm9yY2UNCiAgICAgICAgICAgICAgICB9DQogICAgICAgICAgICB9DQoNCiAgICAgICAg
ICAgIFdyaXRlLURiZy1Ib3N0ICJJU09QYXRoIFskSVNPUGF0aF0iDQogICAgICAgIH0NCiAgICAgICAgIlVTQiIgew0KDQogICAg
ICAgICAgICBpZiAoJE5ld01lZGlhUGF0aCl7DQogICAgICAgICAgICAgICAgV3JpdGUtSG9zdCAiYHJgbi1OZXdNZWRpYVBhdGgg
cGFyYW1ldGVyIGludmFsaWQgZm9yIFRhcmdldFR5cGUgVVNCLmByYG4iIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgICAg
ICAgICAgcmV0dXJuICRmYWxzZQ0KICAgICAgICAgICAgfQ0KDQogICAgICAgICAgICBpZiAoJElTT1BhdGgpIHsNCiAgICAgICAg
ICAgICAgICBXcml0ZS1Ib3N0ICJgcmBuLUlTT1BhdGggcGFyYW1ldGVyIGludmFsaWQgZm9yIFRhcmdldFR5cGUgVVNCLmByYG4i
IC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgICAgICAgICAgcmV0dXJuICRmYWxzZQ0KICAgICAgICAgICAgfQ0KDQogICAg
ICAgICAgICBpZiAoJEZpbGVTeXN0ZW0gLWFuZA0KICAgICAgICAgICAgICAgICgkRmlsZVN5c3RlbSAtbmUgIkZBVDMyIiAtYW5k
ICRGaWxlU3lzdGVtIC1uZSAiRXhGQVQiKSkgew0KICAgICAgICAgICAgICAgIFdyaXRlLUhvc3QgImByYG4tRmlsZVN5c3RlbSBt
dXN0IGJlIEZBVDMyIHRvIGJvb3Qgb24gbW9zdCBVRUZJIHN5c3RlbXMuIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICAg
ICAgICAgIHJldHVybiAkZmFsc2UNCiAgICAgICAgICAgIH0NCg0KICAgICAgICAgICAgaWYgKC1ub3QgJFVTQkRyaXZlKSB7DQog
ICAgICAgICAgICAgICAgV3JpdGUtSG9zdCAiYHJgbi1VU0JEcml2ZSBwYXJhbWV0ZXIgcmVxdWlyZWQgZm9yIFRhcmdldFR5cGUg
VVNCLmByYG4iIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgICAgICAgICAgcmV0dXJuICRmYWxzZQ0KICAgICAgICAgICAg
fQ0KDQogICAgICAgICAgICBpZiAoLW5vdCAoJFVTQkRyaXZlIC1tYXRjaCAiXlthLXpBLVpdOiQiKSkgew0KICAgICAgICAgICAg
ICAgIFdyaXRlLUhvc3QgImByYG4tVVNCRHJpdmUgbXVzdCBzcGVjaWZ5IGEgdmFsaWQgZHJpdmUgbGV0dGVyLiAoJFVTQkRyaXZl
IGludmFsaWQhKWByYG4iIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgICAgICAgICAgcmV0dXJuICRmYWxzZQ0KICAgICAg
ICAgICAgfSBlbHNlIHsNCiAgICAgICAgICAgICAgICBXcml0ZS1Ib3N0ICJgcmBuV0FSTklORzogQ29udGVudHMgb24gZHJpdmUg
WyRVU0JEcml2ZV0gd2lsbCBiZSBlcmFzZWQhIENvbnRpbnVlPyAoWS9OKSAiIC1Gb3JlZ3JvdW5kQ29sb3IgWWVsbG93DQogICAg
ICAgICAgICAgICAgJHJlc3BvbnNlID0gUmVhZC1Ib3N0DQogICAgICAgICAgICAgICAgaWYgKCRyZXNwb25zZSAtbmUgIlkiKSB7
DQogICAgICAgICAgICAgICAgICAgIFdyaXRlLUhvc3QgIkFib3J0aW5nIGV4ZWN1dGlvbmByYG4iIC1Gb3JlZ3JvdW5kQ29sb3Ig
UmVkDQogICAgICAgICAgICAgICAgICAgIGV4aXQNCiAgICAgICAgICAgICAgICB9DQogICAgICAgICAgICAgICAgIyBNYWtlIHN1
cmUgdGhlIGRyaXZlIGNhbiBzdXBwb3J0IEZBVDMyIGlmIHRoYXQgaXMgdGhlIHRhcmdldC9kZWZhdWx0IGZpbGUgc3lzdGVtLg0K
ICAgICAgICAgICAgICAgIFdyaXRlLURiZy1Ib3N0ICJDaGVja2luZyBkcml2ZSBbJFVTQkRyaXZlXSBmaWxlIHN5c3RlbSINCiAg
ICAgICAgICAgICAgICBpZiAoLW5vdCAkRmlsZVN5c3RlbSAtb3IgJEZpbGVTeXN0ZW0gLW5lICJFeEZBVCIpIHsNCiAgICAgICAg
ICAgICAgICAgICAgJHBhcnRpdGlvbiA9IEdldC1QYXJ0aXRpb24gLURyaXZlTGV0dGVyICRVU0JEcml2ZS5UcmltRW5kKCc6JykN
CiAgICAgICAgICAgICAgICAgICAgV3JpdGUtRGJnLUhvc3QgIlBhcnRpdGlvbjogJHBhcnRpdGlvbiINCiAgICAgICAgICAgICAg
ICAgICAgV3JpdGUtRGJnLUhvc3QgIlBhcnRpdGlvbiBzaXplOiAkKCRwYXJ0aXRpb24uU2l6ZSAvIDFHQilHQiINCiAgICAgICAg
ICAgICAgICAgICAgaWYgKCRwYXJ0aXRpb24uU2l6ZSAtZ3QgMzJHQikgew0KICAgICAgICAgICAgICAgICAgICAgICAgV3JpdGUt
SG9zdCAiVGFyZ2V0IGRyaXZlIHBhcnRpdGlvbiBpcyBsYXJnZXIgdGhhbiAzMkdCIGFuZCBjYW5ub3QgYmUgZm9ybWF0dGVkIGFz
IEZBVDMyLiAiIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgICAgICAgICAgICAgICAgICBXcml0ZS1Ib3N0ICJDcmVhdGUg
YSBwYXJ0aXRpb24gc21hbGxlciB0aGFuIDMyR0IgYW5kIHRyeSBhZ2FpbiAob3IgdXNlIEV4RkFUKS4iIC1Gb3JlZ3JvdW5kQ29s
b3IgUmVkDQogICAgICAgICAgICAgICAgICAgICAgICByZXR1cm4gJGZhbHNlDQogICAgICAgICAgICAgICAgICAgIH0NCiAgICAg
ICAgICAgICAgICB9DQogICAgICAgICAgICB9DQogICAgICAgIH0NCiAgICAgICAgIkxPQ0FMIiB7DQoNCiAgICAgICAgICAgIGlm
ICgkVVNCRHJpdmUpIHsNCiAgICAgICAgICAgICAgICBXcml0ZS1Ib3N0ICJgcmBuLVVTQkRyaXZlIHBhcmFtZXRlciBpbnZhbGlk
IGZvciBUYXJnZXRUeXBlIExPQ0FMLmByYG4iIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgICAgICAgICAgcmV0dXJuICRm
YWxzZQ0KICAgICAgICAgICAgfQ0KDQogICAgICAgICAgICBpZiAoJElTT1BhdGgpIHsNCiAgICAgICAgICAgICAgICBXcml0ZS1I
b3N0ICJgcmBuLUlTT1BhdGggcGFyYW1ldGVyIGludmFsaWQgZm9yIFRhcmdldFR5cGUgTE9DQUwuYHJgbiIgLUZvcmVncm91bmRD
b2xvciBSZWQNCiAgICAgICAgICAgICAgICByZXR1cm4gJGZhbHNlDQogICAgICAgICAgICB9DQoNCiAgICAgICAgICAgIGlmICgk
RmlsZVN5c3RlbSkgew0KICAgICAgICAgICAgICAgIFdyaXRlLUhvc3QgImByYG4tRmlsZVN5c3RlbSBwYXJhbWV0ZXIgaW52YWxp
ZCBmb3IgVGFyZ2V0VHlwZSBMT0NBTC5gcmBuIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICAgICAgICAgIHJldHVybiAk
ZmFsc2UNCiAgICAgICAgICAgIH0NCg0KICAgICAgICAgICAgaWYgKC1ub3QgJE5ld01lZGlhUGF0aCkgew0KICAgICAgICAgICAg
ICAgIFdyaXRlLUhvc3QgImByYG4tTmV3TWVkaWFQYXRoIHBhcmFtZXRlciByZXF1aXJlZCBmb3IgVGFyZ2V0VHlwZSBMT0NBTC5g
cmBuIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICAgICAgICAgIHJldHVybiAkZmFsc2UNCiAgICAgICAgICAgIH0NCg0K
ICAgICAgICAgICAgaWYgKCRTdGFnaW5nRGlyKSB7DQogICAgICAgICAgICAgICAgV3JpdGUtSG9zdCAiYHJgbi1TdGFnaW5nRGly
IHBhcmFtZXRlciBpZ25vcmVkIGZvciBUYXJnZXRUeXBlIExPQ0FMLmByYG4iIC1Gb3JlZ3JvdW5kQ29sb3IgWWVsbG93DQogICAg
ICAgICAgICB9DQoNCiAgICAgICAgICAgIHRyeSB7DQogICAgICAgICAgICAgICAgJHRtcFBhdGggPSBDb252ZXJ0VG8tQWJzb2x1
dGVQYXRoIC1QYXRoICROZXdNZWRpYVBhdGgNCiAgICAgICAgICAgICAgICBXcml0ZS1EYmctSG9zdCAiTmV3TWVkaWFQYXRoOiBb
JE5ld01lZGlhUGF0aF0gLT4gWyR0bXBQYXRoXSINCiAgICAgICAgICAgIH0NCiAgICAgICAgICAgIGNhdGNoIHsNCiAgICAgICAg
ICAgICAgICBXcml0ZS1Ib3N0ICItJE5ld01lZGlhUGF0aCcgLT4gRXJyb3I6ICQoJF8uRXhjZXB0aW9uLk1lc3NhZ2UpIiAtRm9y
ZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICAgICAgICAgIHJldHVybiAkZmFsc2UNCiAgICAgICAgICAgIH0NCg0KICAgICAgICAg
ICAgJGRyaXZlTGV0dGVyID0gKFNwbGl0LVBhdGggLVF1YWxpZmllciAkdG1wUGF0aCkuVHJpbUVuZCgnOicpDQogICAgICAgICAg
ICB0cnkgew0KICAgICAgICAgICAgICAgICRmcyA9IChHZXQtVm9sdW1lIC1Ecml2ZUxldHRlciAkZHJpdmVMZXR0ZXIgLUVycm9y
QWN0aW9uIFN0b3ApLkZpbGVTeXN0ZW0NCiAgICAgICAgICAgIH0gY2F0Y2ggew0KICAgICAgICAgICAgICAgIFdyaXRlLUhvc3Qg
IkRyaXZlIFskZHJpdmVMZXR0ZXJgOl0gZG9lcyBub3QgZXhpc3Qgb3IgaXMgbm90IGFjY2Vzc2libGUuIiAtRm9yZWdyb3VuZENv
bG9yIFJlZA0KICAgICAgICAgICAgICAgIHJldHVybiAkZmFsc2UNCiAgICAgICAgICAgIH0NCg0KICAgICAgICAgICAgIyBNYWtl
IHN1cmUgdGhlIHRhcmdldCBkcml2ZSBpcyBOVEZTLiBUaGlzIGlzIHJlcXVpcmVkIGZvciBXSU0gbW91bnRpbmcgd2hpY2ggdXNl
cw0KICAgICAgICAgICAgIyByZXBhcnNlIHBvaW50cyBub3QgZnVsbHkgc3VwcG9ydGVkIG9uIFJlRlMgb3Igb3RoZXIgZmlsZSBz
eXN0ZW1zLg0KICAgICAgICAgICAgaWYgKCRmcyAtbmUgIk5URlMiKSB7DQogICAgICAgICAgICAgICAgV3JpdGUtSG9zdCAiYHJg
bi1OZXdNZWRpYVBhdGggWyR0bXBQYXRoXSBtdXN0IHRhcmdldCBhbiBOVEZTIGZvcm1hdHRlZCBmaWxlIHN5c3RlbSAocmVxdWly
ZWQgZm9yIFdJTSBtb3VudGluZykuYHJgbiIgLUZvcmVncm91bmRDb2xvciBSZWQNCiAgICAgICAgICAgICAgICByZXR1cm4gJGZh
bHNlDQogICAgICAgICAgICB9DQoNCiAgICAgICAgICAgICRkcml2ZSA9IEdldC1QU0RyaXZlIC1OYW1lICRkcml2ZUxldHRlciAt
UFNQcm92aWRlciBGaWxlU3lzdGVtDQogICAgICAgICAgICBpZiAoJGRyaXZlLkZyZWUgLWx0IDEwR0IpIHsNCiAgICAgICAgICAg
ICAgICBXcml0ZS1Ib3N0ICJbJHRtcFBhdGhdIGRvZXMgbm90IGhhdmUgZW5vdWdoIGZyZWUgc3BhY2UhICgxMEdCIHJlcXVpcmVk
KSIgLUZvcmVncm91bmRDb2xvciBSZWQNCiAgICAgICAgICAgICAgICBXcml0ZS1EYmctSG9zdCAiRHJpdmUgWyRkcml2ZV0gZnJl
ZSBkaXNrIHNwYWNlOiAkKCRkcml2ZS5GcmVlIC8gMUdCKUdCIg0KICAgICAgICAgICAgICAgIHJldHVybiAkZmFsc2UNCiAgICAg
ICAgICAgIH0NCiAgICAgICAgfQ0KICAgICAgICBkZWZhdWx0IHsNCiAgICAgICAgICAgIFdyaXRlLUhvc3QgIkludmFsaWQgVGFy
Z2V0VHlwZTogJFRhcmdldFR5cGUiIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgICAgICByZXR1cm4gJGZhbHNlDQogICAg
ICAgIH0NCiAgICB9DQoNCiAgICByZXR1cm4gJHRydWUNCn0NCg0KZnVuY3Rpb24gQ29udmVydFRvLUFic29sdXRlUGF0aCB7DQog
ICAgcGFyYW0oDQogICAgICAgIFtzdHJpbmddJFBhdGgsDQogICAgICAgIFtib29sXSAkQWxsb3dVTkMgPSAkZmFsc2UNCiAgICAg
ICAgKQ0KDQogICAgaWYgKFtzdHJpbmddOjpJc051bGxPcldoaXRlU3BhY2UoJFBhdGgpKSB7DQogICAgICAgIHRocm93ICJQYXRo
IGNhbm5vdCBiZSBudWxsIG9yIGVtcHR5Ig0KICAgIH0NCg0KICAgICMgUmVqZWN0IFVOQyBwYXRocw0KICAgIGlmICgtbm90ICRB
bGxvd1VOQykgew0KICAgICAgICBpZiAoJFBhdGggLW1hdGNoICJeXFxcXCIpIHsNCiAgICAgICAgICAgIHRocm93ICJOZXR3b3Jr
IChVTkMpIHBhdGggbm90IGFsbG93ZWQiDQogICAgICAgIH0NCiAgICB9DQoNCiAgICAkdG1wUGF0aCA9ICRQYXRoLlRyaW1FbmQo
J1wnKQ0KDQogICAgIyBJZiBhIHJvb3QgZHJpdmUgcGF0aCAoQzpcKSwgcmV0dXJuIGFzLWlzDQogICAgaWYgKCR0bXBQYXRoIC1t
YXRjaCAiXlthLXpBLVpdOiIpIHsNCiAgICAgICAgcmV0dXJuICR0bXBQYXRoDQogICAgfQ0KDQogICAgIyBIYW5kbGUgcm9vdGVk
IGJ1dCBub3QgZnVsbHkgcXVhbGlmaWVkIHBhdGhzIChccm9vdGRpcikNCiAgICBpZiAoJHRtcFBhdGggLW1hdGNoICJeXFxbXlxc
XSIpIHsNCiAgICAgICAgIyBDb21iaW5lIHdpdGggY3VycmVudCBkcml2ZQ0KICAgICAgICAkY3VycmVudERyaXZlID0gKEdldC1M
b2NhdGlvbikuRHJpdmUuTmFtZSArICI6Ig0KICAgICAgICByZXR1cm4gW1N5c3RlbS5JTy5QYXRoXTo6R2V0RnVsbFBhdGgoJGN1
cnJlbnREcml2ZSArICR0bXBQYXRoKQ0KICAgIH0NCg0KICAgICMgSGFuZGxlIHJlbGF0aXZlIHBhdGhzICguXHN1YmRpciwgLi5c
cGFyZW50LCBzdWJkaXIpDQogICAgaWYgKC1ub3QgW1N5c3RlbS5JTy5QYXRoXTo6SXNQYXRoUm9vdGVkKCR0bXBQYXRoKSkgew0K
ICAgICAgICByZXR1cm4gW1N5c3RlbS5JTy5QYXRoXTo6R2V0RnVsbFBhdGgoKEpvaW4tUGF0aCAtUGF0aCAkUFdELlBhdGggLUNo
aWxkUGF0aCAkdG1wUGF0aCkpDQogICAgfQ0KDQogICAgIyBGb3IgYW55IG90aGVyIGNhc2UsIHRyeSB0byBnZXQgZnVsbCBwYXRo
DQogICAgcmV0dXJuIFtTeXN0ZW0uSU8uUGF0aF06OkdldEZ1bGxQYXRoKCR0bXBQYXRoKQ0KfQ0KDQpmdW5jdGlvbiBDb3B5LUZp
bGVzV2l0aFByb2dyZXNzIHsNCiAgICBwYXJhbSAoDQogICAgICAgIFtzdHJpbmddICRTb3VyY2VQYXRoLA0KICAgICAgICBbc3Ry
aW5nXSAkRGVzdGluYXRpb25QYXRoDQogICAgKQ0KDQogICAgJGZpbGVzID0gR2V0LUNoaWxkSXRlbSAtUGF0aCAkU291cmNlUGF0
aCAtUmVjdXJzZSAtRmlsZQ0KICAgICR0b3RhbEZpbGVzID0gJGZpbGVzLkNvdW50DQogICAgJGN1cnJlbnRGaWxlID0gMA0KDQog
ICAgZm9yZWFjaCAoJGZpbGUgaW4gJGZpbGVzKSB7DQogICAgICAgICRjdXJyZW50RmlsZSsrDQogICAgICAgICRwZXJjZW50Q29t
cGxldGUgPSBbbWF0aF06OlJvdW5kKCgkY3VycmVudEZpbGUgLyAkdG90YWxGaWxlcykgKiAxMDAsIDIpDQogICAgICAgICRkZXN0
aW5hdGlvbkZpbGUgPSAkZmlsZS5GdWxsTmFtZSAtcmVwbGFjZSBbcmVnZXhdOjpFc2NhcGUoJFNvdXJjZVBhdGgpLCAkRGVzdGlu
YXRpb25QYXRoDQoNCiAgICAgICAgJGRlc3RpbmF0aW9uRGlyID0gW1N5c3RlbS5JTy5QYXRoXTo6R2V0RGlyZWN0b3J5TmFtZSgk
ZGVzdGluYXRpb25GaWxlKQ0KICAgICAgICBpZiAoLW5vdCAoVGVzdC1QYXRoIC1QYXRoICRkZXN0aW5hdGlvbkRpcikpIHsNCiAg
ICAgICAgICAgIE5ldy1JdGVtIC1JdGVtVHlwZSBEaXJlY3RvcnkgLVBhdGggJGRlc3RpbmF0aW9uRGlyIC1Gb3JjZSB8IE91dC1O
dWxsDQogICAgICAgIH0NCg0KICAgICAgICAjIGlmIHRoZSBmaWxlIGlzIGxhcmdlciB0aGFuIDVNQiwgdXNlIHRoZSBDb3B5LUxh
cmdlRmlsZVdpdGhQcm9ncmVzIGZ1bmN0aW9uDQogICAgICAgIGlmICgkZmlsZS5MZW5ndGggLWd0IDVNQikgew0KICAgICAgICAg
ICAgQ29weS1MYXJnZUZpbGVXaXRoUHJvZ3JlcyAtU291cmNlUGF0aCAkZmlsZS5GdWxsTmFtZSAtRGVzdGluYXRpb25QYXRoICRk
ZXN0aW5hdGlvbkZpbGUNCiAgICAgICAgICAgIGNvbnRpbnVlDQogICAgICAgIH0gZWxzZXsNCiAgICAgICAgICAgIENvcHktSXRl
bSAtUGF0aCAkZmlsZS5GdWxsTmFtZSAtRGVzdGluYXRpb24gJGRlc3RpbmF0aW9uRmlsZSAtRm9yY2UNCiAgICAgICAgfQ0KDQog
ICAgICAgIFdyaXRlLVByb2dyZXNzIC1BY3Rpdml0eSAiQ29weWluZyBmaWxlcyIgLVN0YXR1cyAiY29weWluZyBbJGZpbGVdIiAt
UGVyY2VudENvbXBsZXRlICRwZXJjZW50Q29tcGxldGUNCiAgICB9DQogICAgV3JpdGUtUHJvZ3Jlc3MgLUFjdGl2aXR5ICJDb3B5
aW5nIGZpbGVzIiAtQ29tcGxldGVkDQp9DQoNCmZ1bmN0aW9uIENvcHktTGFyZ2VGaWxlV2l0aFByb2dyZXMgew0KICAgIHBhcmFt
ICgNCiAgICAgICAgW3N0cmluZ10gJFNvdXJjZVBhdGgsDQogICAgICAgIFtzdHJpbmddICREZXN0aW5hdGlvblBhdGgNCiAgICAp
DQoNCiAgICAjIERlZmluZSBzb3VyY2UgYW5kIGRlc3RpbmF0aW9uIGZpbGVzDQogICAgJHNvdXJjZUZpbGUgPSAkU291cmNlUGF0
aA0KICAgICRkZXN0aW5hdGlvbkZpbGUgPSAkRGVzdGluYXRpb25QYXRoDQogICAgJGZpbGVOYW1lID0gW1N5c3RlbS5JTy5QYXRo
XTo6R2V0RmlsZU5hbWUoJHNvdXJjZUZpbGUpDQoNCiAgICAjIEdldCB0aGUgdG90YWwgc2l6ZSBvZiB0aGUgc291cmNlIGZpbGUN
CiAgICAkdG90YWxTaXplID0gKEdldC1JdGVtICRzb3VyY2VGaWxlKS5MZW5ndGgNCg0KICAgICMgT3BlbiBmaWxlIHN0cmVhbXMN
CiAgICAkc291cmNlU3RyZWFtID0gW1N5c3RlbS5JTy5GaWxlXTo6T3BlblJlYWQoJHNvdXJjZUZpbGUpDQogICAgJGRlc3RpbmF0
aW9uU3RyZWFtID0gW1N5c3RlbS5JTy5GaWxlXTo6Q3JlYXRlKCRkZXN0aW5hdGlvbkZpbGUpDQoNCiAgICAjIERlZmluZSBidWZm
ZXIgc2l6ZSAoZS5nLiwgMSBNQikNCiAgICAkYnVmZmVyU2l6ZSA9IDEwTUINCiAgICAkYnVmZmVyID0gTmV3LU9iamVjdCBieXRl
W10gJGJ1ZmZlclNpemUNCiAgICAkdG90YWxSZWFkID0gMA0KDQogICAgIyBDb3B5IGluIGNodW5rcw0KICAgIHRyeSB7DQogICAg
ICAgIHdoaWxlICgoJGJ5dGVzUmVhZCA9ICRzb3VyY2VTdHJlYW0uUmVhZCgkYnVmZmVyLCAwLCAkYnVmZmVyU2l6ZSkpIC1ndCAw
KSB7DQogICAgICAgICAgICAjIFdyaXRlIHRvIGRlc3RpbmF0aW9uDQogICAgICAgICAgICAkZGVzdGluYXRpb25TdHJlYW0uV3Jp
dGUoJGJ1ZmZlciwgMCwgJGJ5dGVzUmVhZCkNCg0KICAgICAgICAgICAgIyBVcGRhdGUgdG90YWwgcmVhZA0KICAgICAgICAgICAg
JHRvdGFsUmVhZCArPSAkYnl0ZXNSZWFkDQoNCiAgICAgICAgICAgICMgQ2FsY3VsYXRlIHByb2dyZXNzDQogICAgICAgICAgICAk
cGVyY2VudENvbXBsZXRlID0gW21hdGhdOjpSb3VuZCgoJHRvdGFsUmVhZCAvICR0b3RhbFNpemUpICogMTAwLCAyKQ0KDQogICAg
ICAgICAgICAjIERpc3BsYXkgcHJvZ3Jlc3MNCiAgICAgICAgICAgIFdyaXRlLVByb2dyZXNzIC1BY3Rpdml0eSAiQ29weWluZyBm
aWxlcyIgLVN0YXR1cyAiY29weWluZyBbJGZpbGVOYW1lXSAkcGVyY2VudENvbXBsZXRlJSBjb21wbGV0ZSIgLVBlcmNlbnRDb21w
bGV0ZSAkcGVyY2VudENvbXBsZXRlDQogICAgICAgIH0NCiAgICAgICAgV3JpdGUtUHJvZ3Jlc3MgLUFjdGl2aXR5ICJDb3B5aW5n
IGZpbGUiIC1Db21wbGV0ZWQNCiAgICB9DQogICAgZmluYWxseSB7DQogICAgICAgICMgQ2xvc2Ugc3RyZWFtcw0KICAgICAgICAk
c291cmNlU3RyZWFtLkNsb3NlKCkNCiAgICAgICAgJGRlc3RpbmF0aW9uU3RyZWFtLkNsb3NlKCkNCiAgICB9DQp9DQoNCmZ1bmN0
aW9uIENvcHktMjAyM0Jvb3RCaW5zIHsNCg0KICAgICRib290V2ltUGF0aCA9ICRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVf
UGF0aCArICJcc291cmNlc1xib290LndpbSINCiAgICAjIE1ha2Ugc3VyZSB3ZSBoYXZlIGEgYm9vdC53aW0gZmlsZQ0KICAgIGlm
ICgtbm90IChUZXN0LVBhdGggLVBhdGggJGJvb3RXaW1QYXRoKSkgew0KICAgICAgICBXcml0ZS1Ib3N0ICJbJGdsb2JhbDpTcmNf
TWVkaWFfUGF0aF0gZG9lcyBub3QgYXBwZWFyIHRvIHBvaW50IHRvIHZhbGlkIFdpbmRvd3MgbWVkaWEhIiAtRm9yZWdyb3VuZENv
bG9yIFJlZA0KICAgICAgICByZXR1cm4gJGZhbHNlDQogICAgfQ0KICAgICRib290V2ltTW91bnQgPSAkZ2xvYmFsOldJTV9Nb3Vu
dF9QYXRoDQogICAgV3JpdGUtRGJnLUhvc3QgIk1vdW50aW5nIFskYm9vdFdpbVBhdGhdIg0KICAgIFdyaXRlLUhvc3QgIk1vdW50
aW5nIGJvb3Qud2ltIGZyb20gc3RhZ2VkIG1lZGlhIiAtRm9yZWdyb3VuZENvbG9yIEJsdWUNCiAgICB0cnkgew0KICAgICAgICAk
bW91bnRlZEltYWdlID0gTW91bnQtV2luZG93c0ltYWdlIC1JbWFnZVBhdGggJGJvb3RXaW1QYXRoIC1JbmRleCAxIC1QYXRoICRi
b290V2ltTW91bnQgLVJlYWRPbmx5IC1FcnJvckFjdGlvbiBzdG9wIHwgT3V0LU51bGwNCiAgICAgICAgV3JpdGUtRGJnLUhvc3Qg
Ik1vdW50ZWQgWyRib290V2ltUGF0aF0gLS0+IFskYm9vdFdpbU1vdW50XSINCiAgICB9IGNhdGNoIHsNCiAgICAgICAgV3JpdGUt
SG9zdCAiRmFpbGVkIHRvIG1vdW50IGJvb3Qud2ltIG9mIHRoZSBzb3VyY2UgbWVkaWEhYHJgbk1ha2Ugc3VyZSAtU3RhZ2luZ0Rp
ciBpcyB0YXJnZXRpbmcgYW4gTlRGUyBmb3JtYXR0ZWQgZmlsZSBzeXN0ZW0gKFJlRlMgaXMgbm90IHN1cHBvcnRlZCBmb3IgV0lN
IG1vdW50aW5nKS4iIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgIFdyaXRlLUhvc3QgJF8uRXhjZXB0aW9uLk1lc3NhZ2Ug
LUZvcmVncm91bmRDb2xvciBSZWQNCiAgICAgICAgcmV0dXJuICRmYWxzZQ0KICAgIH0NCg0KICAgICRleF9iaW5zX3BhdGggPSAk
Ym9vdFdpbU1vdW50ICsgIlxXaW5kb3dzXEJvb3RcRUZJX0VYIg0KICAgICRleF9mb250c19wYXRoID0gJGJvb3RXaW1Nb3VudCAr
ICJcV2luZG93c1xCb290XEZPTlRTX0VYIg0KICAgICRleF9kdmRfcGF0aCA9ICRib290V2ltTW91bnQgKyAiXFdpbmRvd3NcQm9v
dFxEVkRfRVgiDQoNCiAgICAjIE1ha2Ugc3VyZSB0aGUgZGlyZWN0b3JpZXMgZXhpc3QNCiAgICBpZiAoLW5vdCAoVGVzdC1QYXRo
IC1QYXRoICRleF9kdmRfcGF0aCkgLW9yDQogICAgICAgIC1ub3QgKFRlc3QtUGF0aCAtUGF0aCAkZXhfZm9udHNfcGF0aCkgLW9y
DQogICAgICAgIC1ub3QgKFRlc3QtUGF0aCAtUGF0aCAkZXhfYmluc19wYXRoKSkgew0KICAgICAgICBXcml0ZS1Ib3N0ICItTWVk
aWFQYXRoIFskKChHZXQtSXRlbSAtUGF0aCAkZ2xvYmFsOlNyY19NZWRpYV9QYXRoKS5OYW1lKV0gZG9lcyBub3QgaGF2ZSByZXF1
aXJlZCBiaW5hcmllcy4iIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgIFdyaXRlLUhvc3QgIk1ha2Ugc3VyZSBhbGwgcmVx
dWlyZWQgdXBkYXRlcyAoMjAyNC00QiBvciBsYXRlcikgaGF2ZSBiZWVuIGFwcGxpZWQuIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0K
ICAgICAgICBXcml0ZS1Ib3N0ICJbJGdsb2JhbDpUZW1wX01lZGlhX1RvX1VwZGF0ZV9QYXRoXSBzdGFnZWQgYnV0IHdhcyBub3Qg
dXBkYXRlZCEiIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgIHJldHVybiAkZmFsc2UNCiAgICB9DQoNCiAgICBXcml0ZS1I
b3N0ICJVcGRhdGluZyBzdGFnZWQgbWVkaWEgdG8gdXNlIGJvb3QgYmluYXJpZXMgc2lnbmVkIHdpdGggJ1dpbmRvd3MgVUVGSSBD
QSAyMDIzJyBjZXJ0aWZpY2F0ZSIgLUZvcmVncm91bmRDb2xvciBCbHVlDQoNCiAgICB0cnkgew0KICAgICAgICAjIFNwZWNpYWwg
Y2FzZSB0aGUgYXJjaGl0ZWN0dXJlIHNwZWNpZmljIGJpbmFyeSBuYW1lDQogICAgICAgICRib290bWdyX2FyY2h2ZXIgPSAiYm9v
dHg2NC5lZmkiDQogICAgICAgIGlmIChUZXN0LVBhdGggLVBhdGggJGdsb2JhbDpUZW1wX01lZGlhX1RvX1VwZGF0ZV9QYXRoXGVm
aVxib290XGJvb3RhYTY0LmVmaSkgew0KICAgICAgICAgICAgJGJvb3RtZ3JfYXJjaHZlciA9ICJib290YWE2NC5lZmkiICMgQVJN
NjQNCiAgICAgICAgfQ0KDQogICAgICAgICMgQ29weSAkZXhfYmluc19wYXRoXGJvb3RtZ3Jmd19FWC5lZmkgdG8gJGdsb2JhbDpU
ZW1wX01lZGlhX1RvX1VwZGF0ZV9QYXRoXGVmaVxib290XGJvb3R4NjQuZWZpDQogICAgICAgIFdyaXRlLURiZy1Ib3N0ICJDb3B5
aW5nIFskZXhfYmluc19wYXRoXGJvb3RtZ2Z3X0VYLmVmaV0gdG8gWyRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVfUGF0aFxl
ZmlcYm9vdFwkYm9vdG1ncl9hcmNodmVyXSINCiAgICAgICAgQ29weS1JdGVtIC1QYXRoICRleF9iaW5zX3BhdGgiXGJvb3RtZ2Z3
X0VYLmVmaSIgLURlc3RpbmF0aW9uICRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVfUGF0aCJcZWZpXGJvb3RcIiRib290bWdy
X2FyY2h2ZXIgLUZvcmNlIC1FcnJvckFjdGlvbiBzdG9wIHwgT3V0LU51bGwNCg0KICAgICAgICAjIENvcHkgJGV4X2JpbnNfcGF0
aFxib290bWdyX0VYLmVmaSB0byAkZ2xvYmFsOlRlbXBfTWVkaWFfVG9fVXBkYXRlX1BhdGhcYm9vdG1nci5lZmkgKGJ1dCBvbmx5
IGlmIGl0IGV4aXN0cykNCiAgICAgICAgIyBOb3RlIHRoYXQgdGhpcyBmaWxlIHRlY2huaWNhbGx5IGlzIG5vdCBzaWduZWQgd2l0
aCB0aGUgJ1dpbmRvd3MgVUVGSSBDQSAyMDIzJyBjZXJ0aWZpY2F0ZSwgYnV0IGlmIHByZXNlbnQgaW4gdGhlIHVwZGF0ZSwgaXQg
c2hvdWxkIGJlIGNvcGllZC4NCiAgICAgICAgaWYgKChUZXN0LVBhdGggLVBhdGggJGV4X2JpbnNfcGF0aCJcYm9vdG1ncl9FWC5l
ZmkiKSkgew0KICAgICAgICAgICAgICMgQ29weSAgJGV4X2JpbnNfcGF0aFxib290bWdyX0VYLmVmaSB0byAkZ2xvYmFsOlRlbXBf
TWVkaWFfVG9fVXBkYXRlX1BhdGhcYm9vdG1nci5lZmkNCiAgICAgICAgICAgIFdyaXRlLURiZy1Ib3N0ICJDb3B5aW5nIFskZXhf
Ymluc19wYXRoXGJvb3RtZ3JfRVguZWZpXSB0byBbJGdsb2JhbDpUZW1wX01lZGlhX1RvX1VwZGF0ZV9QYXRoXGJvb3RtZ3IuZWZp
XSINCiAgICAgICAgICAgIENvcHktSXRlbSAtUGF0aCAkZXhfYmluc19wYXRoIlxib290bWdyX0VYLmVmaSIgLURlc3RpbmF0aW9u
ICRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVfUGF0aCJcYm9vdG1nci5lZmkiIC1Gb3JjZSAtRXJyb3JBY3Rpb24gc3RvcCB8
IE91dC1OdWxsDQogICAgICAgIH0gZWxzZSB7DQogICAgICAgICAgICBXcml0ZS1EYmctSG9zdCAiWyRleF9iaW5zX3BhdGhcYm9v
dG1ncl9FWC5lZmldIGRvZXMgbm90IGV4aXN0LiBTa2lwcGluZy4iDQogICAgICAgIH0NCg0KICAgICAgICAjIENvcHkgJGV4X2R2
ZF9wYXRoXEVGSVxlbi1VU1xlZmlzeXNfRVguYmluIHRvICRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVfUGF0aFxlZmlcbWlj
cm9zb2Z0XGJvb3RcDQogICAgICAgIFdyaXRlLURiZy1Ib3N0ICJDb3B5aW5nIFskZXhfZHZkX3BhdGhcRUZJXGVuLVVTXGVmaXN5
c19FWC5iaW5dIHRvIFskZ2xvYmFsOlRlbXBfTWVkaWFfVG9fVXBkYXRlX1BhdGhcZWZpXG1pY3Jvc29mdFxib290XGVmaXN5c19l
eC5iaW5dIg0KICAgICAgICBDb3B5LUl0ZW0gLVBhdGggJGV4X2R2ZF9wYXRoIlxFRklcZW4tVVNcZWZpc3lzX0VYLmJpbiIgLURl
c3RpbmF0aW9uICRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVfUGF0aCJcZWZpXG1pY3Jvc29mdFxib290XGVmaXN5c19leC5i
aW4iIC1Gb3JjZSAtRXJyb3JBY3Rpb24gc3RvcCB8IE91dC1OdWxsDQoNCiAgICAgICAgIyBDb3B5ICRleF9mb250c19wYXRoXCog
dG8gJGdsb2JhbDpUZW1wX01lZGlhX1RvX1VwZGF0ZV9QYXRoXGVmaVxtaWNyb3NvZnRcYm9vdFxmb250c19leA0KICAgICAgICBX
cml0ZS1EYmctSG9zdCAiQ29weWluZyBbJGV4X2ZvbnRzX3BhdGhcKl0gdG8gWyRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVf
UGF0aFxlZmlcbWljcm9zb2Z0XGJvb3RcZm9udHNfZXhdIg0KICAgICAgICBOZXctSXRlbSAtSXRlbVR5cGUgRGlyZWN0b3J5IC1Q
YXRoICRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVfUGF0aCJcZWZpXG1pY3Jvc29mdFxib290XGZvbnRzX2V4IiAtRm9yY2Ug
fCBPdXQtTnVsbA0KICAgICAgICBDb3B5LUl0ZW0gLVBhdGggJGV4X2ZvbnRzX3BhdGgiXCoiIC1EZXN0aW5hdGlvbiAkZ2xvYmFs
OlRlbXBfTWVkaWFfVG9fVXBkYXRlX1BhdGgiXGVmaVxtaWNyb3NvZnRcYm9vdFxmb250c19leFwiIC1Gb3JjZSAtRXJyb3JBY3Rp
b24gc3RvcCB8IE91dC1OdWxsDQoNCiAgICAgICAgIyBSZW5hbWUgJGdsb2JhbDpUZW1wX01lZGlhX1RvX1VwZGF0ZV9QYXRoXGVm
aVxtaWNyb3NvZnRcYm9vdFxmb250c19leFwqX0VYLnR0ZiB0byAqLnR0Zg0KICAgICAgICBXcml0ZS1EYmctSG9zdCAiUmVuYW1p
bmcgWyRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVfUGF0aFxlZmlcbWljcm9zb2Z0XGJvb3RcZm9udHNfZXhcKl9FWC50dGZd
IHRvIFsqLnR0Zl0iDQogICAgICAgIEdldC1DaGlsZEl0ZW0gLVBhdGggJGdsb2JhbDpUZW1wX01lZGlhX1RvX1VwZGF0ZV9QYXRo
IlxlZmlcbWljcm9zb2Z0XGJvb3RcZm9udHNfZXgiIC1GaWx0ZXIgIipfRVgudHRmIiB8IFJlbmFtZS1JdGVtIC1OZXdOYW1lIHsg
JF8uTmFtZSAtcmVwbGFjZSAnX0VYJywgJycgfSAtRm9yY2UgLUVycm9yQWN0aW9uIHN0b3ANCg0KICAgICAgICAjIENvcHkgJGds
b2JhbDpUZW1wX01lZGlhX1RvX1VwZGF0ZV9QYXRoXGVmaVxtaWNyb3NvZnRcYm9vdFxmb250c19leFwqIHRvICRnbG9iYWw6VGVt
cF9NZWRpYV9Ub19VcGRhdGVfUGF0aFxlZmlcbWljcm9zb2Z0XGJvb3RcZm9udHMNCiAgICAgICAgV3JpdGUtRGJnLUhvc3QgIkNv
cHlpbmcgWyRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVfUGF0aFxlZmlcbWljcm9zb2Z0XGJvb3RcZm9udHNfZXhcKl0gdG8g
WyRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVfUGF0aFxlZmlcbWljcm9zb2Z0XGJvb3RcZm9udHNdIg0KICAgICAgICBDb3B5
LUl0ZW0gLVBhdGggJGdsb2JhbDpUZW1wX01lZGlhX1RvX1VwZGF0ZV9QYXRoIlxlZmlcbWljcm9zb2Z0XGJvb3RcZm9udHNfZXhc
KiIgLURlc3RpbmF0aW9uICRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVfUGF0aCJcZWZpXG1pY3Jvc29mdFxib290XGZvbnRz
IiAtRm9yY2UgLUVycm9yQWN0aW9uIHN0b3AgfCBPdXQtTnVsbA0KDQogICAgICAgICMgUmVtb3ZlICRnbG9iYWw6VGVtcF9NZWRp
YV9Ub19VcGRhdGVfUGF0aFxlZmlcbWljcm9zb2Z0XGJvb3RcZm9udHNfZXgNCiAgICAgICAgV3JpdGUtRGJnLUhvc3QgIlJlbW92
aW5nIFskZ2xvYmFsOlRlbXBfTWVkaWFfVG9fVXBkYXRlX1BhdGhcZWZpXG1pY3Jvc29mdFxib290XGZvbnRzX2V4XSINCiAgICAg
ICAgUmVtb3ZlLUl0ZW0gLVBhdGggJGdsb2JhbDpUZW1wX01lZGlhX1RvX1VwZGF0ZV9QYXRoIlxlZmlcbWljcm9zb2Z0XGJvb3Rc
Zm9udHNfZXgiIC1SZWN1cnNlIC1Gb3JjZSAtRXJyb3JBY3Rpb24gc3RvcCB8IE91dC1OdWxsDQoNCiAgICAgICAgIyBDb3B5IGJv
b3Quc3RsIGZyb20gdGhlIG1vdW50ZWQgYm9vdC53aW0gdG8gdGhlIHN0YWdlZCBtZWRpYSBpZiBub3QgYWxyZWFkeSBwcmVzZW50
DQogICAgICAgICRib290U3RsU291cmNlID0gJGJvb3RXaW1Nb3VudCArICJcV2luZG93c1xCb290XEVGSVxib290LnN0bCINCiAg
ICAgICAgJGJvb3RTdGxEZXN0ID0gJGdsb2JhbDpUZW1wX01lZGlhX1RvX1VwZGF0ZV9QYXRoICsgIlxFRklcTWljcm9zb2Z0XEJv
b3RcYm9vdC5zdGwiDQogICAgICAgIGlmICgtbm90IChUZXN0LVBhdGggLVBhdGggJGJvb3RTdGxTb3VyY2UpKSB7DQogICAgICAg
ICAgICBXcml0ZS1EYmctSG9zdCAiW2Jvb3Quc3RsXSBub3QgZm91bmQgaW4gbW91bnRlZCBib290LndpbSBhdCBbJGJvb3RTdGxT
b3VyY2VdLiBTa2lwcGluZy4iDQogICAgICAgIH0gZWxzZSB7DQogICAgICAgICAgICBXcml0ZS1EYmctSG9zdCAiQ29weWluZyBb
JGJvb3RTdGxTb3VyY2VdIHRvIFskYm9vdFN0bERlc3RdIg0KICAgICAgICAgICAgQ29weS1JdGVtIC1QYXRoICRib290U3RsU291
cmNlIC1EZXN0aW5hdGlvbiAkYm9vdFN0bERlc3QgLUZvcmNlIC1FcnJvckFjdGlvbiBzdG9wIHwgT3V0LU51bGwNCiAgICAgICAg
fQ0KDQogICAgfSBjYXRjaCB7DQogICAgICAgIFdyaXRlLUhvc3QgIiRfIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICBy
ZXR1cm4gJGZhbHNlDQogICAgfQ0KDQogICAgaWYgKCRnbG9iYWw6V0lNX01vdW50X1BhdGgpIHsNCiAgICAgICAgV3JpdGUtRGJn
LUhvc3QgIkRpc21vdW50aW5nIFskZ2xvYmFsOldJTV9Nb3VudF9QYXRoXSINCiAgICAgICAgdHJ5IHsNCiAgICAgICAgICAgIERp
c21vdW50LVdpbmRvd3NJbWFnZSAtUGF0aCAkZ2xvYmFsOldJTV9Nb3VudF9QYXRoIC1EaXNjYXJkIC1FcnJvckFjdGlvbiBzdG9w
IHwgT3V0LU51bGwNCiAgICAgICAgICAgIHRyeSB7DQogICAgICAgICAgICAgICAgV3JpdGUtRGJnLUhvc3QgIlJlbW92aW5nIFdJ
TSBtb3VudCBwYXRoIFskZ2xvYmFsOldJTV9Nb3VudF9QYXRoXSINCiAgICAgICAgICAgICAgICBSZW1vdmUtSXRlbSAtUGF0aCAk
Z2xvYmFsOldJTV9Nb3VudF9QYXRoIC1SZWN1cnNlIC1Gb3JjZSAtRXJyb3JBY3Rpb24gc3RvcCB8IE91dC1OdWxsDQogICAgICAg
ICAgICAgICAgJGdsb2JhbDpXSU1fTW91bnRfUGF0aCA9ICRudWxsDQogICAgICAgICAgICB9IGNhdGNoIHsNCiAgICAgICAgICAg
ICAgICBXcml0ZS1Ib3N0ICJGYWlsZWQgdG8gcmVtb3ZlIFdJTSBtb3VudCBwYXRoIFskZ2xvYmFsOldJTV9Nb3VudF9QYXRoXSIg
LUZvcmVncm91bmRDb2xvciBSZWQNCiAgICAgICAgICAgICAgICBXcml0ZS1Ib3N0ICRfLkV4Y2VwdGlvbi5NZXNzYWdlIC1Gb3Jl
Z3JvdW5kQ29sb3IgUmVkDQogICAgICAgICAgICB9DQogICAgICAgIH0gY2F0Y2ggew0KICAgICAgICAgICAgV3JpdGUtSG9zdCAi
RmFpbGVkIHRvIGRpc21vdW50IFdJTSBbJGdsb2JhbDpXSU1fTW91bnRfUGF0aF0iIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAg
ICAgICAgICBXcml0ZS1Ib3N0ICRfLkV4Y2VwdGlvbi5NZXNzYWdlIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgIH0NCiAg
ICB9DQogICAgcmV0dXJuICR0cnVlDQp9DQoNCmZ1bmN0aW9uIENyZWF0ZS1JU09NZWRpYSB7DQogICAgcGFyYW0gKA0KICAgICAg
ICAgW3N0cmluZ10gJElTT1BhdGgNCiAgICAgKQ0KDQogICAgIFdyaXRlLUhvc3QgIldyaXRpbmcgJ1dpbmRvd3MgVUVGSSBDQSAy
MDIzJyBib290YWJsZSBJU08gbWVkaWEgYXQgbG9jYXRpb24gWyRJU09QYXRoXSIgLUZvcmVncm91bmRDb2xvciBCbHVlDQoNCiAg
ICAgIyBJZiAkSVNPTGFiZWwgaXMgbm90IHNldCwgdGhlbiBkZWZhdWx0IHRvICJXSU5ET1dTMjAyM1BDQUlTTyINCiAgICBpZiAo
LW5vdCAkZ2xvYmFsOklTT19MYWJlbCkgew0KICAgICAgICAkZ2xvYmFsOklTT19MYWJlbCA9ICJXSU4yMDIzUENBSVNPIg0KICAg
IH0NCg0KICAgICMgR2VuZXJhdGUgYSB0aW1lc3RhbXAgc3RyaW5nIGluIHRoZSBmb2xsb3dpbmcgZm9ybWF0OiBtbS9kZC95eXl5
LGhoOm1tOnNzDQogICAgJHRpbWVzdGFtcCA9IEdldC1EYXRlIC1Gb3JtYXQgIk1NL2RkL3l5eXksSEg6bW06c3MiDQoNCiAgICAk
cnVuQ29tbWFuZCA9ICItbCRnbG9iYWw6SVNPX0xhYmVsIC10JHRpbWVzdGFtcCAtYm9vdGRhdGE6MiNwMCxlLGIkZ2xvYmFsOlRl
bXBfTWVkaWFfVG9fVXBkYXRlX1BhdGhcYm9vdFxldGZzYm9vdC5jb20jcEVGLGUsYiRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRh
dGVfUGF0aFxlZmlcbWljcm9zb2Z0XGJvb3RcZWZpc3lzX2V4LmJpbiAtdTIgLXVkZnZlcjEwMiAtbyAkZ2xvYmFsOlRlbXBfTWVk
aWFfVG9fVXBkYXRlX1BhdGggYCIkKCRJU09QYXRoKWAiIg0KDQogICAgV3JpdGUtRGJnLUhvc3QgIlJ1bm5pbmcgWyRnbG9iYWw6
b3NjZGltZ19leGUgJHJ1bkNvbW1hbmRdIg0KICAgIHRyeSB7DQoNCiAgICAgICAgIyBFeHRyYWN0IHRoZSBkaXJlY3RvcnkgcG9y
dGlvbiBvZiAkSVNPUGF0aA0KICAgICAgICAkaXNvRGlyUGF0aCA9IFNwbGl0LVBhdGggLVBhcmVudCAkSVNPUGF0aA0KDQogICAg
ICAgICMgTWFrZSBzdXJlIElTTyBwYXRoIGlzIHZhbGlkIG9yIHRoZSBjYWxsIHRvIG9zY2RpbWcuZXhlIHdpbGwgZmFpbA0KICAg
ICAgICBpZiAoLW5vdCAoVGVzdC1QYXRoICRpc29EaXJQYXRoKSkgew0KICAgICAgICAgICAgV3JpdGUtRGJnLUhvc3QgIklTT1Bh
dGggWyRpc29EaXJQYXRoXSBub3QgdmFsaWQuIENyZWF0aW5nIGl0LiINCiAgICAgICAgICAgIE5ldy1JdGVtIC1JdGVtVHlwZSBE
aXJlY3RvcnkgLVBhdGggJGlzb0RpclBhdGggLUZvcmNlIHwgT3V0LU51bGwNCiAgICAgICAgfQ0KDQogICAgICAgIFdyaXRlLURi
Zy1Ib3N0ICJXcml0aW5nIFskSVNPUGF0aF0iDQogICAgICAgIFN0YXJ0LVByb2Nlc3MgLUZpbGVQYXRoICRnbG9iYWw6b3NjZGlt
Z19leGUgLUFyZ3VtZW50TGlzdCAkcnVuQ29tbWFuZCAtV2FpdCAtTm9OZXdXaW5kb3cgLUVycm9yQWN0aW9uIFN0b3AgfCBPdXQt
TnVsbA0KICAgIH0gY2F0Y2ggew0KICAgICAgICBXcml0ZS1Ib3N0ICJGYWlsZWQgdG8gY3JlYXRlIElTTyBbJElTT1BhdGhdIiAt
Rm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICBXcml0ZS1Ib3N0ICRfLkV4Y2VwdGlvbi5NZXNzYWdlIC1Gb3JlZ3JvdW5kQ29s
b3IgUmVkDQogICAgICAgIHJldHVybiAkZmFsc2UNCiAgICB9DQogICAgcmV0dXJuICR0cnVlDQp9DQoNCmZ1bmN0aW9uIENyZWF0
ZS1VU0JNZWRpYSB7DQogICAgcGFyYW0gKA0KICAgICAgICAgW3N0cmluZ10gJFVTQkRyaXZlLA0KICAgICAgICAgW3N0cmluZ10g
JEZpbGVTeXN0ZW0NCiAgICAgKQ0KDQogICAgV3JpdGUtSG9zdCAiQ3JlYXRpbmcgJ1dpbmRvd3MgVUVGSSBDQSAyMDIzJyBib290
YWJsZSBVU0IgbWVkaWEgb24gZHJpdmUgWyRVU0JEcml2ZV0iIC1Gb3JlZ3JvdW5kQ29sb3IgQmx1ZQ0KDQogICAgJHZvbHVtZSA9
IEdldC1Wb2x1bWUgLURyaXZlTGV0dGVyICRVU0JEcml2ZS5UcmltRW5kKCc6JykNCiAgICAkY3VycmVudExhYmVsID0gJHZvbHVt
ZS5GaWxlU3lzdGVtTGFiZWwNCg0KICAgIGlmICgtbm90ICRjdXJyZW50TGFiZWwpIHsNCiAgICAgICAgJGN1cnJlbnRMYWJlbCA9
ICJCT09UMjAyM1BDQSINCiAgICB9DQoNCiAgICAkZmlsZVN5c3RlbSA9ICRGaWxlU3lzdGVtDQogICAgaWYgKC1ub3QgJEZpbGVT
eXN0ZW0pIHsNCiAgICAgICAgJGZpbGVTeXN0ZW0gPSAiRkFUMzIiDQogICAgfQ0KDQogICAgIyBGb3JtYXQgdGhlIGRyaXZlIHVz
aW5nIHRoZSBleGlzdGluZyBsYWJlbA0KICAgIHRyeSB7DQogICAgICAgIFdyaXRlLURiZy1Ib3N0ICJGb3JtYXR0aW5nIGRyaXZl
IFskVVNCRHJpdmVdIGFzICRmaWxlU3lzdGVtIg0KICAgICAgICBGb3JtYXQtVm9sdW1lIC1Ecml2ZUxldHRlciAkVVNCRHJpdmUu
VHJpbUVuZCgnOicpIC1GaWxlU3lzdGVtICRmaWxlU3lzdGVtIC1OZXdGaWxlU3lzdGVtTGFiZWwgJGN1cnJlbnRMYWJlbCAtRm9y
Y2UgLUVycm9yQWN0aW9uIHN0b3AgfCBPdXQtTnVsbA0KICAgIH0gY2F0Y2ggew0KICAgICAgICBXcml0ZS1Ib3N0ICJGYWlsZWQg
dG8gZm9ybWF0IGRyaXZlIFskVVNCRHJpdmVdIGFzICRmaWxlU3lzdGVtIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICBX
cml0ZS1Ib3N0ICRfLkV4Y2VwdGlvbi5NZXNzYWdlIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgIHJldHVybiAkZmFsc2UN
CiAgICB9DQoNCiAgICB0cnkgew0KICAgICAgICAjIElmIEZBVDMyIGFuZCBpbnN0YWxsLndpbSBpcyBsYXJnZXIgdGhhbiA0R0Ig
dGhlbiBzcGxpdCBpdA0KICAgICAgICBpZiAoJGZpbGVTeXN0ZW0gLWVxICJGQVQzMiIpIHsNCiAgICAgICAgICAgICRpbnN0YWxs
V2ltUGF0aCA9ICRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVfUGF0aCArICJcc291cmNlc1xpbnN0YWxsLndpbSINCiAgICAg
ICAgICAgIGlmICgoVGVzdC1QYXRoIC1QYXRoICRpbnN0YWxsV2ltUGF0aCkgLWFuZCAoKEdldC1JdGVtIC1QYXRoICRpbnN0YWxs
V2ltUGF0aCkuTGVuZ3RoIC1ndCA0R0IpKSB7DQoNCiAgICAgICAgICAgICAgICBXcml0ZS1EYmctSG9zdCAiWyRpbnN0YWxsV2lt
UGF0aF0gaXMgbGFyZ2VyIHRoYW4gNEdCLCBzcGxpdHRpbmcgaXQiDQogICAgICAgICAgICAgICAgJGluc3RhbGxTd21QYXRoID0g
JGdsb2JhbDpUZW1wX01lZGlhX1RvX1VwZGF0ZV9QYXRoICsgIlxzb3VyY2VzXGluc3RhbGwuc3dtIg0KICAgICAgICAgICAgICAg
ICRpbnN0YWxsU3dtU2l6ZSA9IDQwMDANCiAgICAgICAgICAgICAgICBXcml0ZS1Ib3N0ICJVcGRhdGluZyBNZWRpYSB0byBiZSBG
QVQzMiBjb21wYXRpYmxlIiAtRm9yZWdyb3VuZENvbG9yIEJsdWUNCiAgICAgICAgICAgICAgICBTcGxpdC1XaW5kb3dzSW1hZ2Ug
LUltYWdlUGF0aCAkaW5zdGFsbFdpbVBhdGggLVNwbGl0SW1hZ2VQYXRoICRpbnN0YWxsU3dtUGF0aCAtRmlsZVNpemUgJGluc3Rh
bGxTd21TaXplIC1FcnJvckFjdGlvbiBzdG9wIHwgT3V0LU51bGwNCg0KICAgICAgICAgICAgICAgICMgUmVtb3ZlIHRoZSBvcmln
aW5hbCBpbnN0YWxsLndpbQ0KICAgICAgICAgICAgICAgIFJlbW92ZS1JdGVtIC1QYXRoICRpbnN0YWxsV2ltUGF0aCAtRm9yY2Ug
LUVycm9yQWN0aW9uIHN0b3AgfCBPdXQtTnVsbA0KICAgICAgICAgICAgfQ0KICAgICAgICB9DQoNCiAgICAgICAgV3JpdGUtRGJn
LUhvc3QgIkNvcHlpbmcgbWVkaWEgdG8gVVNCIGRyaXZlIFskVVNCRHJpdmVcXSINCiAgICAgICAgQ29weS1GaWxlc1dpdGhQcm9n
cmVzcyAtU291cmNlUGF0aCAiJGdsb2JhbDpUZW1wX01lZGlhX1RvX1VwZGF0ZV9QYXRoIiAtRGVzdGluYXRpb25QYXRoICIkVVNC
RHJpdmVcIg0KICAgIH0gY2F0Y2ggew0KICAgICAgICBXcml0ZS1Ib3N0ICRfLkV4Y2VwdGlvbi5NZXNzYWdlIC1Gb3JlZ3JvdW5k
Q29sb3IgUmVkDQogICAgICAgIHJldHVybiAkZmFsc2UNCiAgICB9DQoNCiAgICByZXR1cm4gJHRydWUNCn0NCmZ1bmN0aW9uIFVw
ZGF0ZS1Mb2NhbE1lZGlhIHsNCg0KICAgICMgV29yayBoZXJlIHdhcyBhbHJlYWR5IGRvbmUgZHVyaW5nIHN0YWdpbmcgYW5kIENv
cHlCaW5zDQogICAgV3JpdGUtSG9zdCAiQ3JlYXRpbmcgJ1dpbmRvd3MgVUVGSSBDQSAyMDIzJyBib290YWJsZSBsb2NhbCBtZWRp
YSBhdCBsb2NhdGlvbiBbJGdsb2JhbDpUZW1wX01lZGlhX1RvX1VwZGF0ZV9QYXRoXSIgLUZvcmVncm91bmRDb2xvciBCbHVlDQog
ICAgcmV0dXJuICR0cnVlDQp9DQoNClNldC1TdHJpY3RNb2RlIC1WZXJzaW9uIExhdGVzdA0KDQojIEdsb2JhbCB2YXJpYWJsZXMN
CiRnbG9iYWw6U2NyaXB0TmFtZSA9IFNwbGl0LVBhdGggLUxlYWYgJFBTQ29tbWFuZFBhdGgNCiRnbG9iYWw6U3JjX01lZGlhX1Bh
dGggPSAkbnVsbA0KJGdsb2JhbDpTdGFnaW5nX0RpcmVjdG9yeV9QYXRoID0gJG51bGwNCiRnbG9iYWw6U3RhZ2luZ0Rpcl9DcmVh
dGVkID0gJGZhbHNlDQokZ2xvYmFsOlRlbXBfTWVkaWFfVG9fVXBkYXRlX1BhdGggPSAkbnVsbA0KJGdsb2JhbDpXSU1fTW91bnRf
UGF0aCA9ICRudWxsDQokZ2xvYmFsOklTT19Nb3VudF9QYXRoID0gJG51bGwNCiRnbG9iYWw6SVNPX0xhYmVsID0gJG51bGwNCiRn
bG9iYWw6b3NjZGltZ19leGUgPSAkbnVsbA0KJGdsb2JhbDpvc2NkaW1nX2tub3duX2hhc2hlcyA9IEB7DQogICAgIkFNRDY0IiA9
ICJBQkNEMDczMThFQkQ4Q0RCRTI3NEI0NkM5REU3ODgyMERDQTk3MDlENTU4Q0RCQzFGNUQxNzMwOTI0MjY0RDA3Ig0KICAgICJB
Uk02NCIgPSAiQ0RBRTM2NDlGNkE2REU0NUY1MEEwQjVGQjVFMkJCQzA5ODUwM0I5RUVGQjFBRTZBMzk4RkM5NTVCNDM0RjU3OSIN
CiAgICAieDg2IiAgID0gIjg1QUMyREREOTYyMzlEMDM3NTYwRTUzMzY3MjdGOUE4QkUyQjkwMjczNEI5REQ4ODI2NEREN0RCNTYx
MkVGQjkiDQp9DQokZ2xvYmFsOkRiZ19QYXVzZSA9ICRmYWxzZQ0KJGdsb2JhbDpEYmdfT3V0cHV0ID0gJERlYnVnT24NCg0KdHJ5
IHsNCiAgICBXcml0ZS1Ib3N0ICJgcmBuYHJgbk1pY3Jvc29mdCAnV2luZG93cyBVRUZJIENBIDIwMjMnIE1lZGlhIFVwZGF0ZSBT
Y3JpcHQgLSBWZXJzaW9uIDEuNGByYG4iIC1Gb3JlZ3JvdW5kQ29sb3IgRGFya1llbGxvdw0KDQogICAgIyBGaXJzdCB2YWxpZGF0
ZSB0aGF0IHRoZSByZXF1aXJlZCB0b29scy9lbnZpcm9ubWVudCBleGlzdA0KICAgICRyZXN1bHQgPSBWYWxpZGF0ZS1QYXJhbWV0
ZXJzIC1UYXJnZXRUeXBlICRUYXJnZXRUeXBlIC1JU09QYXRoICRJU09QYXRoIC1VU0JEcml2ZSAkVVNCRHJpdmUgLU5ld01lZGlh
UGF0aCAkTmV3TWVkaWFQYXRoIC1GaWxlU3lzdGVtICRGaWxlU3lzdGVtIC1TdGFnaW5nRGlyICRTdGFnaW5nRGlyDQogICAgaWYg
KC1ub3QgJHJlc3VsdCkgew0KICAgICAgICBXcml0ZS1EYmctSG9zdCAiVmFsaWRhdGUtUGFyYW1ldGVycyBmYWlsZWQiDQogICAg
ICAgIFNob3ctVXNhZ2UNCiAgICAgICAgZXhpdA0KICAgIH0NCg0KICAgICMgdmFsaWRhdGUgcGFyYW1zDQogICAgJHJlc3VsdCA9
IFZhbGlkYXRlLVJlcXVpcmVtZW50cyAtVGFyZ2V0VHlwZSAkVGFyZ2V0VHlwZQ0KICAgIGlmICgtbm90ICRyZXN1bHQpIHsNCiAg
ICAgICAgV3JpdGUtRGJnLUhvc3QgIlZhbGlkYXRlLVJlcXVpcmVtZW50cyBmYWlsZWQiDQogICAgICAgIGV4aXQNCiAgICB9DQoN
CiAgICAjIE5vdyBpbml0aWFsaXplIG1lZGlhIHBhdGggcmVxdWlyZW1lbnRzDQogICAgJHJlc3VsdCA9IEluaXRpYWxpemUtTWVk
aWFQYXRocyAtTWVkaWFQYXRoICRNZWRpYVBhdGggLU5ld01lZGlhUGF0aCAkTmV3TWVkaWFQYXRoIC1TdGFnaW5nRGlyICRTdGFn
aW5nRGlyDQogICAgaWYgKC1ub3QgJHJlc3VsdCkgew0KICAgICAgICBXcml0ZS1EYmctSG9zdCAiSW5pdGlhbGl6ZS1NZWRpYVBh
dGggZmFpbGVkIg0KICAgICAgICBFeGVjdXRlLUNsZWFudXANCiAgICAgICAgZXhpdA0KICAgIH0NCg0KICAgICRyZXN1bHQgPSBD
b3B5LTIwMjNCb290Qmlucw0KICAgIGlmICgtbm90ICRyZXN1bHQpIHsNCiAgICAgICAgV3JpdGUtRGJnLUhvc3QgIkNvcHktMjAy
M0Jvb3RCaW5zIGZhaWxlZCINCiAgICAgICAgRXhlY3V0ZS1DbGVhbnVwDQogICAgICAgIGV4aXQNCiAgICB9DQoNCiAgICBzd2l0
Y2ggKCRUYXJnZXRUeXBlKSB7DQogICAgICAgICJJU08iIHsNCiAgICAgICAgICAgICRyZXN1bHQgPSBDcmVhdGUtSVNPTWVkaWEg
LUlTT1BhdGggJElTT1BhdGgNCiAgICAgICAgICAgIGlmICgtbm90ICRyZXN1bHQpIHsNCiAgICAgICAgICAgICAgICBXcml0ZS1I
b3N0ICJJU08gbWVkaWEgY3JlYXRpb24gZmFpbGVkIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICAgICAgfSBlbHNlIHsN
CiAgICAgICAgICAgICAgICBpZiAoVGVzdC1QYXRoIC1QYXRoICRJU09QYXRoKXsNCiAgICAgICAgICAgICAgICAgICAgV3JpdGUt
SG9zdCAiU3VjY2Vzc2Z1bGx5IGNyZWF0ZWQgSVNPIFskSVNPUGF0aF0iIC1Gb3JlZ3JvdW5kQ29sb3IgR3JlZW4NCiAgICAgICAg
ICAgICAgICB9DQogICAgICAgICAgICB9DQogICAgICAgIH0NCiAgICAgICAgIlVTQiIgew0KICAgICAgICAgICAgJHJlc3VsdCA9
IENyZWF0ZS1VU0JNZWRpYSAtVVNCRHJpdmUgJFVTQkRyaXZlIC1GaWxlU3lzdGVtICRGaWxlU3lzdGVtDQogICAgICAgICAgICBp
ZiAoLW5vdCAkcmVzdWx0KSB7DQogICAgICAgICAgICAgICAgV3JpdGUtSG9zdCAiVVNCIG1lZGlhIGNyZWF0aW9uIGZhaWxlZCEi
IC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQogICAgICAgICAgICAgICAgYnJlYWsNCiAgICAgICAgICAgIH0NCiAgICAgICAgICAgIFdy
aXRlLUhvc3QgIlN1Y2Nlc3NmdWxseSBjcmVhdGVkIG1lZGlhIG9uIGRyaXZlIFskVVNCRHJpdmVdIiAtRm9yZWdyb3VuZENvbG9y
IEdyZWVuDQogICAgICAgICAgICBicmVhaw0KICAgICAgICB9DQogICAgICAgICJMT0NBTCIgew0KDQogICAgICAgICAgICAkcmVz
dWx0ID0gVXBkYXRlLUxvY2FsTWVkaWENCiAgICAgICAgICAgIGlmICgtbm90ICRyZXN1bHQpIHsNCiAgICAgICAgICAgICAgICBX
cml0ZS1Ib3N0ICJMb2NhbCBtZWRpYSB1cGRhdGUgZmFpbGVkISIgLUZvcmVncm91bmRDb2xvciBSZWQNCiAgICAgICAgICAgICAg
ICBicmVhaw0KICAgICAgICAgICAgfQ0KICAgICAgICAgICAgV3JpdGUtSG9zdCAiTG9jYWwgbWVkaWEgdXBkYXRlZCBzdWNjZXNz
ZnVsbHkgYXQgbG9jYXRpb24gWyRnbG9iYWw6VGVtcF9NZWRpYV9Ub19VcGRhdGVfUGF0aF0iIC1Gb3JlZ3JvdW5kQ29sb3IgR3Jl
ZW4NCiAgICAgICAgICAgIGJyZWFrDQogICAgICAgIH0NCiAgICAgICAgZGVmYXVsdCB7DQogICAgICAgICAgICBXcml0ZS1Ib3N0
ICJJbnZhbGlkIFRhcmdldFR5cGU6ICRUYXJnZXRUeXBlIiAtRm9yZWdyb3VuZENvbG9yIFJlZA0KICAgICAgICAgICAgU2hvdy1V
c2FnZQ0KICAgICAgICAgICAgYnJlYWsNCiAgICAgICAgfQ0KICAgIH0NCn0NCmNhdGNoIHsNCiAgICBXcml0ZS1Ib3N0ICJFcnJv
cjogJCgkXy5FeGNlcHRpb24uTWVzc2FnZSkiIC1Gb3JlZ3JvdW5kQ29sb3IgUmVkDQp9DQoNCkV4ZWN1dGUtQ2xlYW51cA0KZXhp
dA0KDQojIFNJRyAjIEJlZ2luIHNpZ25hdHVyZSBibG9jaw0KIyBNSUluRndZSktvWklodmNOQVFjQ29JSW5DRENDSndRQ0FRRXhE
ekFOQmdsZ2hrZ0JaUU1FQWdFRkFEQjVCZ29yDQojIEJnRUVBWUkzQWdFRW9Hc3dhVEEwQmdvckJnRUVBWUkzQWdFZU1DWUNBd0VB
QUFRUUg4dzdZRmxMQ0U2M0pOTEcNCiMgS1g3elVRSUJBQUlCQUFJQkFBSUJBQUlCQURBeE1BMEdDV0NHU0FGbEF3UUNBUVVBQkND
eXZKSE1jZkNEUCs1Kw0KIyBiRWp3NTRZdXpSVVF6UG9razk0L0ZnRCtyNkFEaEtDQ0RJb3dnZ1hSTUlJRHVhQURBZ0VDQWhNekFB
QUJSRTVDDQojIFRJckxBbjRyQUFBQUFBRkVNQTBHQ1NxR1NJYjNEUUVCQ3dVQU1GTXhDekFKQmdOVkJBWVRBbFZUTVI0d0hBWUQN
CiMgVlFRS0V4Vk5hV055YjNOdlpuUWdRMjl5Y0c5eVlYUnBiMjR4SkRBaUJnTlZCQU1URzFkcGJtUnZkM01nVUhKdg0KIyBaSFZq
ZEdsdmJpQlFRMEVnTWpBeU16QWVGdzB5TmpBMk1UZ3hPRFF3TVRKYUZ3MHlOekEyTVRjeE9EUXdNVEphDQojIE1IQXhDekFKQmdO
VkJBWVRBbFZUTVJNd0VRWURWUVFJRXdwWFlYTm9hVzVuZEc5dU1SQXdEZ1lEVlFRSEV3ZFMNCiMgWldSdGIyNWtNUjR3SEFZRFZR
UUtFeFZOYVdOeWIzTnZablFnUTI5eWNHOXlZWFJwYjI0eEdqQVlCZ05WQkFNVA0KIyBFVTFwWTNKdmMyOW1kQ0JYYVc1a2IzZHpN
SUlCSWpBTkJna3Foa2lHOXcwQkFRRUZBQU9DQVE4QU1JSUJDZ0tDDQojIEFRRUFpOGRuNFRmOUluaHZGWVhVVnlrdGRHVHlkblhN
Yzd2SGw3QlBIaUtUcXkzU25lcGh5Rnh4dDA0RjQyRHENCiMgU2Y2K1JwcWhucHY4amltTGpGZEJ3Nmk3Z2pWU2doWDlWOW9jbXRp
cGxOTXc1MTdSaWtlSEFzdkZrLzJsSlkrTA0KIyB2TUx1US8zK25zS09HSmk3SFg1cjJ2SkRCcGozMGxoUW5vaXpZbndxTHQxZzNh
UnZ1cGRrUzlNZ2pqTUtLdHBkDQojIDZxcjVwbkFDV0c5cjBDQWdGUitzRW1OUXNxTENmM290blFiK1RwUk1vZFVuUWNIMzFkWm5h
YzVqMWJJTHlOQXcNCiMgZnE3SVI5WGo1U2g1cHBCeGhhZzk5c2ttUnlBQy9pU0Eydy9VL08vK2prcyt4Y1ZtSHNicVVCOGFoeUE5
bUo0UQ0KIyBuN3NUK2VCM1czL2VncUN6Y1ZjcUJUTnl2UUlEQVFBQm80SUJmekNDQVhzd0h3WURWUjBsQkJnd0ZnWUtLd1lCDQoj
IEJBR0NOd29EQmdZSUt3WUJCUVVIQXdNd0hRWURWUjBPQkJZRUZBN01kOGJWZUo1Y0hiRytoYkp2TmhwNG42RisNCiMgTUVVR0Ex
VWRFUVErTUR5a09qQTRNUjR3SEFZRFZRUUxFeFZOYVdOeWIzTnZablFnUTI5eWNHOXlZWFJwYjI0eA0KIyBGakFVQmdOVkJBVVRE
VEl5T1RnM09TczFNRGcyTlRFd0h3WURWUjBqQkJnd0ZvQVVodTBMcmo5YUNkSTlIaUVaDQojIFZYK2ZNVk1pK0FBd1dnWURWUjBm
QkZNd1VUQlBvRTJnUzRaSmFIUjBjRG92TDNkM2R5NXRhV055YjNOdlpuUXUNCiMgWTI5dEwzQnJhVzl3Y3k5amNtd3ZWMmx1Wkc5
M2N5VXlNRkJ5YjJSMVkzUnBiMjRsTWpCUVEwRWxNakF5TURJeg0KIyBMbU55YkRCbkJnZ3JCZ0VGQlFjQkFRUmJNRmt3VndZSUt3
WUJCUVVITUFLR1MyaDBkSEE2THk5M2QzY3ViV2xqDQojIGNtOXpiMlowTG1OdmJTOXdhMmx2Y0hNdlkyVnlkSE12VjJsdVpHOTNj
eVV5TUZCeWIyUjFZM1JwYjI0bE1qQlENCiMgUTBFbE1qQXlNREl6TG1OeWREQU1CZ05WSFJNQkFmOEVBakFBTUEwR0NTcUdTSWIz
RFFFQkN3VUFBNElDQVFBQQ0KIyBPQVpBU3ZqWE1hUHdNcHRRT2d2T2pIb1J1aExQajhOYVdjNkRlOHo4RTlLeTJLbEYvY09UYng5
QnNlcWU0MUh1DQojIGhBMDBUU013KzJFc01FckFyNnJ6SmVyeVZqUGhLQS85WmVIK29UUGJJY2c1NEVpM2ZlQ0RwVHo1Smp5c2Vy
OFgNCiMgRUp2TjJ2c2t3VmovYUREbkRPcTQ5ZkZGM3orQXpycmx0cElxc2poUXRSanVQdE1GNlIrQkZJTVQrTFZ0MVpwQg0KIyBa
bVF1eEhsNTJ0QVd0Z09vQkt1TEdOd25DaUlpY3Noc3ZwNGlVdW9qZ3hCVjlxalNPV3B6d0F4bStoU3lkcDFnDQojIE00QzFGOFA1
MUNoaVoyL3JERnliNXhCNVpzUFkzK2pzNUhaUkpIRDZES2ViYmF3QTUxaXZEbE81UDVvczhGWSsNCiMgNjJSbUV6ditEMzRqNFY2
alFMWTg1aEJTZWNmSXBOZVpiM2gvRHRTYWR6YTRKWENwOVZpMGdkdFBCRTl6VUpkeA0KIyBrNlhJTGxxVGNaWkZQcFVuMVRSOGtH
Mk04dUJ5cWtkZFBFTG5zUm0zMUFLVFdMb01zZ2E3SVcrbjE5TVRVTmRODQojIEFQRXhpWHJzTE5tK2ZWOHp2UVlNc0FmR0xGUm9G
Ylh3MjBtYm94VFg2cW9QTlpqcitYa3pEVEFkL0V1VnVnYjQNCiMgcWt0TlZHQmdlT0ZSYWFmWXVtenZraGlLMGZpbTRiMHZvN2RT
N2JwV2p1VVVCQ3MwRmJONHFmVEE2Tll6YUl0cQ0KIyBId1lwdkQvQ296S2hUMHdwNXpHSFVraEFTN2ZCV1VzdDl5bmV2anNyUlVt
VmRlekwvZ0JKOWhjbjEreGZHVUNIDQojIEswUWNHby9pQ29RQTdWV3g4K0tPSzlEWFlUZ01JOGdvdjMwR0RuaHJqRENDQnJFd2dn
U1pvQU1DQVFJQ0V6TUENCiMgQUFBWGhiMVdDVXY0eUNFQUFBQUFBQmN3RFFZSktvWklodmNOQVFFTUJRQXdnWWd4Q3pBSkJnTlZC
QVlUQWxWVA0KIyBNUk13RVFZRFZRUUlFd3BYWVhOb2FXNW5kRzl1TVJBd0RnWURWUVFIRXdkU1pXUnRiMjVrTVI0d0hBWURWUVFL
DQojIEV4Vk5hV055YjNOdlpuUWdRMjl5Y0c5eVlYUnBiMjR4TWpBd0JnTlZCQU1US1UxcFkzSnZjMjltZENCU2IyOTANCiMgSUVO
bGNuUnBabWxqWVhSbElFRjFkR2h2Y21sMGVTQXlNREV3TUI0WERUSXpNRFl4TXpFNE16UXhOVm9YRFRNMQ0KIyBNRFl4TXpFNE5E
UXhOVm93VXpFTE1Ba0dBMVVFQmhNQ1ZWTXhIakFjQmdOVkJBb1RGVTFwWTNKdmMyOW1kQ0JEDQojIGIzSndiM0poZEdsdmJqRWtN
Q0lHQTFVRUF4TWJWMmx1Wkc5M2N5QlFjbTlrZFdOMGFXOXVJRkJEUVNBeU1ESXoNCiMgTUlJQ0lqQU5CZ2txaGtpRzl3MEJBUUVG
QUFPQ0FnOEFNSUlDQ2dLQ0FnRUExUzdsQ2wxdWNVdmIya2pyM3ZKaQ0KIyBJUitNVGthYjRTMXBxVm1nTTRyQXFTZDQrNEs3ZG4y
R3JBekhDQzluMngzQVZ3YkNHb2J6dHhyc1FPUlRjS21EDQojIHZOZlhrbkpMMHJNK2tnSWQwV1VjRU9vcC9GYlJ4b09xYjYrQ0dB
YXVXNFNmZWVrZnZES2ZsZUh4NFpmK2pBK1MNCiMgNW9KcDgxMVZZSmZMc00yMGpxYXE0cUVDbUk5bmhxSzN0eFVYZUV6MGJRRWxO
YmFFbUlOMVJ6eW1QaVBORmhJUw0KIyBoZEtsWDNnS1Fzb1ZaaTZMb2Q2VlJtL1Q0Q2tRbVB2bjNibmNQQzJwZllPSW9NNnQrdHZk
UFhBeTZKMkJEaEY1DQojIHBZRlJvYnIwdnFoVlFXOEVsZXdTNUVQNEhjUzFwSUNOajFxc1ZSbCtGYjVtS2o2WjdWQ0pTU0VqNkpW
NEtFeHANCiMgYVJJR21tNXFhNkZKdnA5elYwenFrTjh6ZFcvUytNUy93S29PelZpd0xTcGxLOFpJSkk4TkY0UzllWCtBb2x6bA0K
IyBtQTNPejI0RkpSWDZPSm4zZ0NHd3NieGZQcGtBMUxZS1VraXRNTWFsUG1hN0NKWitOQVBjVVdLdWI3TWFQYWFFDQojIGtBZXFO
VDlSU1Y2cGZkYlNFZTdtMmxENGRlblpUOWxzZW5Bd1NIMXhnTUMzVWxFanVPaFB3RE1McTBvdnJYaDMNCiMgWCt3SlY1S2ZPMUVW
TlhnL2xFV0tnbkJraE8zN3ZhY2lTS3prYVpjR0o4YXdJUHlVUEptY1RxSy9tMlFDSXZUTw0KIyByQnhycGVienk2R3ZINlVYUENU
TzdIRzZyc2ZvYzczUmhWc3FPczQwRFVlcW9PeG53Mk9ZSlN6d3dVTllkSjM4DQojIFJlWHhrWkRzY0lxQzVCK2Y3dmFMOUxzQ0F3
RUFBYU9DQVVZd2dnRkNNQTRHQTFVZER3RUIvd1FFQXdJQmhqQVENCiMgQmdrckJnRUVBWUkzRlFFRUF3SUJBREFkQmdOVkhRNEVG
Z1FVaHUwTHJqOWFDZEk5SGlFWlZYK2ZNVk1pK0FBdw0KIyBHUVlKS3dZQkJBR0NOeFFDQkF3ZUNnQlRBSFVBWWdCREFFRXdEd1lE
VlIwVEFRSC9CQVV3QXdFQi96QWZCZ05WDQojIEhTTUVHREFXZ0JUVjlsYkxqK2lpWEdKbzBUMlVrRnZYenBvWXhEQldCZ05WSFI4
RVR6Qk5NRXVnU2FCSGhrVm8NCiMgZEhSd09pOHZZM0pzTG0xcFkzSnZjMjltZEM1amIyMHZjR3RwTDJOeWJDOXdjbTlrZFdOMGN5
OU5hV05TYjI5RA0KIyBaWEpCZFhSZk1qQXhNQzB3TmkweU15NWpjbXd3V2dZSUt3WUJCUVVIQVFFRVRqQk1NRW9HQ0NzR0FRVUZC
ekFDDQojIGhqNW9kSFJ3T2k4dmQzZDNMbTFwWTNKdmMyOW1kQzVqYjIwdmNHdHBMMk5sY25SekwwMXBZMUp2YjBObGNrRjENCiMg
ZEY4eU1ERXdMVEEyTFRJekxtTnlkREFOQmdrcWhraUc5dzBCQVF3RkFBT0NBZ0VBa1RCQ2FOK0UzVHlZYjhqLw0KIyBzMDV5KzV4
Vm1PVVE2bnh4dU9mak5kSGFjaldZc3JqekZIZDVCRjZjU0hlY2xUUzk2RUhYRmFzZjhtQ1NERGJlDQojIEtOZVp6d0pXNUc4SDRF
SlNiZnROZHJqR0EzTWxuTGVoemV0RXdka1kzU0NkMEpTUUtMZkRPQmd0YnZiQjlFVWkNCiMgZmFqQUdVdUFrM3luL0IvRGJFTG1v
M1A3ZVJ5THI3M29pZ1piOTdYNEhGSDU1KzZGWUIxeWFVRnEwUmZ3THpmTg0KIyBXQXdzRmlIcXBrNTJkNlJhbWJrYnl2a0FoaW9T
RGd0WjI3clRWSk8yQ3VuOFNuSHVCTWErdDJIWjNJQ0pjczAvDQojIFZJTkJSN1dOeDk2VzZjbEMwK2x6VWIyU3h4c1VWd1piTkJ1
aG4xbTJaY21EMFE1Z21RbThlc0FyZ2NIOWRLeWINCiMgak5RNHBpdGJaMldSeHdFOENZQlhTUUh4cHlBeWFZSkxBaDBnaXhmZ0RV
M3hqMHQ1dm9OWHlIc2MxSnhIU0pPUQ0KIyBzb3V3aGhva3IvTnlPZllIR3VvWTFIdW9Mc2xaRXJScnJyanpxWVhSd3lIUTNFSjB3
bysyTmVmUHZOK3puUzdQDQojIDlQSTZ2OTJTWWZxOE5jcWgzeGU0enE1NjVTM3Jld2RkZHFwYTVjN2d3MXhoVFBoc2RNTE45Mjhh
ZHJVTWN3MEcNCiMgdWJCOEhHcHNiRGlvdVJQTVZkZi9vWEJyU3A4VnUzditGWXpYUkhIYmkyQlJ4ZFg2U25wNitWR0pSTEk5ek9N
Yw0KIyBSZTlmWXcxRmxoTnZUVEIyMitIZGdaUlZ6c3FEbm9OVlJweUVsOWtObUpjRVhaTDlxbXNsV0dFTm9nblAyLzFLDQojIFl1
cGVaM3dZV0Z5UXFTUE55VzlyVUhrdjEzQXhnaG5qTUlJWjN3SUJBVEJxTUZNeEN6QUpCZ05WQkFZVEFsVlQNCiMgTVI0d0hBWURW
UVFLRXhWTmFXTnliM052Wm5RZ1EyOXljRzl5WVhScGIyNHhKREFpQmdOVkJBTVRHMWRwYm1Sdg0KIyBkM01nVUhKdlpIVmpkR2x2
YmlCUVEwRWdNakF5TXdJVE13QUFBVVJPUWt5S3l3SitLd0FBQUFBQlJEQU5CZ2xnDQojIGhrZ0JaUU1FQWdFRkFLQ0JzREFaQmdr
cWhraUc5dzBCQ1FNeERBWUtLd1lCQkFHQ053SUJCREFjQmdvckJnRUUNCiMgQVlJM0FnRUxNUTR3REFZS0t3WUJCQUdDTndJQkZU
QXZCZ2txaGtpRzl3MEJDUVF4SWdRZzhyVFU1c3o1R0YrdQ0KIyAydkdoSmF6ODlONHRpd1R4RjNjSEkzQkpTaGlmL0V3d1JBWUtL
d1lCQkFHQ053SUJEREUyTURTZ0ZJQVNBRTBBDQojIGFRQmpBSElBYndCekFHOEFaZ0Iwb1J5QUdtaDBkSEJ6T2k4dmQzZDNMbTFw
WTNKdmMyOW1kQzVqYjIwZ01BMEcNCiMgQ1NxR1NJYjNEUUVCQVFVQUJJSUJBRE0wcXV5WHB5dW9FZlJrS2RKQVlKa3p5cW56L2hw
clRRd1pPNlFhRHUzbA0KIyB0TDd0WlkzdG5CQTFTVVNSeGFQcitGSUhaWTlSL0NnWGp1V2lnWm1uNHA4OEJDNVVrbFcxNWJKMkNx
ZC9DOUNHDQojIGZCNGlhNmtwQ3BVakpjTHBtM1VKRzZBdUFpaWdLdG93TDBuS3VUMm5wTmo3RU1XSHBNL2xpd3hCRzhpM1lxVXkN
CiMgK0NOQ0JySDQwU3pLcU8wU2xVRjRhcmlJV1JnczNkR1NuTmJOU3poVDdvbnNWQ0NkM1pwOUl6bW5QYWVrRVpmSQ0KIyA3b29t
MENMd1FlamtqOW0xRlNIOXZ4SGZ3WGh2T2NiZ2JBQThROUZaMUlBUnFiR0xudDduRVU0aXV3RCtxYnhHDQojIDl3UFRFL3BwMVd1
MzFsamRsemlZRzVoMEN0b21uV2NZdW03bmFLVi81cTJoZ2hlWE1JSVhrd1lLS3dZQkJBR0MNCiMgTndNREFUR0NGNE13Z2hkL0Jn
a3Foa2lHOXcwQkJ3S2dnaGR3TUlJWGJBSUJBekVQTUEwR0NXQ0dTQUZsQXdRQw0KIyBBUVVBTUlJQlVnWUxLb1pJaHZjTkFRa1FB
UVNnZ2dGQkJJSUJQVENDQVRrQ0FRRUdDaXNHQVFRQmhGa0tBd0V3DQojIE1UQU5CZ2xnaGtnQlpRTUVBZ0VGQUFRZy9iZE4vUHFH
NFRRSFFWWTNpZWJCbWtISDVZWkNTWFU1amtqUFlEVlINCiMgMUpnQ0JtcXFTd3IzaFJnVE1qQXlOakE1TWpreE9ESXdNRGN1Tmpn
MldqQUVnQUlCOUtDQjBhU0J6akNCeXpFTA0KIyBNQWtHQTFVRUJoTUNWVk14RXpBUkJnTlZCQWdUQ2xkaGMyaHBibWQwYjI0eEVE
QU9CZ05WQkFjVEIxSmxaRzF2DQojIGJtUXhIakFjQmdOVkJBb1RGVTFwWTNKdmMyOW1kQ0JEYjNKd2IzSmhkR2x2YmpFbE1DTUdB
MVVFQ3hNY1RXbGoNCiMgY205emIyWjBJRUZ0WlhKcFkyRWdUM0JsY21GMGFXOXVjekVuTUNVR0ExVUVDeE1lYmxOb2FXVnNaQ0JV
VTFNZw0KIyBSVk5PT2pNM01ETXRNRFZGTUMxRU9UUTNNU1V3SXdZRFZRUURFeHhOYVdOeWIzTnZablFnVkdsdFpTMVRkR0Z0DQoj
IGNDQlRaWEoyYVdObG9JSVI3VENDQnlBd2dnVUlvQU1DQVFJQ0V6TUFBQUlmT25CcDVLSXdMcFVBQVFBQUFoOHcNCiMgRFFZSktv
WklodmNOQVFFTEJRQXdmREVMTUFrR0ExVUVCaE1DVlZNeEV6QVJCZ05WQkFnVENsZGhjMmhwYm1kMA0KIyBiMjR4RURBT0JnTlZC
QWNUQjFKbFpHMXZibVF4SGpBY0JnTlZCQW9URlUxcFkzSnZjMjltZENCRGIzSndiM0poDQojIGRHbHZiakVtTUNRR0ExVUVBeE1k
VFdsamNtOXpiMlowSUZScGJXVXRVM1JoYlhBZ1VFTkJJREl3TVRBd0hoY04NCiMgTWpZd01qRTVNVGt6T1RVeFdoY05NamN3TlRF
M01Ua3pPVFV4V2pDQnl6RUxNQWtHQTFVRUJoTUNWVk14RXpBUg0KIyBCZ05WQkFnVENsZGhjMmhwYm1kMGIyNHhFREFPQmdOVkJB
Y1RCMUpsWkcxdmJtUXhIakFjQmdOVkJBb1RGVTFwDQojIFkzSnZjMjltZENCRGIzSndiM0poZEdsdmJqRWxNQ01HQTFVRUN4TWNU
V2xqY205emIyWjBJRUZ0WlhKcFkyRWcNCiMgVDNCbGNtRjBhVzl1Y3pFbk1DVUdBMVVFQ3hNZWJsTm9hV1ZzWkNCVVUxTWdSVk5P
T2pNM01ETXRNRFZGTUMxRQ0KIyBPVFEzTVNVd0l3WURWUVFERXh4TmFXTnliM052Wm5RZ1ZHbHRaUzFUZEdGdGNDQlRaWEoyYVdO
bE1JSUNJakFODQojIEJna3Foa2lHOXcwQkFRRUZBQU9DQWc4QU1JSUNDZ0tDQWdFQXl6dkZ4VG5IeHFnS29JczlQZ0prSmhaZDNX
ZEcNCiMga3h1RkJTWktxalhUQjh0dkEyb1hnZ2JPampibjdwTW51Y2VOZ2xwTTRFU012WkJObFZzQko3V2ZHWklNcThwQQ0KIyB0
R3lLckNBKy91aGNZTHJIazEzOVZjTDV0US9OZE9GWm5yYUFTWlNlTGhtN3NpV1ZMMXc4ZWVaMVllZE1vQzA4DQojIDJkdUZwRUxK
ejZiMFdiOXBEM04vWDkyNFM4aDFiWng3R3Yxdi9PbGEzN1hmZ0h4YjNnUHFqZnhHUGx4bytYUHcNCiMgenpGd21CQW05R3EyRy9k
blF5VnJjTTZjZ2E2ZUlIeDVZR05WQktYT0plQUJoQzYzOWllTUs4VTgwMXZralBGNA0KIyBWZFhUamo2Mkl3OVBOQ0cyYWkvQWZp
QmRFUW5aOXV2V0Y2eGl1a0NCNHFjNXltWEFrdkl6ZDlHQUI1MHlWVGVXDQojIGM3T3JmOW1MS2dSZzZycncybmUvZCtCUlU4TTcx
SER0MWFDTW5mZDExc0x6L1AwZ2hWU1lkdFZ2S0JrRTZiUmgNCiMgOHBjdmhaZUlYcDFURldSZGIrcUxEcllxMS9CaFU0aElaMy9K
MFhUb084bVdBQ2RNY3ZRclEzMjEyazUvM0g5eQ0KIyA2dHpmeGdtQ2hZd3Z1WmxBaFBnQ1lac1RMakhiMGxCcGlvZ0JYWWp3STFF
NnJGbGdRV1NadEhnc0lIaGlSWnBrDQojIEFQbGUvL2ZBU25CUG9GQyt6dlhsa1EwTUNuZ0hMNk9xOFRiOW1PSXlxeHdPbWY4SXQy
djN5bElTd2pXUkV2S2gNCiMgbmE2UXdKdTZvZnVoWTJNY3JRRzVJaWpPcmt6Y3YxQ3o1Y0xaV0dhQUNRdzBEKzNtQXNzTUZXelUy
eDEwUVVrdg0KIyBqWEhBdExFZ2VGdTFPdThDQXdFQUFhT0NBVWt3Z2dGRk1CMEdBMVVkRGdRV0JCVFpPOXJCZzVSOUsrUThMM3hr
DQojIGVWOENTUEFlMnpBZkJnTlZIU01FR0RBV2dCU2ZweFZkQUY1aVhZUDA1ZEpscHh0VE5SbnBjakJmQmdOVkhSOEUNCiMgV0RC
V01GU2dVcUJRaGs1b2RIUndPaTh2ZDNkM0xtMXBZM0p2YzI5bWRDNWpiMjB2Y0d0cGIzQnpMMk55YkM5Tg0KIyBhV055YjNOdlpu
UWxNakJVYVcxbExWTjBZVzF3SlRJd1VFTkJKVEl3TWpBeE1DZ3hLUzVqY213d2JBWUlLd1lCDQojIEJRVUhBUUVFWURCZU1Gd0dD
Q3NHQVFVRkJ6QUNobEJvZEhSd09pOHZkM2QzTG0xcFkzSnZjMjltZEM1amIyMHYNCiMgY0d0cGIzQnpMMk5sY25SekwwMXBZM0p2
YzI5bWRDVXlNRlJwYldVdFUzUmhiWEFsTWpCUVEwRWxNakF5TURFdw0KIyBLREVwTG1OeWREQU1CZ05WSFJNQkFmOEVBakFBTUJZ
R0ExVWRKUUVCL3dRTU1Bb0dDQ3NHQVFVRkJ3TUlNQTRHDQojIEExVWREd0VCL3dRRUF3SUhnREFOQmdrcWhraUc5dzBCQVFzRkFB
T0NBZ0VBWlc3dHlLTXA1ejg5Q3RZajIzaloNCiMgN0hvOW05ZVplYkhaZGhRQlFRUmsvWlVYWE5vRFZmQ3dDTHJEMkJ4NFZMMFEz
TE1lSld6RFlWU2p4cnVFd3kycQ0KIyBqYmZ3aVBraGJScnFuVVM2VlQ5VnhQWEFpOGlxeWo2WENSU1FxajZWZm5uNkFMV0FaaUZF
SE1jY0UrMWlFTzRHDQojIG9QUHE1Q3I2ekpBcUVhaWt0SmlyL0NkYkNuNHZPZmh0cm9XZjlVYlhrbFhXR1RtVG8va20rTU02SjB3
azQreEwNCiMgWUREZndWOStWdVhVODNlOENYUm5xV0pGWXZPOVhVcXd0azY5V1Jjd0VlMHVPSGF3bG1hU2VxWVNXbTFUVHJEYw0K
IyBSU1NvRXNwTG9EaGxzME45ZkVhOXpFejROck53WjdQcVZEMVlESW8zZUcxRGg5Z1pSTEN6RE1EbktKVTAyYW9ODQojIFIySzNX
Tlk4YVZBQ1BZcVl3VUVTRFMvenU5T1dmdjM5aTR6WmlVS0tBbFNWVjl1R25hV2VkZlVySDJzeHFLbHgNCiMgcmZkVzVxaXFOSHlO
UFNKZUxGQjRlSW9lcTZZa0F3WmNpKzc1cndubzhGY1dIcjJPS2xjRTJmNk40TDVma2RKUg0KIyBjV0V2WDNpRE9EWGh0UGxyQTJl
NHkzSXVUQlhyamNLTEVHTjg5dWw0TmFJOUZQYnZwM0VmYmsxUHNRWmlmQWJaDQojIFFuWVVOZDBUVEYrVC9wSzBXRHdkMXdxZlNa
dWwyanRmZmVhdDlnQ0dadFpzd1JpT3NoNWI0bDJoQXVVOHhvanQNCiMgUzE3ajdWMlZObC9kNkVDV3pLSHQ3L1B1UWp5cTBHcFJs
c21Mb2RtdDFkYWNHNC9sdEJSSmhCVDZidkV5UHFtRA0KIyB0U0NFRmxFa2J4WTE3WWVUbTlOb1RESXdnZ2R4TUlJRldhQURBZ0VD
QWhNekFBQUFGY1huYTU0Q20wbVpBQUFBDQojIEFBQVZNQTBHQ1NxR1NJYjNEUUVCQ3dVQU1JR0lNUXN3Q1FZRFZRUUdFd0pWVXpF
VE1CRUdBMVVFQ0JNS1YyRnoNCiMgYUdsdVozUnZiakVRTUE0R0ExVUVCeE1IVW1Wa2JXOXVaREVlTUJ3R0ExVUVDaE1WVFdsamNt
OXpiMlowSUVOdg0KIyBjbkJ2Y21GMGFXOXVNVEl3TUFZRFZRUURFeWxOYVdOeWIzTnZablFnVW05dmRDQkRaWEowYVdacFkyRjBa
U0JCDQojIGRYUm9iM0pwZEhrZ01qQXhNREFlRncweU1UQTVNekF4T0RJeU1qVmFGdzB6TURBNU16QXhPRE15TWpWYU1Id3gNCiMg
Q3pBSkJnTlZCQVlUQWxWVE1STXdFUVlEVlFRSUV3cFhZWE5vYVc1bmRHOXVNUkF3RGdZRFZRUUhFd2RTWldSdA0KIyBiMjVrTVI0
d0hBWURWUVFLRXhWTmFXTnliM052Wm5RZ1EyOXljRzl5WVhScGIyNHhKakFrQmdOVkJBTVRIVTFwDQojIFkzSnZjMjltZENCVWFX
MWxMVk4wWVcxd0lGQkRRU0F5TURFd01JSUNJakFOQmdrcWhraUc5dzBCQVFFRkFBT0MNCiMgQWc4QU1JSUNDZ0tDQWdFQTVPR21U
T2UwY2lFTGVhTEwxeVI1dlE3Vmd0UDk3cHdIQjlLcGJFNTF5TW8xVi9ZQg0KIyBmMnhLNE9LOXVUNFhZRFAvWEUvSFp2ZVZVM0Zh
NG41S1d2NjRObWVGUmlNTXRZMFR6M2N5d0JBWTZHQjlhbEtEDQojIFJMZW1qa1pyQnhUenhYYjFobERjd1VUSWNWeFJNVGVnQ2po
dWplM1hEOWdtVTN3NVlRSjZ4S3I5Y21tdkhhdXMNCiMgOWphK05TWmsycGc3dWhwN002MkFXMzZNRUJ5ZFV2NjI2R0lsM0dvUHox
MzAvbzVUejlic2hWWk43OTI4amFUag0KIyBrWSt5T1N4Um5PbHdhUTNLTmkxd2pqSElOU2k5NDdTSEpNUGd5WTkrdFZTUDNQb0ZW
Wmh0YUR1YVJyM3RwSzU2DQojIEtUZXN5K3VEUmVkR2Jzb3kxY0NHTUZ4UExPSmlzczI1NG8ySTVKYXNBVXE3dm5HcEYxdG5ZTjc0
a3BFZUhUMzkNCiMgSU05emZVR2FSblhOeEY4MDNSS0oxdjJsSUgxKy9ObWVSZCsyY2kvYmZWK0F1dHVxZmpic05rejJLMjZvRWxI
bw0KIyB2d1VEbzlGenBrMDNkSlFjTklJUDhCRHl0MGNZN2Fmb21Ydy9UTnV2WHNMejFkaHpQVU5Pd1RNNVRJNEN2RUpvDQojIExo
RHFoRkZHNHRHOWFoaGFZUUZ6eW1laVh0Y29kZ0xpTXhoeTE2Y2c4TUw2RWdyWFkyOE15VFpraTF1Z3BvTWgNCiMgWFY4d2RKR1Vs
Tmk1VVBrTGlXSHpOZ1kxR0lSSDI5d2IwZjJ5MUJ6RmEvWmNVbEZkRXRzbHVxOVFCWHBzeFJFZA0KIyBjdStOK1ZMRWhSZVR3RHdW
MnhvM3h3Z1ZHRDk0cTBXMjlSNkhYdHFQbmhaeWFjYXVlN2UzUG1yaUxxMENBd0VBDQojIEFhT0NBZDB3Z2dIWk1CSUdDU3NHQVFR
QmdqY1ZBUVFGQWdNQkFBRXdJd1lKS3dZQkJBR0NOeFVDQkJZRUZDcW4NCiMgVXY1a3hKcStncEU4UmpVcHp4RC9Md1R1TUIwR0Ex
VWREZ1FXQkJTZnB4VmRBRjVpWFlQMDVkSmxweHRUTlJucA0KIyBjakJjQmdOVkhTQUVWVEJUTUZFR0RDc0dBUVFCZ2pkTWczMEJB
VEJCTUQ4R0NDc0dBUVVGQndJQkZqTm9kSFJ3DQojIE9pOHZkM2QzTG0xcFkzSnZjMjltZEM1amIyMHZjR3RwYjNCekwwUnZZM012
VW1Wd2IzTnBkRzl5ZVM1b2RHMHcNCiMgRXdZRFZSMGxCQXd3Q2dZSUt3WUJCUVVIQXdnd0dRWUpLd1lCQkFHQ054UUNCQXdlQ2dC
VEFIVUFZZ0JEQUVFdw0KIyBDd1lEVlIwUEJBUURBZ0dHTUE4R0ExVWRFd0VCL3dRRk1BTUJBZjh3SHdZRFZSMGpCQmd3Rm9BVTFm
Wld5NC9vDQojIG9seGlhTkU5bEpCYjE4NmFHTVF3VmdZRFZSMGZCRTh3VFRCTG9FbWdSNFpGYUhSMGNEb3ZMMk55YkM1dGFXTnkN
CiMgYjNOdlpuUXVZMjl0TDNCcmFTOWpjbXd2Y0hKdlpIVmpkSE12VFdsalVtOXZRMlZ5UVhWMFh6SXdNVEF0TURZdA0KIyBNak11
WTNKc01Gb0dDQ3NHQVFVRkJ3RUJCRTR3VERCS0JnZ3JCZ0VGQlFjd0FvWSthSFIwY0RvdkwzZDNkeTV0DQojIGFXTnliM052Wm5R
dVkyOXRMM0JyYVM5alpYSjBjeTlOYVdOU2IyOURaWEpCZFhSZk1qQXhNQzB3TmkweU15NWoNCiMgY25Rd0RRWUpLb1pJaHZjTkFR
RUxCUUFEZ2dJQkFKMVZmZndxcmVFc0gyY0JNU1JiNFo1eVMveXBiK3BjRkxZKw0KIyBUa2RrZUxFR2s1YzlNVE8xT2RmQ2NUWS8y
bVJzZk5CMU9XMjdEekhrd28vN2JOR2hsQmdpN3VsbVp6cFRUZDJZDQojIHVyWWVlTmcyTHB5cGdsWUFBN0FGdm9ub2FlQzZDZTU3
MzJwdnZpbkxidGcvU0hVQjJSamViWUlNOVcwalZPUjQNCiMgVTNVa1Y3bmRuL09PUGNiemFOOWw5cVJXcXZlVnRpaFZKOUFrdlVD
Z3Z4bTJFaElSWFQwbjRFQ1dPS3ozK1NtSg0KIyB3N3dYc0ZTRlFyUDhESjZMR1lubjhBdHFnY0tCR1VJWlVuV0tOc0lkdzJGekxp
eHJlMjQvTEFsNEZPbVJzcWxiDQojIDMwbWpkQXk4N0pHQTBqM21TajVtTzArN2h2b3lHdG1XOUkvMmtRSDJ6c1owL2ZaTWNtOFFx
M1V3eFRTd2V0aFENCiMgL2dwWTNVQTh4MVJ0bldOMFNDeXhUa2N0d1JRRWNiOWsrU1MrYzIzS2pnbTlzd0ZYU1ZSazJYUFhmeDVi
UkFHTw0KIyBXaG1SYXcyZnBDamNaeGtvSkxvNFM1cHUreUZVYTJwRkVVZXA4YmV1eU9pSlhrK2QwdEJNZHJWWFZBbXhhUUZFDQoj
IGZueWhZV3h6L2dxNzdFRm1QV245eThGQlNYNStrNzdMK0R2a3R4Vy90TTQrcFRGUmhMeS9Bc0dDb25zWEhSV0oNCiMgalhEKzU3
WFFLQnFKQzQ4MjJycE0rWnYvQ3VrMCtDUTFaeXZnRGJqbWpKblc0U0xxOENkQ1BTV1U1blIwVzJyUg0KIyBuajd0ZnFBeE0zMjh5
K2w3dnpod1JOR1E4Y2lyT29vNkNHSi8yWEJqVTAyTjdvSnRwUVVRd1hFR2FoQzBIVlV6DQojIFdMT2hjR2J5b1lJRFVEQ0NBamdD
QVFFd2dmbWhnZEdrZ2M0d2djc3hDekFKQmdOVkJBWVRBbFZUTVJNd0VRWUQNCiMgVlFRSUV3cFhZWE5vYVc1bmRHOXVNUkF3RGdZ
RFZRUUhFd2RTWldSdGIyNWtNUjR3SEFZRFZRUUtFeFZOYVdOeQ0KIyBiM052Wm5RZ1EyOXljRzl5WVhScGIyNHhKVEFqQmdOVkJB
c1RIRTFwWTNKdmMyOW1kQ0JCYldWeWFXTmhJRTl3DQojIFpYSmhkR2x2Ym5NeEp6QWxCZ05WQkFzVEhtNVRhR2xsYkdRZ1ZGTlRJ
RVZUVGpvek56QXpMVEExUlRBdFJEazANCiMgTnpFbE1DTUdBMVVFQXhNY1RXbGpjbTl6YjJaMElGUnBiV1V0VTNSaGJYQWdVMlZ5
ZG1salphSWpDZ0VCTUFjRw0KIyBCU3NPQXdJYUF4VUFTeURJTlQrN0RiZ2w2Wm14OWlGMDlyVjNoQkNnZ1lNd2dZQ2tmakI4TVFz
d0NRWURWUVFHDQojIEV3SlZVekVUTUJFR0ExVUVDQk1LVjJGemFHbHVaM1J2YmpFUU1BNEdBMVVFQnhNSFVtVmtiVzl1WkRFZU1C
d0cNCiMgQTFVRUNoTVZUV2xqY205emIyWjBJRU52Y25CdmNtRjBhVzl1TVNZd0pBWURWUVFERXgxTmFXTnliM052Wm5RZw0KIyBW
R2x0WlMxVGRHRnRjQ0JRUTBFZ01qQXhNREFOQmdrcWhraUc5dzBCQVFzRkFBSUZBTzVsNndVd0loZ1BNakF5DQojIE5qQTVNamt3
TnpRMU1EbGFHQTh5TURJMk1Ea3pNREEzTkRVd09Wb3dkekE5QmdvckJnRUVBWVJaQ2dRQk1TOHcNCiMgTFRBS0FnVUE3bVhyQlFJ
QkFEQUtBZ0VBQWdJUmVRSUIvekFIQWdFQUFnSVRGekFLQWdVQTdtYzhoUUlCQURBMg0KIyBCZ29yQmdFRUFZUlpDZ1FDTVNnd0pq
QU1CZ29yQmdFRUFZUlpDZ01Db0Fvd0NBSUJBQUlEQjZFZ29Rb3dDQUlCDQojIEFBSURBWWFnTUEwR0NTcUdTSWIzRFFFQkN3VUFB
NElCQVFCeU5rQUdURDgvRTFzTm51R3FWeWlMVUVpbjMyQ0INCiMgYlNkdEY1eEY0MnR3SVBtZTZQajIxaExsVTl1SnNtOWluQXlQ
R2lVREM0Rm1yanp0OUxwWU15YlBvbDJmSmNKWg0KIyBpYURXRTREd2g4cTNtcDI1V0RlYVg3U1ZZSWk3RDZUZ29mTUdEK2p5M0dq
VW1BZ21OaDdGUjV3eW5SRXk1aS8vDQojIHNmTVVkbnhaeHJSZzZrMjZiV2NjWUsweUorNFRXZzgxR2dRclpHUkRKRHJ4N1cxeUJo
eVE3L0lEYWQzSkhhN08NCiMgMnhnN1FVZHByNGZweE80ek81eWxIdU12aEpsaUtMSXZEc0xiM1h4WVlibzE3VTRKcjRORkdxbXhS
cklHOFljOA0KIyBvMG9YVVFnWFkza21oMGRtODVKLzhWampjNDlDZmNVL0pnQ3FJeEx0QzMyR0dTcDVVL2QvOGtSOU1ZSUVEVEND
DQojIEJBa0NBUUV3Z1pNd2ZERUxNQWtHQTFVRUJoTUNWVk14RXpBUkJnTlZCQWdUQ2xkaGMyaHBibWQwYjI0eEVEQU8NCiMgQmdO
VkJBY1RCMUpsWkcxdmJtUXhIakFjQmdOVkJBb1RGVTFwWTNKdmMyOW1kQ0JEYjNKd2IzSmhkR2x2YmpFbQ0KIyBNQ1FHQTFVRUF4
TWRUV2xqY205emIyWjBJRlJwYldVdFUzUmhiWEFnVUVOQklESXdNVEFDRXpNQUFBSWZPbkJwDQojIDVLSXdMcFVBQVFBQUFoOHdE
UVlKWUlaSUFXVURCQUlCQlFDZ2dnRktNQm9HQ1NxR1NJYjNEUUVKQXpFTkJnc3ENCiMgaGtpRzl3MEJDUkFCQkRBdkJna3Foa2lH
OXcwQkNRUXhJZ1FnREtYM09QNFlYeVNwMkV5Nk9wT09raFZkUFBFRA0KIyAyVFRVZllVNGxTSzJSalV3Z2ZvR0N5cUdTSWIzRFFF
SkVBSXZNWUhxTUlIbk1JSGtNSUc5QkNDd0pBcmZWcEFyDQojIERMVkVaQmJ1azJORDkxRjNVWndvbUxqMllYdDhwQzM4RkRDQm1E
Q0JnS1IrTUh3eEN6QUpCZ05WQkFZVEFsVlQNCiMgTVJNd0VRWURWUVFJRXdwWFlYTm9hVzVuZEc5dU1SQXdEZ1lEVlFRSEV3ZFNa
V1J0YjI1a01SNHdIQVlEVlFRSw0KIyBFeFZOYVdOeWIzTnZablFnUTI5eWNHOXlZWFJwYjI0eEpqQWtCZ05WQkFNVEhVMXBZM0p2
YzI5bWRDQlVhVzFsDQojIExWTjBZVzF3SUZCRFFTQXlNREV3QWhNekFBQUNIenB3YWVTaU1DNlZBQUVBQUFJZk1DSUVJRWhwRWpn
MHhqRFoNCiMgZm5pM3cya3o4TUFVanNCZG5BUHhSeTB6MHdpWHo5cUVNQTBHQ1NxR1NJYjNEUUVCQ3dVQUJJSUNBSXJNd0cydQ0K
IyBmejhBZnlUOEZDTStJeWtuMjdIQnJRNzNvMHpLOHVueXpZbmFKMElUallBV3NGcFJSWWxyeUJaOFJFUlNFOTVEDQojIERBcXgv
M0RsRlZCNld2OTNybEMvaVlzNEIxY09YRUxKV1o3L3lJanFicUE0djFRa1NOQm1xQ3ZLejZMUkpzZ3MNCiMgNTVQRmZsMXhHb2g2
d0hIMW40aGx1WWIwQmsveFB0VFExK2h2dXIxbnpOWllJWDZhQUVZTW1kdGtWOVliWlVUMA0KIyBMVS8rQnpOb01QdS9LaW45elpX
bC9IN1NGbjYzVDFDaTVPWDR5RG9ZVHpya05iWTIzQjNZUXhCVHduNExwR2FyDQojIFJBUmt5RjVlVzlrQTYyMW13clNaY0VMb3E4
aDNHazE4MCtMTExFd1VIMWE0UTJpejZvNVZITjdRK3lIbk53b2wNCiMgdjBwT3NucXh5bWY0MTM0WkNQR3VDTk1sV2dhMkhRZC95
UmhidnhGS1Rha1NDVTgzN2hsdnY4WG53WEhtZ0pETQ0KIyBqYWxja0Nza1FibzdkM01FU0orLzZUZFpxUFpiVlZIREd4b2xLUGVW
YkVMcE9YVjdLM1B6YXVLSVBENnFXU3pQDQojIExEb3lMcmJXeXdjR0lkb1pmV0kxKzF2QzJMUEZSa2hPR1o4Y3pUTG90bkZvOWRh
VEVpOHhnNFEzVDhxbFI5S1YNCiMgOXVpbXhEem9nNWIzajlyTEtoNk1IWjdxS2trcnc3VFlYSFRKSkh1Y0VMSnBoOGs0TjlNRE1G
N3FUUHVNcmx4bA0KIyBpUm1Dd2RTRjVRZ2RKdm9MTUV0cnVmaW1xVDdvUXRmMjMyMnZicnBKKzRqYldnSmR3Z1J0SWdTTkEvU3hm
b2tBDQojIGZzc3h3Q1NMZXM2NTRQWEJlNGJDUWlKQ21zZHh2WG1zdWhRcQ0KIyBTSUcgIyBFbmQgc2lnbmF0dXJlIGJsb2NrDQo=
'@

function Save-EmbeddedMake2023Script {
    <# .SYNOPSIS  Writes the embedded Make2023BootableMedia.ps1 into the work folder and returns its path. #>
    $dir = Join-Path $Paths.Temp 'embedded'
    New-Item -ItemType Directory -Path $dir -Force | Out-Null
    $path = Join-Path $dir 'Make2023BootableMedia.ps1'
    $bytes = [Convert]::FromBase64String($EmbeddedMake2023Base64)
    [IO.File]::WriteAllBytes($path, $bytes)
    $hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash
    if ($hash -ne $EmbeddedMake2023Sha256) { throw "The embedded Make2023BootableMedia.ps1 is damaged (SHA-256 $hash)." }
    $path
}

#endregion

#region ==== Entry point ==================================================================
# No parameters          -> GUI
# -SourceIso / -InstallAdk -> command-line engine (also used by the GUI for every job)
# Dot-sourcing (". .\JAMSlip-gui.ps1") only loads the functions, for testing.
if ($MyInvocation.InvocationName -ne '.') {
    if ($SourceIso -or $InstallAdk) {
        Invoke-Main
        exit 0
    }
    if ($PSBoundParameters.Count -gt 0) { throw 'Command-line use needs -SourceIso (or -InstallAdk). Run without parameters to open the GUI.' }
    Show-JAMSlipGui
}
#endregion
