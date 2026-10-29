#Requires -Version 5.1
<#
.SYNOPSIS
    Helpers shared by Update-WindowsMedia.ps1 (the engine) and WindowsMediaRefresh-GUI.ps1.

.DESCRIPTION
    - Initialize-WorkDirectory  creates/locks down the work folder so only administrators can change it.
    - Find-ReparsePoint         finds junctions/symlinks without following them.
    - Join-ProcessArgument      builds a safely quoted command line for child processes.
    - Find-Oscdimg              locates oscdimg.exe from the Windows ADK.

    Why the work folder is locked down: the engine runs elevated and executes or installs files
    from that folder (update packages, Microsoft's Make2023BootableMedia.ps1, the Defender kit
    script, the GUI's plan files). A folder created under C:\ inherits "Authenticated Users:
    Modify", which would let any non-admin program swap those files between download and use.
#>

Set-StrictMode -Version 2.0

# Well-known SIDs (language independent - account names differ on non-English Windows).
$script:SidAdministrators = 'S-1-5-32-544'
$script:SidSystem         = 'S-1-5-18'
$script:SidUsers          = 'S-1-5-32-545'

# File that marks a folder as ours, so the ACL reset is never applied to an unrelated folder.
$script:MarkerName  = '.windowsmediarefresh'
# Sub-items a pre-marker work folder (created by earlier versions) may contain.
$script:KnownItems  = @('gui', 'logs', 'media', 'mount', 'packages', 'temp', 'pca2023', 'pca2023-output.iso', $script:MarkerName)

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
        if (-not (Test-Path -LiteralPath $marker)) {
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
        Set-Content -LiteralPath $marker -Value 'Work folder of Windows Media Refresh. Only administrators can change its contents.' -Encoding ASCII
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

Export-ModuleMember -Function Find-Oscdimg, ConvertTo-ProcessArgument, Join-ProcessArgument, Find-ReparsePoint, Initialize-WorkDirectory
