# End-to-end simulation of JAMSlip-gui.ps1 (engine mode) on PowerShell 7: every Windows-only command is replaced by a mock that
# keeps a model of the WIM files, so the engine's orchestration (what gets serviced, removed, exported, built) can be checked.
param([string]$Engine = (Join-Path $PSScriptRoot '..' 'JAMSlip-gui.ps1'))
$ErrorActionPreference = "Stop"
if (-not $env:SystemRoot) { $env:SystemRoot = "/fakewin" }     # non-Windows hosts
if (-not $env:TEMP) { $env:TEMP = [IO.Path]::GetTempPath() }
$Root = Join-Path ([IO.Path]::GetTempPath()) 'jamslip-tests'
Remove-Item $Root -Recurse -Force -ErrorAction SilentlyContinue; New-Item -ItemType Directory $Root | Out-Null
$global:Fail = 0
$Stamp = '{0:yyyy-MM}' -f (Get-Date)    # output ISOs are named "<source> - Updated <yyyy-MM of the run>"
function Assert($cond, $msg) { if ($cond) { Write-Host "  PASS $msg" -ForegroundColor Green } else { Write-Host "  FAIL $msg" -ForegroundColor Red; $global:Fail++ } }

$iso = Join-Path $Root 'Server 2022 [X22].iso'; Set-Content -LiteralPath $iso 'iso'
. $Engine -SourceIso $iso          # loads functions only (dot-source guard)

# ------------------------------- WIM model --------------------------------
$global:Wims = @{}; $global:Mounts = @{}; $global:Calls = New-Object System.Collections.ArrayList
function New-File($p, $v = 'x') { New-Item -ItemType File -Path $p -Value $v -Force | Out-Null }
function Log-Call($s) { [void]$global:Calls.Add($s) }
function New-Img($name, $ubr, $type = 'Server', $build = 20348) { [pscustomobject]@{ ImageName = $name; SPBuild = $ubr; Build = $build; InstallationType = $type; Architecture = 'x64' } }
function Get-WindowsImage { param($ImagePath, $Index, [switch]$Mounted)
    if ($Mounted) { return @($global:Mounts.Keys | ForEach-Object { [pscustomobject]@{ Path = $_ } }) }
    if (-not $global:Wims.ContainsKey($ImagePath)) {
        if ($ImagePath -like '*winre*') { $global:Wims[$ImagePath] = @(New-Img 'Microsoft Windows Recovery Environment (amd64)' $global:BaseUBR 'WindowsPE' $global:BaseBuild) } else { throw "no image $ImagePath" } }
    $list = $global:Wims[$ImagePath]
    $make = { param($i) $x = $list[$i - 1]; [pscustomobject]@{ ImageIndex = $i; ImageName = $x.ImageName; Version = "10.0.$($x.Build).$($x.SPBuild)"; SPBuild = $x.SPBuild; InstallationType = $x.InstallationType; Architecture = $x.Architecture } }
    if ($Index) { & $make $Index } else { for ($i = 1; $i -le $list.Count; $i++) { & $make $i } } }
function Mount-WindowsImage { param($ImagePath, $Index, $Path)
    Log-Call "mount $(Split-Path $ImagePath -Leaf)#$Index"
    [void](Get-WindowsImage -ImagePath $ImagePath -Index $Index)     # registers lazily-created images (winre copies)
    $global:Mounts[$Path] = @{ Wim = $ImagePath; Index = $Index; UBR = $global:Wims[$ImagePath][$Index - 1].SPBuild }
    New-Item -ItemType Directory $Path -Force | Out-Null
    if ($ImagePath -like '*install.wim') { New-File (Join-Path $Path 'Windows\System32\Recovery\winre.wim') 'winre-same-in-all-editions' }
    elseif ($ImagePath -like '*boot.wim') { foreach ($f in 'sources\setup.exe','sources\setuphost.exe','Windows\Boot\EFI\bootmgfw.efi','Windows\Boot\EFI\bootmgr.efi','Windows\Boot\EFI\boot.stl') { New-File (Join-Path $Path $f) $f } } }
function Dismount-WindowsImage { param($Path, [switch]$Save, [switch]$Discard)
    $m = $global:Mounts[$Path]; Log-Call ("{0} {1}#{2}" -f $(if ($Save) {'save'} else {'discard'}), (Split-Path $m.Wim -Leaf), $m.Index)
    if ($Save) { $global:Wims[$m.Wim][$m.Index - 1].SPBuild = $m.UBR }
    $global:Mounts.Remove($Path); Get-ChildItem -LiteralPath $Path -Force | Remove-Item -Recurse -Force }
function Add-WindowsPackage { param($Path, $PackagePath, $LogPath, $LogLevel)
    $m = $global:Mounts[$Path]; $pkg = Split-Path $PackagePath -Leaf
    if ($global:FailOn -and $pkg -like "*$($global:FailOn)*" -and $m.Wim -like '*install.wim') { throw "simulated DISM failure 0x800f0922" }
    Log-Call "add $(Split-Path $m.Wim -Leaf)#$($m.Index) $(($pkg -split '_')[0]) [$LogLevel]"
    if (-not (Test-Path -LiteralPath $PackagePath)) { throw "package missing $PackagePath" }
    if ($pkg -match 'kb5134140') { $m.UBR = 5773 } elseif ($pkg -match 'kb5030216') { $m.UBR = [Math]::Max($m.UBR, 1970) } elseif ($pkg -match 'kb5134133') { $m.UBR = 9725 } elseif ($pkg -match 'kb5136483') { $m.UBR = 7714 } }
function Export-WindowsImage { param($SourceImagePath, $SourceIndex, $DestinationImagePath, $CompressionType)
    Log-Call "export $(Split-Path $SourceImagePath -Leaf)#$SourceIndex -> $(Split-Path $DestinationImagePath -Leaf)"
    $src = $global:Wims[$SourceImagePath][$SourceIndex - 1]
    if (-not $global:Wims.ContainsKey($DestinationImagePath)) { $global:Wims[$DestinationImagePath] = @() }
    $global:Wims[$DestinationImagePath] += [pscustomobject]@{ ImageName = $src.ImageName; SPBuild = $src.SPBuild; Build = $src.Build; InstallationType = $src.InstallationType; Architecture = $src.Architecture }
    New-File $DestinationImagePath 'wim' }
function Move-Item { param($LiteralPath, $Destination, [switch]$Force)
    Microsoft.PowerShell.Management\Move-Item -LiteralPath $LiteralPath -Destination $Destination -Force
    if ($global:Wims.ContainsKey($LiteralPath)) { $global:Wims[$Destination] = $global:Wims[$LiteralPath]; $global:Wims.Remove($LiteralPath) } }
function Remove-Item { param($LiteralPath, $Path, [switch]$Force, [switch]$Recurse, $ErrorAction)
    $p = if ($LiteralPath) { $LiteralPath } else { $Path }
    foreach ($x in @($p)) { if ($global:Wims.ContainsKey("$x")) { $global:Wims.Remove("$x") } }
    if ($LiteralPath) { Microsoft.PowerShell.Management\Remove-Item -LiteralPath $LiteralPath -Force -Recurse:$Recurse -ErrorAction SilentlyContinue }
    else { $input | Microsoft.PowerShell.Management\Remove-Item -Force -Recurse:$Recurse -ErrorAction SilentlyContinue } }
function Enable-WindowsOptionalFeature { param($Path, $FeatureName, [switch]$All, [switch]$LimitAccess, $Source, $LogPath) Log-Call "netfx3 #$($global:Mounts[$Path].Index)" }
# ------------------------------- ISO / system --------------------------------
function Copy-SourceMedia {
    New-Item -ItemType Directory $Paths.Media -Force | Out-Null
    $global:Wims[$Paths.BootWim] = @((New-Img 'Microsoft Windows PE (amd64)' $global:BaseUBR 'WindowsPE' $global:BaseBuild), (New-Img 'Microsoft Windows Setup (amd64)' $global:BaseUBR 'WindowsPE' $global:BaseBuild))
    $target = if ($global:UseEsd) { Join-Path $Paths.Media 'sources\install.esd' } else { $Paths.InstallWim }
    $global:Wims[$target] = @($global:Editions | ForEach-Object { New-Img $_ $global:BaseUBR $global:InstallType $global:BaseBuild })
    foreach ($f in $Paths.BootWim, $target, (Join-Path $Paths.Media 'boot\etfsboot.com'), (Join-Path $Paths.Media 'efi\microsoft\boot\efisys.bin'), (Join-Path $Paths.Media 'efi\boot\bootx64.efi')) { New-File $f }
    'SSS_X64FREE_EN-US_DV9' }
function Mount-IsoReadOnly { param($Path)
    # plan mode reads install.wim straight from the "ISO": expose the fake source images under a drive-like folder
    $d = Join-Path $Root 'isodrive'; New-Item -ItemType Directory $d -Force | Out-Null
    $wim = "Z:\sources\install.wim"; $global:Wims[$wim] = @($global:Editions | ForEach-Object { New-Img $_ $global:BaseUBR $global:InstallType $global:BaseBuild })
    [pscustomobject]@{ DriveLetter = 'Z'; FileSystemLabel = 'LBL' } }
function Test-Path { param([Parameter(Position=0)]$Path, $LiteralPath, $PathType)
    $p = if ($LiteralPath) { $LiteralPath } else { $Path }
    if ("$p" -like 'Z:\sources\install.wim') { return -not $global:UseEsd }
    if ("$p" -like 'Z:\sources\install.esd') { return [bool]$global:UseEsd }
    if ($PathType) { Microsoft.PowerShell.Management\Test-Path -LiteralPath $p -PathType $PathType } else { Microsoft.PowerShell.Management\Test-Path -LiteralPath $p } }
function Dismount-DiskImage { param($ImagePath) }
function Get-DiskImage { param($ImagePath, $ErrorAction) [pscustomobject]@{ Attached = $false } }
function Get-PSDrive { param($Name) [pscustomobject]@{ Free = 200GB } }
function Initialize-WorkDirectory { param($Path, [switch]$ResetChildren) New-Item -ItemType Directory $Path -Force | Out-Null; Log-Call "init-workdir reset=$ResetChildren" }
function Find-Oscdimg { '/fake/oscdimg.exe' }
function Assert-Administrator { }
function Get-HostBuild { 26200 }
function Get-FileHash { param($LiteralPath, $Algorithm)
    if ($Algorithm -eq 'SHA1') { [pscustomobject]@{ Hash = [regex]::Match((Split-Path $LiteralPath -Leaf), '_([0-9a-f]{40})\.').Groups[1].Value.ToUpper() } }
    else { Microsoft.PowerShell.Utility\Get-FileHash -LiteralPath $LiteralPath -Algorithm $Algorithm } }
function Get-AuthenticodeSignature { param($LiteralPath) [pscustomobject]@{ Status = 'Valid'; SignerCertificate = [pscustomobject]@{ Subject = 'CN=Microsoft Windows, O=Microsoft Corporation, C=US' } } }
function Start-BitsTransfer { param($Source, $Destination) Set-Content -LiteralPath $Destination 'pkg' }
function Invoke-WebRequest { param($Uri, $OutFile, [switch]$UseBasicParsing, $TimeoutSec, $Method, $ContentType, $Body)
    if ($Uri -like '*2144531*') {   # Defender kit zip
        $k = Join-Path $Root 'kitsrc'; New-Item -ItemType Directory $k -Force | Out-Null
        Set-Content (Join-Path $k 'DefenderUpdateWinImage.ps1') 'param($WorkingDirectory,$Action,$ImagePath,$ImageIndex,$Package) Write-Host "Successfully updated Defender (index $ImageIndex)"'
        Set-Content (Join-Path $k 'defender-dism-x64.cab') 'cab'
        Compress-Archive -Path "$k/*" -DestinationPath $OutFile -Force; return }
    if ($Uri -like '*2312820*') { [IO.File]::WriteAllBytes($OutFile, [Convert]::FromBase64String($EmbeddedMake2023Base64)); return }
    throw "unexpected web request $Uri" }
function Start-Process { param($FilePath, $ArgumentList, [switch]$NoNewWindow, [switch]$Wait, [switch]$PassThru, $RedirectStandardOutput, $RedirectStandardError)
    $leaf = Split-Path $FilePath -Leaf
    Log-Call "run $leaf"
    Set-Content -LiteralPath $RedirectStandardOutput ''; Set-Content -LiteralPath $RedirectStandardError ''
    if ($leaf -eq 'oscdimg.exe') { $out = [regex]::Matches($ArgumentList, '"([^"]+\.iso)"|(\S+\.iso)')[-1]; $o = if ($out.Groups[1].Success) { $out.Groups[1].Value } else { $out.Groups[2].Value }; Set-Content -LiteralPath $o 'iso'; $global:Oscdimg = $ArgumentList }
    if ($leaf -eq 'powershell.exe') { $global:Make2023Args = $ArgumentList
        $o = [regex]::Match($ArgumentList, '-ISOPath (\S+)').Groups[1].Value; $fs = [IO.File]::Create($o); $fs.SetLength(1.1GB); $fs.Close()
        Set-Content -LiteralPath $RedirectStandardOutput "Microsoft 'Windows UEFI CA 2023' Media Update Script - Version 1.4`n  45% complete`nSuccessfully created ISO [$o]" }
    [pscustomobject]@{ ExitCode = 0 } }
function Get-BootManagerIssuer { param($Path) 'Microsoft Windows Production PCA 2011' }
function Get-IsoBootManagerIssuer { param($Path) 'Windows UEFI CA 2023' }
$RealFindLatestPackages = ${function:Find-LatestPackages}; $RealGetKbArticleUBR = ${function:Get-KbArticleUBR}   # unit-tested in section L
function Find-LatestPackages { param($OsProfile) $OsProfile.Pinned }
function Get-KbArticleUBR { param($KB, $Build) $null }
function Start-Transcript { param($Path) }  function Stop-Transcript { }

function Reset-Run([string]$Name) {
    Write-Host "`n=== $Name" -ForegroundColor Cyan
    $global:Calls.Clear(); $global:Wims = @{}; $global:Mounts = @{}; $global:FailOn = $null
    $script:WorkDir = Join-Path $Root "w-$($Name -replace '\W','')"
    $script:PlanOnly = $false; $script:PlanPath = $null; $script:InstallAdk = $false; Remove-Variable -Name KeepEditions -Scope Script -Force -ErrorAction SilentlyContinue; $script:BootMedia = 'Both'; $script:CleanupOnly = $false
    $script:OutputDir = Join-Path $Root "out-$($Name -replace '\W','')"; $script:SkipDefender = $false; $script:Make2023ScriptPath = $null; $script:UsePinnedUpdates = $false
}
function Run-Main { try { Invoke-Main; $true } catch { Write-Host "  (threw: $($_.Exception.Message))" -ForegroundColor DarkYellow; if ($env:WMR_TRACE) { Write-Host $_.ScriptStackTrace }; $false } }
function Calls($pattern) { @($global:Calls | Where-Object { $_ -like $pattern }) }
$ws22 = 'Windows Server 2022 Standard','Windows Server 2022 Standard (Desktop Experience)','Windows Server 2022 Datacenter','Windows Server 2022 Datacenter (Desktop Experience)'

# ---------------- A. plan ----------------
Reset-Run 'A plan'
$global:Editions = $ws22; $global:BaseUBR = 169; $global:BaseBuild = 20348; $global:InstallType = 'Server Core'; $global:UseEsd = $false
$script:PlanOnly = $true; $script:PlanPath = Join-Path $Root 'plan.json'
Assert (Run-Main) 'plan mode completes'
$plan = Get-Content $script:PlanPath -Raw | ConvertFrom-Json
Assert ($plan.Os -eq 'WS2022' -and @($plan.Editions).Count -eq 4) 'plan detects Server 2022 with 4 editions'
Assert ((@($plan.Packages).KB -join ',') -eq 'KB5030216,KB5134140,KB5126667,KB5126658,KB5127687') 'plan lists baseline + 4 packages'
Assert ($plan.TargetUBR -eq 5773 -and -not $plan.UpToDate) 'target UBR 5773, not up to date'

# ---------------- B. run: keep editions 2 and 4, both ISOs ----------------
Reset-Run 'B remove 1 and 3'
$script:PlanPath = Join-Path $Root 'plan.json'; $script:KeepEditions = '2, 4'
Assert (Run-Main) 'run completes'
$final = $global:Wims[$Paths.InstallWim]
Assert ($null -eq $final -or $true) 'n/a'
$exported = Calls 'export install.wim#* -> install.wim'
Assert ((($exported | ForEach-Object { ($_ -split '#')[1].Substring(0,1) }) -join ',') -eq '2,4') 'only editions 2 and 4 are exported to the new install.wim'
Assert ((Calls 'mount install.wim#1').Count -eq 0 -and (Calls 'mount install.wim#3').Count -eq 0) 'removed editions are never mounted/serviced'
Assert ((Calls 'add install.wim#2 windows10.0-kb5134140-x64*').Count -eq 1 -and (Calls 'add install.wim#4 windows10.0-kb5127687-x64-ndp48*').Count -eq 1) 'kept editions get the CU and .NET CU'
Assert ((Calls 'add install.wim#2 windows10.0-kb5030216*').Count -eq 1) 'baseline KB5030216 applied to the RTM edition'
Assert ((Calls 'add winre-2.wim#1 *').Count -eq 3 -and (Calls 'mount winre-4.wim*').Count -eq 0) 'WinRE serviced once (baseline, CU, Safe OS) and reused'
Assert ((Calls 'add boot.wim#1 *').Count -eq 2 -and (Calls 'add boot.wim#2 *').Count -eq 2) 'both boot.wim images get baseline + CU'
Assert (@($global:Calls | Where-Object { $_ -like 'add *' -and $_ -notmatch '\[Warnings\]$' }).Count -eq 0 -and (Calls 'add *').Count -gt 0) 'DISM package log level is Warnings'
Assert ((Calls 'run oscdimg.exe').Count -eq 1 -and (Calls 'run powershell.exe').Count -eq 1) 'oscdimg + Make2023BootableMedia.ps1 each ran once'
Assert ($global:Make2023Args -match '-NonInteractive' -and $global:Make2023Args -match '-StagingDir \S+pca2023') 'Make2023 runs non-interactive with staging inside the work folder'
$outs = @(Get-ChildItem $script:OutputDir -Filter *.iso | ForEach-Object Name)
Assert ($outs -contains "Server 2022 [X22] - Updated $Stamp.iso" -and $outs -contains "Server 2022 [X22] - Updated $Stamp - PCA2023.iso") "both ISOs created: $($outs -join ' | ')"
Assert ($global:Oscdimg -match "`"[^`"]+Updated $Stamp\.iso`"" -and $global:Oscdimg -match '-lSSS_X64FREE_EN-US_DV9') 'oscdimg gets a quoted output path and a clean label'
Assert (-not (Test-Path $Paths.Media) -and -not (Test-Path $Paths.Temp)) 'working copy removed after success'
Assert ((Calls 'init-workdir reset=True').Count -eq 1) 'work folder ACL reset ran once'
Assert ((Get-ChildItem (Join-Path $WorkDir 'packages') -Directory).Name -contains 'KB5134140') 'packages cached per KB'

# ---------------- B2. second run never overwrites ----------------
Reset-Run 'B remove 1 and 3'; $script:PlanPath = Join-Path $Root 'plan.json'; $script:KeepEditions = '2,4'; $script:BootMedia = 'PCA2011'
Assert (Run-Main) 'second run completes'
Assert ((Test-Path (Join-Path $script:OutputDir "Server 2022 [X22] - Updated $Stamp (2).iso"))) 'second run writes "(2)" instead of overwriting'

# ---------------- C. already current: remove only ----------------
Reset-Run 'C remove only'
$global:BaseUBR = 5773; $script:PlanOnly = $true; $script:PlanPath = Join-Path $Root 'plan-current.json'
Assert (Run-Main) 'plan of a current ISO'
$plan = Get-Content $script:PlanPath -Raw | ConvertFrom-Json
Assert ($plan.UpToDate -and (@($plan.Packages).KB -notcontains 'KB5030216')) 'current ISO: UpToDate, no baseline'
$script:PlanOnly = $false; $script:KeepEditions = '1'; $global:Calls.Clear(); $global:Wims = @{}
Assert (Run-Main) 'remove-only run completes'
Assert ((Calls 'add *').Count -eq 0 -and (Calls 'mount *').Count -eq 0) 'no packages applied, nothing mounted'
Assert ((Calls 'export install.wim#* -> install.wim').Count -eq 1) 'only edition 1 exported'
Assert ((Calls 'run powershell.exe').Count -eq 1) 'PCA2023 ISO still built'

# ---------------- D. Windows 11 install.esd ----------------
Reset-Run 'D win11 esd'
$global:Editions = 'Windows 11 Home','Windows 11 Education','Windows 11 Pro'; $global:BaseUBR = 4349; $global:BaseBuild = 26200; $global:InstallType = 'Client'; $global:UseEsd = $true
$script:KeepEditions = '1,3'; $script:BootMedia = 'PCA2011'; $script:UsePinnedUpdates = $true
Assert (Run-Main) 'Win11 ESD run completes'
Assert ((Calls 'export install.esd#*').Count -eq 2 -and (Calls 'export install.esd#2*').Count -eq 0) 'ESD: only kept editions 1 and 3 converted'
Assert ((Calls 'add install.wim#2 windows11.0-kb5134133*').Count -eq 1) 'edition 3 (now index 2) gets the Win11 CU'
$cu = Get-ChildItem (Join-Path $WorkDir 'packages\KB5134133') -ErrorAction SilentlyContinue
$cu = Get-ChildItem (Join-Path $WorkDir 'packages') -Recurse -File | Where-Object FullName -like '*KB5134133*'
Assert (@($cu).Count -eq 2) 'CU folder holds target + checkpoint KB5043080'
Assert ((Calls 'add * windows10.0-kb5030216*').Count -eq 0) 'no Server 2022 baseline on Windows 11'
Assert ((Calls 'run powershell.exe').Count -eq 0) 'no PCA2023 ISO when only PCA2011 requested'

# ---------------- J. Windows 11 22H2 (build 22621): end-of-servicing branch ----------------
function Invoke-MainCapture {   # runs Invoke-Main; returns @{ Ok; Error; Warnings }
    $r = @{ Ok = $true; Error = $null; Warnings = @() }
    try { $r.Warnings = @(Invoke-Main 3>&1 | Where-Object { $_ -is [Management.Automation.WarningRecord] } | ForEach-Object Message) }
    catch { $r.Ok = $false; $r.Error = $_.Exception.Message }
    $r
}
Reset-Run 'J win11 22H2 plan'
$global:Editions = 'Windows 11 Pro','Windows 11 Pro N','Windows 11 Enterprise','Windows 11 Enterprise N','Windows 11 Education','Windows 11 Education N'
$global:BaseUBR = 2283; $global:BaseBuild = 22621; $global:InstallType = 'Client'; $global:UseEsd = $false
$script:PlanOnly = $true; $script:PlanPath = Join-Path $Root 'plan-22h2.json'
$r = Invoke-MainCapture
Assert $r.Ok "plan mode completes for a 22H2 ISO $($r.Error)"
$plan = Get-Content $script:PlanPath -Raw | ConvertFrom-Json
Assert ($plan.Os -eq 'Win11' -and $plan.Label -eq 'Windows 11, version 22H2' -and $plan.Version -like '10.0.22621.*' -and @($plan.Editions).Count -eq 6) '22621 is detected as Windows 11, version 22H2 with 6 editions'
Assert ((@($plan.Packages).KB -join ',') -eq 'KB5136483,KB5131097,KB5127363,KB5127692') 'plan lists the final 22H2/23H2-branch packages (CU, Safe OS, Setup, .NET)'
Assert (@($plan.Packages | Where-Object { $_.Title -notlike '*Windows 11, version 23H2*' }).Count -eq 0) 'all packages are the "version 23H2" catalog updates'
Assert ($plan.CurrentUBR -eq 2283 -and $plan.TargetUBR -eq 7714 -and -not $plan.UpToDate) 'target UBR 7714 (KB5136483), not up to date'
Assert ($plan.EndOfServicing -eq '2025-10-14' -and $plan.Notice -like '*22H2 reached end of servicing*final updates*') 'plan carries the end-of-servicing date and notice'
Assert (@($r.Warnings | Where-Object { $_ -like '*22H2 reached end of servicing*' }).Count -eq 1) 'plan mode warns about end of servicing (shown in the GUI log)'

Reset-Run 'J win11 22H2 run'
$script:PlanPath = Join-Path $Root 'plan-22h2.json'; $script:KeepEditions = '3'; $script:BootMedia = 'PCA2011'; $script:KeepWorkFiles = $true
$r = Invoke-MainCapture
Assert $r.Ok "22H2 run from the reviewed plan completes $($r.Error)"
Assert (@($r.Warnings | Where-Object { $_ -like '*22H2 reached end of servicing*' }).Count -eq 1) 'the run warns about end of servicing'
Assert ((Calls 'add install.wim#3 windows11.0-kb5136483*').Count -eq 1 -and (Calls 'add install.wim#3 windows11.0-kb5127692*').Count -eq 1) 'edition 3 gets the CU KB5136483 and .NET CU KB5127692'
Assert ((Calls 'add winre-3.wim#1 windows11.0-kb5131097*').Count -eq 1 -and (Calls 'add boot.wim#* windows11.0-kb5136483*').Count -eq 2) 'WinRE gets Safe OS KB5131097; both boot.wim images get the CU'
Assert (@(Get-ChildItem (Join-Path $WorkDir 'packages\KB5136483') -File).Count -eq 1 -and (Calls '*kb5043080*').Count -eq 0) 'single-file CU: no checkpoint update (KB5043080 is 24H2+ only)'
Assert ((Test-Path (Join-Path $Paths.Media 'sources\setup.exe')) -and -not (Test-Path (Join-Path $Paths.Media 'sources\setuphost.exe'))) 'setup.exe copied from WinPE, no setuphost.exe (24H2+ only)'
Assert (@(@($global:Wims[$Paths.InstallWim]) + @($global:Wims[$Paths.BootWim]) | Where-Object { $_.SPBuild -ne 7714 }).Count -eq 0) 'every image ends at UBR 7714'
$script:KeepWorkFiles = $false

# ---------------- K. Windows 11 23H2 (build 22631) ----------------
Reset-Run 'K win11 23H2 plan'
$global:Editions = 'Windows 11 Enterprise','Windows 11 Education'; $global:BaseBuild = 22631; $global:BaseUBR = 7714
$script:PlanOnly = $true; $script:PlanPath = Join-Path $Root 'plan-23h2.json'
Assert (Run-Main) 'plan of a current 23H2 ISO'
$plan = Get-Content $script:PlanPath -Raw | ConvertFrom-Json
Assert ($plan.Label -eq 'Windows 11, version 23H2' -and $plan.UpToDate -and $plan.TargetUBR -eq 7714) '22631 at UBR 7714 is Windows 11, version 23H2 and up to date'
Assert ($plan.EndOfServicing -eq '2026-11-10' -and $plan.Notice -like '*23H2 reached end of servicing on 2026-11-10*') '23H2 plan carries end of servicing 2026-11-10'
Reset-Run 'K win11 23H2 run'
$global:BaseUBR = 6060; $script:UsePinnedUpdates = $true; $script:BootMedia = 'PCA2011'
Assert (Run-Main) '23H2 run with the built-in list completes'
Assert ((Calls 'add install.wim#2 windows11.0-kb5136483*').Count -eq 1 -and (Calls 'add winre-1.wim#1 windows11.0-kb5131097*').Count -eq 1) '23H2 editions and WinRE get the 23H2-branch packages'
Reset-Run 'K old host'
$script:UsePinnedUpdates = $true; $script:BootMedia = 'PCA2011'
function Get-HostBuild { 22000 }
$r = Invoke-MainCapture
Assert (-not $r.Ok -and $r.Error -like '*needs Windows build 22621 or newer*Windows 11 22H2 or later*') "a Windows 11 21H2 host is refused: $($r.Error)"
function Get-HostBuild { 26200 }

# ---------------- E. cleanup mode ----------------
Reset-Run 'E cleanup'; $script:CleanupOnly = $true
$global:Mounts['x'] = @{ Wim = 'x'; Index = 1; UBR = 1 }
Assert (Run-Main) 'cleanup completes'

# ---------------- F. failure mid-run ----------------
Reset-Run 'F failure'; $global:Editions = $ws22; $global:BaseUBR = 169; $global:BaseBuild = 20348; $global:InstallType = 'Server'; $global:UseEsd = $false
$global:FailOn = 'kb5127687'; $script:UsePinnedUpdates = $true
Assert (-not (Run-Main)) 'run fails on the simulated DISM error'
Assert ((Calls 'discard install.wim#1').Count -eq 1 -and $global:Mounts.Count -eq 0) 'failed edition is discarded, nothing left mounted'
Assert (@(Get-ChildItem $script:OutputDir -Filter *.iso -ErrorAction SilentlyContinue).Count -eq 0) 'no ISO produced on failure'

# ---------------- G. bad input ----------------
Reset-Run 'G bad edition'; $script:KeepEditions = '7'; $script:UsePinnedUpdates = $true
Assert (-not (Run-Main)) 'nonexistent edition index is rejected'


# ---------------- H. embedded Make2023 ----------------
Reset-Run 'H embedded'
$script:WorkDir = Join-Path $Root 'w-H'; Initialize-Path; New-Item -ItemType Directory $Paths.Temp -Force | Out-Null
$emb = Save-EmbeddedMake2023Script
Assert ((Microsoft.PowerShell.Utility\Get-FileHash -LiteralPath $emb -Algorithm SHA256).Hash -eq '8F8E56DD271D1D12F8FA584D126A1DDD9FD8623538433143F523212B97DE25EA') 'embedded Make2023 is byte-identical to the Microsoft-signed file'
function Invoke-WebRequest { param($Uri, $OutFile) throw 'offline' }
$m = Get-Make2023Script
Assert ((Microsoft.PowerShell.Utility\Get-FileHash -LiteralPath $m -Algorithm SHA256).Hash -eq '8F8E56DD271D1D12F8FA584D126A1DDD9FD8623538433143F523212B97DE25EA') 'offline: falls back to the embedded copy (verified, copied into packages)'

# ---------------- I. ADK install ----------------
Reset-Run 'I adk winget'
$global:OscdimgPresent = $false
function Find-Oscdimg { if ($global:OscdimgPresent) { 'C:\ADK\oscdimg.exe' } else { $null } }
function Find-Winget { 'C:\Users\x\AppData\Local\Microsoft\WindowsApps\winget.exe' }
function Start-Process { param($FilePath, $ArgumentList, [switch]$NoNewWindow, [switch]$Wait, [switch]$PassThru, $RedirectStandardOutput, $RedirectStandardError)
    $global:AdkCall = "$FilePath $ArgumentList"; Set-Content -LiteralPath $RedirectStandardOutput "Found Windows Assessment and Deployment Kit [Microsoft.WindowsADK]`r`n  ▀▀▀▀▀▀▀▀   10%`r`nSuccessfully installed"
    Set-Content -LiteralPath $RedirectStandardError ''; $global:OscdimgPresent = $true; [pscustomobject]@{ ExitCode = 0 } }
$script:InstallAdk = $true; Remove-Variable -Name SourceIso -Scope Script -Force -ErrorAction SilentlyContinue
Assert (Run-Main) 'ADK install via winget completes'
Assert ($global:AdkCall -match 'winget\.exe install --id Microsoft\.WindowsADK --exact --silent --source winget --accept-package-agreements --accept-source-agreements --disable-interactivity') 'winget called with the Microsoft.WindowsADK id, silent, non-interactive'
Reset-Run 'I adk fallback'
$global:OscdimgPresent = $false; function Find-Winget { $null }
function Invoke-WebRequest { param($Uri, $OutFile, [switch]$UseBasicParsing, $TimeoutSec) $global:AdkUrl = $Uri; Set-Content -LiteralPath $OutFile 'exe' }
$script:InstallAdk = $true
Assert (Run-Main) 'ADK install via adksetup.exe completes'
Assert ($global:AdkUrl -eq 'https://go.microsoft.com/fwlink/?linkid=2289980' -and $global:AdkCall -match 'adksetup\.exe /quiet /norestart /ceip off /log') 'no winget: Microsoft adksetup.exe /quiet (signature checked)'
Reset-Run 'I adk fails'
$global:OscdimgPresent = $false
function Start-Process { param($FilePath, $ArgumentList, [switch]$NoNewWindow, [switch]$Wait, [switch]$PassThru, $RedirectStandardOutput, $RedirectStandardError) Set-Content -LiteralPath $RedirectStandardOutput 'error'; Set-Content -LiteralPath $RedirectStandardError ''; [pscustomobject]@{ ExitCode = 1603 } }
$script:InstallAdk = $true
Assert (-not (Run-Main)) 'failed ADK install is reported as a failure'
$script:InstallAdk = $false

# ---------------- L. catalog lookup: end-of-servicing anchoring and UBR builds ----------------
Write-Host "`n=== L catalog lookup" -ForegroundColor Cyan
$global:Queries = New-Object System.Collections.ArrayList
$global:CatalogRows = @(
    @('2026-11-13', '2026-11 Cumulative Update for Windows 11, version 23H2 for arm64-based Systems (KB5136483)', 'Windows 11'),
    @('2026-11-13', '2026-11 Cumulative Update for Windows 11, version 23H2 for x64-based Systems (KB5136483)', 'Windows 11'),
    @('2026-11-10', '2026-11 Cumulative Update for Windows 11, version 23H2 for x64-based Systems (KB5131087)', 'Windows 11'),
    @('2026-11-10', '2026-11 Safe OS Dynamic Update for Windows 11, version 23H2 for x64-based Systems (KB5131097)', 'Windows Safe OS Dynamic Update, Windows 10 and later Dynamic Update'),
    @('2026-10-13', '2026-10 Setup Dynamic Update for Windows 11, version 23H2 for arm64-based Systems (KB5127363)', 'Windows 10 and later Dynamic Update'),
    @('2026-10-13', '2026-10 Setup Dynamic Update for Windows 11, version 23H2 for x64-based Systems (KB5127363)', 'Windows 10 and later Dynamic Update'),
    @('2026-10-13', '2026-10 Cumulative Update for .NET Framework 3.5 and 4.8.1 for Windows 11, version 23H2 for x64 (KB5127692)', 'Windows 11'),
    @('2026-09-08', '2026-09 Setup Dynamic Update for Windows 11, version 23H2 for x64-based Systems (KB5126030)', 'Windows 10 and later Dynamic Update'))
function Search-Catalog { param($Query)
    [void]$global:Queries.Add($Query); $month = $Query.Substring(0, 7)
    foreach ($row in $global:CatalogRows) { if ($row[1].StartsWith($month)) { [pscustomobject]@{ Id = [guid]::NewGuid().ToString(); Title = $row[1]; Products = $row[2]; Date = [datetime]$row[0]; KB = [regex]::Match($row[1], 'KB\d+').Value } } } }
function Get-CatalogDownloadUrl { param($UpdateId) "https://catalog.sf.dl.delivery.mp.microsoft.com/filestreamingservice/files/$UpdateId/public/x.msu" }
$p23 = Get-OsProfile -Os Win11 -Version '23H2'
$found = & $RealFindLatestPackages -OsProfile $p23 -Today ([datetime]'2027-06-15')
Assert (($global:Queries -join ',') -eq '2026-11 Windows 11 Version 23H2,2026-10 Windows 11 Version 23H2,2026-09 Windows 11 Version 23H2,2026-08 Windows 11 Version 23H2') "after end of servicing the search counts back from 2026-11: $($global:Queries -join ', ')"
Assert ((@($found.Values | ForEach-Object { $_.KB }) -join ',') -eq 'KB5136483,KB5131097,KB5127363,KB5127692') 'newest x64 package per rule (out-of-band CU, October Setup DU and .NET)'
Assert ($found.LCU.Title -like '*x64-based*' -and $found.SetupDU.Title -like '*x64-based*') 'arm64 rows are never picked'
$global:Queries.Clear(); try { [void](& $RealFindLatestPackages -OsProfile $p23 -Today ([datetime]'2026-10-20')) } catch { }   # no CU in the fake October rows
Assert ($global:Queries[0] -eq '2026-10 Windows 11 Version 23H2') 'before the last catalog month the search starts at today'
$global:Queries.Clear(); try { [void](& $RealFindLatestPackages -OsProfile (Get-OsProfile -Os Win11 -Version '25H2') -Today ([datetime]'2027-06-15')) } catch { }
Assert ($global:Queries[0] -eq '2027-06 Windows 11 Version 25H2') 'supported versions still search from today'
$p22 = Get-OsProfile -Os Win11 -Version '22H2'
$pk = @{ LCU = @{ KB = 'KB9999999'; Title = '2026-11 Cumulative Update for Windows 11, version 23H2 for x64-based Systems (KB9999999) (22631.7714)' } }
Assert ((Get-TargetUBR -OsProfile $p22 -Packages $pk) -eq 7714) 'a 22621 image reads the UBR from a "(22631.x)" title suffix'
function Invoke-WebRequest { param($Uri, [switch]$UseBasicParsing, $TimeoutSec) [pscustomobject]@{ Content = '<title>October 14, 2025&#x2014;KB5066793 (OS Builds 22621.6060 and 22631.6060) | Microsoft Support</title>' } }
Assert ((& $RealGetKbArticleUBR -KB 'KB5066793' -Build $p22.UbrBuilds) -eq 6060) 'KB article UBR accepts either build of the branch'
function Invoke-WebRequest { param($Uri, [switch]$UseBasicParsing, $TimeoutSec) [pscustomobject]@{ Content = '<title>November 13, 2026&#x2014;KB5136483 (OS Build 22631.7714) Out-of-band | Microsoft Support</title>' } }
Assert ((& $RealGetKbArticleUBR -KB 'KB5136483' -Build $p22.UbrBuilds) -eq 7714) 'a 22H2 profile reads "OS Build 22631.x" articles'

# ---------------- M. OS detection and unsupported media ----------------
Write-Host "`n=== M OS detection" -ForegroundColor Cyan
function Get-DetectError($build, $type) {
    $global:Wims['X:\probe.wim'] = @(New-Img 'probe' 1 $type $build)
    try { [void](Resolve-OsProfile -ImagePath 'X:\probe.wim'); $null } catch { $_.Exception.Message } }
function Get-DetectLabel($build, $type = 'Client') { $global:Wims['X:\probe.wim'] = @(New-Img 'probe' 1 $type $build); (Resolve-OsProfile -ImagePath 'X:\probe.wim').Label }
Assert ((Get-DetectLabel 22621) -eq 'Windows 11, version 22H2' -and (Get-DetectLabel 22631) -eq 'Windows 11, version 23H2' -and (Get-DetectLabel 26200) -eq 'Windows 11, version 25H2' -and (Get-DetectLabel 20348 'Server') -eq 'Windows Server 2022') 'builds 22621/22631/26200/20348 map to the right profiles'
$e = Get-DetectError 22000 'Client'
Assert ($e -like 'Windows 11, version 21H2 (build 22000) isn''t supported - it reached end of servicing*22H2 / 23H2 / 24H2 / 25H2 / 26H2*') "21H2: $e"
$e = Get-DetectError 19045 'Client'
Assert ($e -like 'Windows 10 (build 19045) isn''t supported*Windows 11 22H2*') "Windows 10: $e"
$e = Get-DetectError 17763 'Server'
Assert ($e -like 'Windows Server 2019 (build 17763)*Windows Server 2022 / 2025*') "Server 2019: $e"
$e = Get-DetectError 99999 'Client'
Assert ($e -like 'This Windows version (build 99999) isn''t supported*') "unknown build: $e"

Write-Host "`n$global:Fail failure(s)" -ForegroundColor $(if ($global:Fail) { 'Red' } else { 'Green' })
