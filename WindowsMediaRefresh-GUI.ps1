#Requires -Version 5.1
<#
.SYNOPSIS
    Windows Media Refresh - a GUI for Update-WindowsMedia.ps1.

.DESCRIPTION
    Queue Windows Server 2022, Windows Server 2025 and Windows 11 (24H2/25H2/26H2) ISOs, look up the
    updates each one needs on the Microsoft Update Catalog, choose which editions to keep, review,
    then patch them one after another. Optionally builds an ISO with the new Secure Boot certificate
    (boot manager signed by Windows UEFI CA 2023, via Microsoft's Make2023BootableMedia.ps1).

    Workflow: Add ISO -> 1. Check for updates -> pick editions / review -> 2. Start.

    How it works: every job runs Update-WindowsMedia.ps1 in a hidden child PowerShell process
    (so the window stays responsive and a crash can't take the GUI down). The engine appends its
    progress to a "UI log" file that a timer reads into the Log tab. Only one job runs at a time.

    Start it with "Start Windows Media Refresh.cmd". Keep it in the same folder as
    Update-WindowsMedia.ps1, WindowsMediaRefresh.Common.psm1 and Make2023BootableMedia.ps1.
#>
$ErrorActionPreference = 'Stop'

#region ---- Startup: elevation and dependencies ----------------------------------------------------

# DISM, image mounting and Make2023BootableMedia.ps1 all need administrator rights.
$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    try {
        Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -Verb RunAs `
            -ArgumentList "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File `"$PSCommandPath`""
    } catch {
        Add-Type -AssemblyName System.Windows.Forms
        [void][System.Windows.Forms.MessageBox]::Show('Windows Media Refresh needs administrator rights to service images.', 'Windows Media Refresh', 'OK', 'Warning')
    }
    return
}

Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$AppTitle     = 'Windows Media Refresh'
$Engine       = Join-Path $PSScriptRoot 'Update-WindowsMedia.ps1'
$CommonModule = Join-Path $PSScriptRoot 'WindowsMediaRefresh.Common.psm1'
$PowerShellExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$SettingsDir  = Join-Path $env:APPDATA 'WindowsMediaRefresh'
$SettingsFile = Join-Path $SettingsDir 'settings.json'

foreach ($required in $Engine, $CommonModule) {
    if (-not (Test-Path -LiteralPath $required)) {
        [void][System.Windows.Forms.MessageBox]::Show("$(Split-Path $required -Leaf) was not found next to this script:`n$PSScriptRoot", $AppTitle, 'OK', 'Error')
        return
    }
}
Import-Module $CommonModule -Force -DisableNameChecking     # Initialize-WorkDirectory, Join-ProcessArgument, Find-Oscdimg

#endregion

#region ---- Settings (remembered per user in %APPDATA%\WindowsMediaRefresh) -------------------------

$Settings = [ordered]@{
    WorkDir = 'C:\WinMediaRefresh'; OutputMode = 'Source'; OutputDir = ''
    Standard = $true; Pca2023 = $true; NetFx3 = $false; ResetBase = $false; Defender = $true; LastFolder = ''
}
try {
    if (Test-Path -LiteralPath $SettingsFile) {
        $saved = Get-Content -LiteralPath $SettingsFile -Raw | ConvertFrom-Json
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

$font     = New-Object System.Drawing.Font('Segoe UI', 9)
$fontBold = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
$fontMono = New-Object System.Drawing.Font('Consolas', 9)
$grey     = [System.Drawing.Color]::DimGray

$Form = New-Object System.Windows.Forms.Form
$Form.Text = $AppTitle
$Form.Font = $font
$Form.ClientSize  = New-Object System.Drawing.Size(990, 790)
$Form.MinimumSize = New-Object System.Drawing.Size(1006, 760)
$Form.StartPosition = 'CenterScreen'

function New-Control([string]$Type, [int]$X, [int]$Y, [int]$Width, [int]$Height, [string]$Text = '', [string]$Anchor = 'Top,Left') {
    $c = New-Object "System.Windows.Forms.$Type"
    $c.Location = New-Object System.Drawing.Point($X, $Y)
    $c.Size = New-Object System.Drawing.Size($Width, $Height)
    if ($Text) { $c.Text = $Text }
    $c.Anchor = [System.Windows.Forms.AnchorStyles]$Anchor
    $c
}

# -- queue --
$lblQueue = New-Control Label 10 8 760 18 'ISOs to process - add them (or drag ISO files onto the list), check for updates, choose editions, then Start.'
$lv = New-Control ListView 10 28 760 232 '' 'Top,Left,Right'
$lv.View = 'Details'; $lv.FullRowSelect = $true; $lv.HideSelection = $false; $lv.MultiSelect = $true; $lv.AllowDrop = $true
foreach ($column in @(@('ISO', 245), @('Windows', 150), @('Build now -> after', 115), @('Editions', 80), @('Updates', 75), @('Status', 95))) {
    [void]$lv.Columns.Add($column[0], $column[1])
}
$btnAdd    = New-Control Button 780 28  200 32 'Add ISO...' 'Top,Right'
$btnRemove = New-Control Button 780 64  200 32 'Remove selected' 'Top,Right'
$btnClear  = New-Control Button 780 100 200 32 'Clear list' 'Top,Right'
$btnCheck  = New-Control Button 780 144 200 36 '1. Check for updates' 'Top,Right'
$btnStart  = New-Control Button 780 184 200 36 '2. Start' 'Top,Right'
$btnCancel = New-Control Button 780 224 200 36 'Cancel' 'Top,Right'
$btnCheck.Font = $fontBold; $btnStart.Font = $fontBold; $btnCancel.Enabled = $false

# -- boot media / Secure Boot --
$grpBoot = New-Control GroupBox 10 268 480 128 'Boot media / Secure Boot' 'Top,Left'
$chkStd  = New-Control CheckBox 12 22 460 20 'Standard ISO (current certificate - Microsoft Windows Production PCA 2011)'
$chk2023 = New-Control CheckBox 12 46 460 20 'Insert new Secure Boot certificates (Windows UEFI CA 2023 ISO)'
$lblBoot = New-Control Label 30 70 440 52 ("The 2023 ISO is made by Microsoft's Make2023BootableMedia.ps1 (KB5053484). It boots on PCs whose firmware " +
                                           "trusts Windows UEFI CA 2023 - required where the 2011 certificate has been revoked. Keep both ticked if unsure.")
$lblBoot.ForeColor = $grey
$grpBoot.Controls.AddRange(@($chkStd, $chk2023, $lblBoot))

# -- options --
$grpOpts  = New-Control GroupBox 500 268 480 128 'Options' 'Top,Left,Right'
$chkDef   = New-Control CheckBox 12 22 460 20 'Include Microsoft Defender update for installation images'
$chkNet   = New-Control CheckBox 12 46 460 20 'Enable .NET Framework 3.5 in every kept edition'
$chkReset = New-Control CheckBox 12 70 460 20 'Reset base (smaller image - installed updates cannot be uninstalled)'
$lblOpts  = New-Control Label 30 94 440 28 'Each kept edition, its WinRE and both boot images are patched separately.'
$lblOpts.ForeColor = $grey
$grpOpts.Controls.AddRange(@($chkDef, $chkNet, $chkReset, $lblOpts))

# -- folders --
$grpDirs = New-Control GroupBox 10 402 970 104 'Folders' 'Top,Left,Right'
$rbSame  = New-Control RadioButton 12 20 400 20 'Save new ISOs next to each source ISO'
$rbDir   = New-Control RadioButton 12 46 140 20 'Save new ISOs in:'
$txtOut  = New-Control TextBox 155 45 700 22 '' 'Top,Left,Right'
$btnOut  = New-Control Button 865 44 92 24 'Browse...' 'Top,Right'
$lblWork = New-Control Label 12 76 140 20 'Work folder:'
$txtWork = New-Control TextBox 155 73 700 22 '' 'Top,Left,Right'
$btnWork = New-Control Button 865 72 92 24 'Browse...' 'Top,Right'
$grpDirs.Controls.AddRange(@($rbSame, $rbDir, $txtOut, $btnOut, $lblWork, $txtWork, $btnWork))

# -- tabs: selected ISO (edition picker + details) and log --
$tabs       = New-Control TabControl 10 512 970 236 '' 'Top,Bottom,Left,Right'
$tabDetails = New-Object System.Windows.Forms.TabPage; $tabDetails.Text = 'Selected ISO'
$tabLog     = New-Object System.Windows.Forms.TabPage; $tabLog.Text = 'Log'

$split = New-Object System.Windows.Forms.SplitContainer
$split.Dock = 'Fill'; $split.SplitterDistance = 360; $split.FixedPanel = 'Panel1'
$lblEditions = New-Object System.Windows.Forms.Label
$lblEditions.Dock = 'Top'; $lblEditions.Height = 34
$lblEditions.Text = "Editions on this ISO - ticked: patch and keep,`r`nunticked: remove from the new ISO"
$clbEditions = New-Object System.Windows.Forms.CheckedListBox
$clbEditions.Dock = 'Fill'; $clbEditions.CheckOnClick = $true; $clbEditions.IntegralHeight = $false
$btnKeepAll = New-Object System.Windows.Forms.Button
$btnKeepAll.Dock = 'Bottom'; $btnKeepAll.Height = 26; $btnKeepAll.Text = 'Keep all editions'
$split.Panel1.Controls.AddRange(@($clbEditions, $btnKeepAll, $lblEditions))   # Fill control first so Top/Bottom dock around it

$txtDetails = New-Object System.Windows.Forms.TextBox
$txtLog     = New-Object System.Windows.Forms.TextBox
foreach ($t in $txtDetails, $txtLog) {
    $t.Multiline = $true; $t.ReadOnly = $true; $t.ScrollBars = 'Both'; $t.WordWrap = $false
    $t.Dock = 'Fill'; $t.Font = $fontMono; $t.BackColor = [System.Drawing.Color]::White
}
$split.Panel2.Controls.Add($txtDetails)
$tabDetails.Controls.Add($split); $tabLog.Controls.Add($txtLog)
$tabs.TabPages.AddRange(@($tabDetails, $tabLog))

# -- status bar --
$lblStatus   = New-Control Label 10 758 640 22 'Ready.' 'Bottom,Left,Right'
$btnOpenOut  = New-Control Button 660 754 156 28 'Open output folder' 'Bottom,Right'
$btnOpenLogs = New-Control Button 824 754 156 28 'Open logs folder' 'Bottom,Right'

$Form.Controls.AddRange(@($lblQueue, $lv, $btnAdd, $btnRemove, $btnClear, $btnCheck, $btnStart, $btnCancel,
                          $grpBoot, $grpOpts, $grpDirs, $tabs, $lblStatus, $btnOpenOut, $btnOpenLogs))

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
    $Item.SubItems[0].Text = $t.Path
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

function Get-DetailText($Tag) {
    if (-not $Tag) { return 'Select one ISO to choose its editions and see what will be applied to it.' }
    $sb = New-Object System.Text.StringBuilder
    $line = { param($s) [void]$sb.AppendLine($s) }
    & $line "ISO:      $($Tag.Path)"
    & $line "Status:   $($Tag.Status)"
    if (-not $Tag.Plan) { & $line ''; & $line 'Not checked yet - click "1. Check for updates".'; return $sb.ToString() }
    $p = $Tag.Plan
    & $line "Windows:  $($p.Label)   build $($p.Version)"
    $removed = @($p.Editions | Where-Object { @($Tag.Keep) -notcontains [int]$_.Index })
    & $line ("Editions: keeping {0} of {1}{2}" -f @($Tag.Keep).Count, @($p.Editions).Count, $(if ($removed.Count) { " - removing: " + (($removed | ForEach-Object { $_.Name }) -join ', ') } else { '' }))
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

function Set-Busy([bool]$Busy) {
    foreach ($c in $btnAdd, $btnRemove, $btnClear, $btnCheck, $btnStart, $grpBoot, $grpOpts, $grpDirs) { $c.Enabled = -not $Busy }
    $btnCancel.Enabled = $Busy
    $lv.AllowDrop = -not $Busy
    $clbEditions.Enabled = -not $Busy -and [bool](Get-SelectedTag) -and [bool](Get-SelectedTag).Plan
    $btnKeepAll.Enabled = $clbEditions.Enabled
}

function Get-EngineArgument([string]$Kind, $Tag, [string]$WorkDir, [string]$UiLog) {
    <# Builds the engine's argument list for one job. Values go through Join-ProcessArgument. #>
    $a = @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $Engine,
           '-SourceIso', $Tag.Path, '-WorkDir', $WorkDir, '-UiLog', $UiLog)
    switch ($Kind) {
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
    $wd = Get-WorkDir
    $t = $Item.Tag
    $guiDir = Join-Path $wd 'gui'
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $uiLog   = Join-Path $guiDir "$Kind-$stamp-$($t.Id).log"
    $errFile = Join-Path $guiDir "$Kind-$stamp-$($t.Id).err.txt"
    if (-not $t.PlanFile) { $t.PlanFile = Join-Path $guiDir "plan-$($t.Id).json" }
    switch ($Kind) {
        'Plan'    { if (Test-Path -LiteralPath $t.PlanFile) { Remove-Item -LiteralPath $t.PlanFile -Force }; $t.Status = 'Checking...' }
        'Run'     { $t.Status = 'Running...'; $t.Outputs = @() }
        'Cleanup' { $t.Status = 'Cleaning up...' }
    }
    $arguments = Get-EngineArgument -Kind $Kind -Tag $t -WorkDir $wd -UiLog $uiLog
    Update-Row $Item
    Add-GuiLog "$Kind - $($t.Path)"
    try   { $proc = Start-Process -FilePath $PowerShellExe -ArgumentList $arguments -WindowStyle Hidden -RedirectStandardError $errFile -PassThru }
    catch { $proc = Start-Process -FilePath $PowerShellExe -ArgumentList $arguments -WindowStyle Minimized -PassThru }
    $null = $proc.Handle          # keeps ExitCode readable after the process exits
    $script:Job = @{ Kind = $Kind; Item = $Item; Proc = $proc; UiLog = $uiLog; ErrFile = $errFile; Pos = 0L }
    $lblStatus.Text = "$Kind`: $([IO.Path]::GetFileName($t.Path))"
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
            foreach ($m in [regex]::Matches($text, '(?m)^OUTPUT: (.+?)\s*$')) { $j.Item.Tag.Outputs += $m.Groups[1].Value }
        } finally { $fs.Dispose() }
    } catch { }   # the engine may be writing at this moment; read again on the next tick
}

function Complete-Job {
    <# Called when the engine process has exited: record the result and start the next job. #>
    $j = $script:Job
    Read-JobLog
    $code = $j.Proc.ExitCode
    $errText = if (Test-Path -LiteralPath $j.ErrFile) { (Get-Content -LiteralPath $j.ErrFile -Raw -ErrorAction SilentlyContinue) } else { '' }
    $t = $j.Item.Tag
    $script:Job = $null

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
                } else {
                    $t.Plan = $null; $t.Status = 'Check failed'
                    if ($errText) { Add-Log "ERROR: $errText`r`n" }
                }
            }
            'Run' {
                if ($code -eq 0) { $t.Status = 'Done' }
                else { $t.Status = 'Failed'; if ($errText) { Add-Log "ERROR: $errText`r`n" } }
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
        if (-not $lv.Items.Contains($next.Item)) { continue }
        try { Start-EngineJob $next.Kind $next.Item; Set-Busy $true; return }
        catch { $next.Item.Tag.Status = 'Failed'; Update-Row $next.Item; Add-GuiLog "Could not start: $($_.Exception.Message)" }
    }
    Set-Busy $false
    $done = @($lv.Items | Where-Object { $_.Tag.Status -eq 'Done' }).Count
    $lblStatus.Text = "Idle. $done ISO(s) done."
    Add-GuiLog 'Queue finished.'
    Show-Selection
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
    if (-not (Find-Oscdimg)) {
        [void](Show-Message ("The Windows ADK 'Deployment Tools' feature is needed to build ISOs (oscdimg.exe) and wasn't found.`n`n" +
                             "Install it from https://aka.ms/adk or run:`n  winget install --id Microsoft.WindowsADK`nthen click Start again.") 'Warning')
        return
    }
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
        try {   # discard mounted images in the background after the window closes
            $wd = Get-WorkDir
            $arguments = Join-ProcessArgument @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $Engine,
                                                '-SourceIso', $item.Tag.Path, '-WorkDir', $wd, '-CleanupOnly')
            Start-Process -FilePath $PowerShellExe -WindowStyle Hidden -ArgumentList $arguments
        } catch { }   # best effort - the next run discards left-over mounts anyway
    }
    $timer.Stop()
    Save-Settings
})

$Form.Add_Shown({
    Show-Selection
    Add-GuiLog "Engine: $Engine"
    if (-not (Find-Oscdimg)) { Add-GuiLog 'Windows ADK Deployment Tools (oscdimg.exe) not found - install it before clicking Start (winget install --id Microsoft.WindowsADK).' }
    $build = [Environment]::OSVersion.Version.Build
    if ($build -lt 26100) { Add-GuiLog "This PC is build $build - Server 2022 ISOs work; Server 2025 / Windows 11 ISOs need Windows 11 24H2 or newer." }
    $Form.Activate()
})

#endregion

$timer.Start()
[void]$Form.ShowDialog()
$timer.Dispose()
$Form.Dispose()
