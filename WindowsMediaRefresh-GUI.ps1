#Requires -Version 5.1
<#
.SYNOPSIS
    Windows Media Refresh - GUI for Update-WindowsMedia.ps1.

.DESCRIPTION
    Queue Windows Server 2022, Windows Server 2025 and Windows 11 (24H2/25H2/26H2) ISOs, look up the
    updates each one needs on the Microsoft Update Catalog, review the list, then patch them one
    after another. Optionally builds an ISO with the new Secure Boot certificate (boot manager signed
    by Windows UEFI CA 2023, via Microsoft's Make2023BootableMedia.ps1 / KB5053484).

    Start it with "Start Windows Media Refresh.cmd". Keep it in the same folder as
    Update-WindowsMedia.ps1 and Make2023BootableMedia.ps1.
#>
$ErrorActionPreference = 'Stop'

# ---- Relaunch elevated (DISM, mounting and Make2023BootableMedia.ps1 all need admin rights) ----
$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    try {
        Start-Process -FilePath powershell.exe -Verb RunAs -ArgumentList "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File `"$PSCommandPath`""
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
$SettingsDir  = Join-Path $env:APPDATA 'WindowsMediaRefresh'
$SettingsFile = Join-Path $SettingsDir 'settings.json'

function Show-Msg([string]$Text, [string]$Icon = 'Information', [string]$Buttons = 'OK') {
    [System.Windows.Forms.MessageBox]::Show($script:Form, $Text, $AppTitle,
        [System.Windows.Forms.MessageBoxButtons]$Buttons, [System.Windows.Forms.MessageBoxIcon]$Icon)
}
if (-not (Test-Path -LiteralPath $Engine)) {
    [void][System.Windows.Forms.MessageBox]::Show("Update-WindowsMedia.ps1 was not found next to this script:`n$PSScriptRoot", $AppTitle, 'OK', 'Error')
    return
}

# ---------------------------------------------------------------------------------------------
# Settings
# ---------------------------------------------------------------------------------------------
$Settings = [ordered]@{
    WorkDir = 'C:\WinMediaRefresh'; OutputMode = 'Source'; OutputDir = ''
    Standard = $true; Pca2023 = $true; NetFx3 = $false; ResetBase = $false; Defender = $true; LastFolder = ''
}
try {
    if (Test-Path -LiteralPath $SettingsFile) {
        $saved = Get-Content -LiteralPath $SettingsFile -Raw | ConvertFrom-Json
        foreach ($p in $saved.PSObject.Properties) { if ($Settings.Contains($p.Name)) { $Settings[$p.Name] = $p.Value } }
    }
} catch { }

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
    } catch { }
}

function Find-Oscdimg {
    @("${env:ProgramFiles(x86)}\Windows Kits\10\Assessment and Deployment Kit\Deployment Tools\amd64\Oscdimg\oscdimg.exe",
      "$env:ProgramFiles\Windows Kits\10\Assessment and Deployment Kit\Deployment Tools\amd64\Oscdimg\oscdimg.exe") |
        Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
}

# ---------------------------------------------------------------------------------------------
# Form
# ---------------------------------------------------------------------------------------------
$font     = New-Object System.Drawing.Font('Segoe UI', 9)
$fontBold = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
$fontMono = New-Object System.Drawing.Font('Consolas', 9)
$grey     = [System.Drawing.Color]::DimGray

$Form = New-Object System.Windows.Forms.Form
$Form.Text = $AppTitle
$Form.Font = $font
$Form.ClientSize = New-Object System.Drawing.Size(990, 750)
$Form.MinimumSize = New-Object System.Drawing.Size(1006, 720)
$Form.StartPosition = 'CenterScreen'
$script:Form = $Form

function New-Ctl([string]$Type, [int]$X, [int]$Y, [int]$W, [int]$H, [string]$Text = '', [string]$Anchor = 'Top,Left') {
    $c = New-Object "System.Windows.Forms.$Type"
    $c.Location = New-Object System.Drawing.Point($X, $Y)
    $c.Size = New-Object System.Drawing.Size($W, $H)
    if ($Text) { $c.Text = $Text }
    $c.Anchor = [System.Windows.Forms.AnchorStyles]$Anchor
    $c
}

$lblQueue = New-Ctl Label 10 8 600 18 'ISOs to process (add them, then Check for updates, review, Start). You can also drag ISO files onto the list.'
$lv = New-Ctl ListView 10 28 760 232 '' 'Top,Left,Right'
$lv.View = 'Details'; $lv.FullRowSelect = $true; $lv.HideSelection = $false; $lv.MultiSelect = $true; $lv.AllowDrop = $true
foreach ($c in @(@('ISO', 270), @('Windows', 165), @('Build now -> after', 125), @('Updates', 105), @('Status', 90))) { [void]$lv.Columns.Add($c[0], $c[1]) }

$btnAdd    = New-Ctl Button 780 28  200 32 'Add ISO...' 'Top,Right'
$btnRemove = New-Ctl Button 780 64  200 32 'Remove selected' 'Top,Right'
$btnClear  = New-Ctl Button 780 100 200 32 'Clear list' 'Top,Right'
$btnCheck  = New-Ctl Button 780 144 200 36 '1. Check for updates' 'Top,Right'
$btnStart  = New-Ctl Button 780 184 200 36 '2. Start' 'Top,Right'
$btnCancel = New-Ctl Button 780 224 200 36 'Cancel' 'Top,Right'
$btnCheck.Font = $fontBold; $btnStart.Font = $fontBold; $btnCancel.Enabled = $false

$grpBoot = New-Ctl GroupBox 10 268 480 128 'Boot media / Secure Boot' 'Top,Left'
$chkStd  = New-Ctl CheckBox 12 22 460 20 'Standard ISO (current certificate - Microsoft Windows Production PCA 2011)'
$chk2023 = New-Ctl CheckBox 12 46 460 20 'Insert new Secure Boot certificates (Windows UEFI CA 2023 ISO)'
$lblBoot = New-Ctl Label 30 70 440 52 ("The 2023 ISO is made by Microsoft's Make2023BootableMedia.ps1 (KB5053484). It boots on PCs whose firmware " +
                                       "trusts Windows UEFI CA 2023 - required where the 2011 certificate has been revoked. Keep both ticked if unsure.")
$lblBoot.ForeColor = $grey
$grpBoot.Controls.AddRange(@($chkStd, $chk2023, $lblBoot))

$grpOpts  = New-Ctl GroupBox 500 268 480 128 'Options' 'Top,Left,Right'
$chkDef   = New-Ctl CheckBox 12 22 460 20 'Include Microsoft Defender update for installation images'
$chkNet   = New-Ctl CheckBox 12 46 460 20 'Enable .NET Framework 3.5 in every edition'
$chkReset = New-Ctl CheckBox 12 70 460 20 'Reset base (smaller image - installed updates cannot be uninstalled)'
$lblOpts  = New-Ctl Label 30 94 440 28 'Every edition, WinRE and boot image on each ISO is patched separately and kept.'
$lblOpts.ForeColor = $grey
$grpOpts.Controls.AddRange(@($chkDef, $chkNet, $chkReset, $lblOpts))

$grpDirs  = New-Ctl GroupBox 10 402 970 104 'Folders' 'Top,Left,Right'
$rbSame   = New-Ctl RadioButton 12 20 400 20 'Save new ISOs next to each source ISO'
$rbDir    = New-Ctl RadioButton 12 46 140 20 'Save new ISOs in:'
$txtOut   = New-Ctl TextBox 155 45 700 22 '' 'Top,Left,Right'
$btnOut   = New-Ctl Button 865 44 92 24 'Browse...' 'Top,Right'
$lblWork  = New-Ctl Label 12 76 140 20 'Work folder:'
$txtWork  = New-Ctl TextBox 155 73 700 22 '' 'Top,Left,Right'
$btnWork  = New-Ctl Button 865 72 92 24 'Browse...' 'Top,Right'
$grpDirs.Controls.AddRange(@($rbSame, $rbDir, $txtOut, $btnOut, $lblWork, $txtWork, $btnWork))

$tabs       = New-Ctl TabControl 10 512 970 196 '' 'Top,Bottom,Left,Right'
$tabDetails = New-Object System.Windows.Forms.TabPage; $tabDetails.Text = 'Updates found (select an ISO)'
$tabLog     = New-Object System.Windows.Forms.TabPage; $tabLog.Text = 'Log'
$txtDetails = New-Object System.Windows.Forms.TextBox
$txtLog     = New-Object System.Windows.Forms.TextBox
foreach ($t in $txtDetails, $txtLog) { $t.Multiline = $true; $t.ReadOnly = $true; $t.ScrollBars = 'Both'; $t.WordWrap = $false; $t.Dock = 'Fill'; $t.Font = $fontMono; $t.BackColor = [System.Drawing.Color]::White }
$tabDetails.Controls.Add($txtDetails); $tabLog.Controls.Add($txtLog)
$tabs.TabPages.AddRange(@($tabDetails, $tabLog))

$lblStatus   = New-Ctl Label 10 718 640 22 'Ready.' 'Bottom,Left,Right'
$btnOpenOut  = New-Ctl Button 660 714 156 28 'Open output folder' 'Bottom,Right'
$btnOpenLogs = New-Ctl Button 824 714 156 28 'Open logs folder' 'Bottom,Right'

$Form.Controls.AddRange(@($lblQueue, $lv, $btnAdd, $btnRemove, $btnClear, $btnCheck, $btnStart, $btnCancel,
                          $grpBoot, $grpOpts, $grpDirs, $tabs, $lblStatus, $btnOpenOut, $btnOpenLogs))

# apply settings
$txtWork.Text = $Settings.WorkDir
$txtOut.Text  = $Settings.OutputDir
if ($Settings.OutputMode -eq 'Folder') { $rbDir.Checked = $true } else { $rbSame.Checked = $true }
$chkStd.Checked = [bool]$Settings.Standard; $chk2023.Checked = [bool]$Settings.Pca2023
$chkNet.Checked = [bool]$Settings.NetFx3;   $chkReset.Checked = [bool]$Settings.ResetBase; $chkDef.Checked = [bool]$Settings.Defender
$txtOut.Enabled = $rbDir.Checked; $btnOut.Enabled = $rbDir.Checked

# ---------------------------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------------------------
function Add-Log([string]$Text) {
    if ($txtLog.TextLength -gt 1500000) { $txtLog.Text = $txtLog.Text.Substring($txtLog.TextLength - 1000000) }
    $txtLog.AppendText(($Text -replace "`r?`n", "`r`n"))
}
function Add-GuiLog([string]$Text) { Add-Log ("{0:HH:mm:ss}  [GUI] {1}`r`n" -f (Get-Date), $Text) }
function Quote-Arg([string]$s) { if ($s.EndsWith('\')) { $s += '.' }; '"' + $s + '"' }

function Get-WorkDir {
    $wd = $txtWork.Text.Trim().TrimEnd('\')
    if (-not $wd) { throw 'Choose a work folder.' }
    if ($wd -match '\s') { throw 'The work folder must not contain spaces (a limitation of oscdimg / Make2023BootableMedia.ps1).' }
    if ($wd -notmatch '^[A-Za-z]:\\') { throw 'The work folder must be on a local drive, e.g. C:\WinMediaRefresh.' }
    New-Item -ItemType Directory -Path (Join-Path $wd 'gui') -Force | Out-Null
    $wd
}

function Set-Row($Item) {
    $t = $Item.Tag
    $Item.SubItems[0].Text = $t.Path
    if ($t.Plan) {
        $p = $t.Plan
        $Item.SubItems[1].Text = $p.Label
        $after = if ($p.TargetUBR) { $p.TargetUBR } else { '?' }
        $Item.SubItems[2].Text = "$($p.CurrentUBR) -> $after"
        $n = @($p.Packages).Count
        $Item.SubItems[3].Text = if ($p.UpToDate) { 'none needed' } else { "$n update(s)" }
    } else { foreach ($i in 1..3) { $Item.SubItems[$i].Text = '' } }
    $Item.SubItems[4].Text = $t.Status
    $Item.ForeColor = switch -Wildcard ($t.Status) {
        'Done'        { [System.Drawing.Color]::DarkGreen }
        '*failed*'    { [System.Drawing.Color]::Firebrick }
        'Cancelled'   { [System.Drawing.Color]::DarkOrange }
        'Up to date'  { [System.Drawing.Color]::DimGray }
        default       { [System.Drawing.Color]::Black }
    }
}

function Add-IsoToQueue([string]$Path) {
    $full = [IO.Path]::GetFullPath($Path)
    if ([IO.Path]::GetExtension($full) -ne '.iso') { return }
    foreach ($it in $lv.Items) { if ($it.Tag.Path -ieq $full) { return } }
    $item = New-Object System.Windows.Forms.ListViewItem($full)
    foreach ($i in 1..4) { [void]$item.SubItems.Add('') }
    $item.Tag = @{ Id = [guid]::NewGuid().ToString('N').Substring(0, 10); Path = $full; Plan = $null; PlanFile = $null; Status = 'Not checked'; Outputs = @() }
    Set-Row $item
    [void]$lv.Items.Add($item)
    $Settings.LastFolder = Split-Path $full
}

function Show-Details {
    if ($lv.SelectedItems.Count -ne 1) { $txtDetails.Text = 'Select one ISO to see what will be applied to it.'; return }
    $t = $lv.SelectedItems[0].Tag
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("ISO:     $($t.Path)")
    [void]$sb.AppendLine("Status:  $($t.Status)")
    if (-not $t.Plan) { [void]$sb.AppendLine(''); [void]$sb.AppendLine('Not checked yet - click "1. Check for updates".') }
    else {
        $p = $t.Plan
        [void]$sb.AppendLine("Windows: $($p.Label)   build $($p.Version)   ($(@($p.Editions).Count) edition(s))")
        if ($p.UpToDate) { [void]$sb.AppendLine("Already at UBR $($p.CurrentUBR), the newest available ($($p.TargetUBR)). Nothing to do - this ISO is skipped.") }
        else {
            [void]$sb.AppendLine("Build after patching: UBR $($p.TargetUBR)   (updates from: $($p.Source), checked $(([datetime]$p.CreatedUtc).ToLocalTime().ToString('g')))")
            [void]$sb.AppendLine(''); [void]$sb.AppendLine('Updates to apply:')
            foreach ($k in @($p.Packages)) {
                $extra = if (@($k.Urls).Count -gt 1) { "  [+ $(@($k.Urls).Count - 1) checkpoint update(s), installed only where needed]" } else { '' }
                $note  = if ($k.Key -eq 'Baseline') { '  [required first on this older image]' } else { '' }
                [void]$sb.AppendLine(("  {0,-9} {1}{2}{3}" -f $k.Key, $k.Title, $note, $extra))
            }
            if (-not $chkDef.Checked) { [void]$sb.AppendLine('  (Defender update for images: off)') } else { [void]$sb.AppendLine('  Defender  Microsoft Defender update for OS installation images (latest at run time)') }
        }
        [void]$sb.AppendLine(''); [void]$sb.AppendLine('Editions (each patched separately, all kept):')
        foreach ($e in @($p.Editions)) { [void]$sb.AppendLine("  $($e.Index). $($e.Name)") }
    }
    if (@($t.Outputs).Count) { [void]$sb.AppendLine(''); [void]$sb.AppendLine('Created:'); foreach ($o in $t.Outputs) { [void]$sb.AppendLine("  $o") } }
    $txtDetails.Text = $sb.ToString()
}

# ---------------------------------------------------------------------------------------------
# Background jobs: one engine process at a time, output read live from its -UiLog file
# ---------------------------------------------------------------------------------------------
$script:Job = $null
$script:Pending = New-Object System.Collections.Queue
$script:CancelRequested = $false

function Set-Busy([bool]$Busy) {
    foreach ($c in $btnAdd, $btnRemove, $btnClear, $btnCheck, $btnStart, $grpBoot, $grpOpts, $grpDirs) { $c.Enabled = -not $Busy }
    $btnCancel.Enabled = $Busy
    $lv.AllowDrop = -not $Busy
}

function Start-EngineJob([string]$Kind, $Item) {
    $wd = Get-WorkDir
    $t = $Item.Tag
    $guiDir = Join-Path $wd 'gui'
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $ui  = Join-Path $guiDir "$Kind-$stamp-$($t.Id).log"
    $err = Join-Path $guiDir "$Kind-$stamp-$($t.Id).err.txt"
    if (-not $t.PlanFile) { $t.PlanFile = Join-Path $guiDir "plan-$($t.Id).json" }
    New-Item -ItemType File -Path $ui -Force | Out-Null

    $a = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Quote-Arg $Engine), '-SourceIso', (Quote-Arg $t.Path), '-WorkDir', (Quote-Arg $wd), '-UiLog', (Quote-Arg $ui))
    switch ($Kind) {
        'Plan'    { if (Test-Path -LiteralPath $t.PlanFile) { Remove-Item -LiteralPath $t.PlanFile -Force }
                    $a += '-PlanOnly', '-PlanPath', (Quote-Arg $t.PlanFile); $t.Status = 'Checking...' }
        'Run'     { $bm = if ($chkStd.Checked -and $chk2023.Checked) { 'Both' } elseif ($chk2023.Checked) { 'PCA2023' } else { 'PCA2011' }
                    $a += '-PlanPath', (Quote-Arg $t.PlanFile), '-BootMedia', $bm
                    if ($chkNet.Checked)   { $a += '-EnableNetFx3' }
                    if ($chkReset.Checked) { $a += '-ResetBase' }
                    if (-not $chkDef.Checked) { $a += '-SkipDefender' }
                    if ($rbDir.Checked)    { $a += '-OutputDir', (Quote-Arg $txtOut.Text.Trim()) }
                    $t.Status = 'Running...'; $t.Outputs = @() }
        'Cleanup' { $a += '-CleanupOnly'; $t.Status = 'Cleaning up...' }
    }
    Set-Row $Item
    Add-GuiLog "$Kind - $($t.Path)"
    $ps = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
    try   { $p = Start-Process -FilePath $ps -ArgumentList ($a -join ' ') -WindowStyle Hidden -RedirectStandardError $err -PassThru }
    catch { $p = Start-Process -FilePath $ps -ArgumentList ($a -join ' ') -WindowStyle Minimized -PassThru }
    $null = $p.Handle    # keeps ExitCode available after exit
    $script:Job = @{ Kind = $Kind; Item = $Item; Proc = $p; UiLog = $ui; ErrFile = $err; Pos = 0L }
    $lblStatus.Text = "$Kind`: $([IO.Path]::GetFileName($t.Path))"
}

function Read-JobLog {
    $j = $script:Job
    if (-not $j -or -not (Test-Path -LiteralPath $j.UiLog)) { return }
    try {
        $fs = New-Object IO.FileStream($j.UiLog, 'Open', 'Read', 'ReadWrite')
        try {
            if ($fs.Length -gt $j.Pos) {
                $fs.Seek($j.Pos, 'Begin') | Out-Null
                $buf = New-Object byte[] ($fs.Length - $j.Pos)
                $n = $fs.Read($buf, 0, $buf.Length)
                $j.Pos += $n
                $text = [Text.Encoding]::UTF8.GetString($buf, 0, $n)
                Add-Log $text
                foreach ($m in [regex]::Matches($text, '(?m)^OUTPUT: (.+?)\s*$')) { $j.Item.Tag.Outputs += $m.Groups[1].Value }
            }
        } finally { $fs.Dispose() }
    } catch { }
}

function Complete-Job {
    $j = $script:Job
    Read-JobLog
    $code = $j.Proc.ExitCode
    $errText = ''
    if (Test-Path -LiteralPath $j.ErrFile) { $errText = (Get-Content -LiteralPath $j.ErrFile -Raw -ErrorAction SilentlyContinue) }
    $t = $j.Item.Tag
    $script:Job = $null

    if ($script:CancelRequested -and $j.Kind -ne 'Cleanup') {
        $t.Status = 'Cancelled'; Set-Row $j.Item
        Add-GuiLog 'Cancelled - discarding anything left mounted...'
        try { Start-EngineJob 'Cleanup' $j.Item; return }
        catch { Add-GuiLog "Cleanup could not start: $($_.Exception.Message)"; $script:CancelRequested = $false; $script:Pending.Clear() }
    }
    try {
        switch ($j.Kind) {
            'Plan' {
                if ($code -eq 0 -and (Test-Path -LiteralPath $t.PlanFile)) {
                    $t.Plan = Get-Content -LiteralPath $t.PlanFile -Raw | ConvertFrom-Json
                    $t.Status = if ($t.Plan.UpToDate) { 'Up to date' } else { 'Ready' }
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
        try { Set-Row $j.Item } catch { }
        if ($lv.SelectedItems.Count -eq 1 -and $lv.SelectedItems[0] -eq $j.Item) { Show-Details }
        Start-NextJob
    }
}

function Start-NextJob {
    while ($script:Pending.Count -gt 0) {
        $next = $script:Pending.Dequeue()
        if ($lv.Items.Contains($next.Item)) {
            try { Start-EngineJob $next.Kind $next.Item; return }
            catch { $next.Item.Tag.Status = 'Failed'; Set-Row $next.Item; Add-GuiLog "Could not start: $($_.Exception.Message)" }
        }
    }
    Set-Busy $false
    $done = @($lv.Items | Where-Object { $_.Tag.Status -eq 'Done' }).Count
    $lblStatus.Text = "Idle. $done ISO(s) done."
    Add-GuiLog 'Queue finished.'
    Show-Details
}

function Stop-CurrentJob {
    if (-not $script:Job) { return }
    $script:CancelRequested = $true
    $script:Pending.Clear()
    try { & "$env:SystemRoot\System32\taskkill.exe" /PID $script:Job.Proc.Id /T /F | Out-Null } catch { }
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

# ---------------------------------------------------------------------------------------------
# Events
# ---------------------------------------------------------------------------------------------
function Invoke-Safe([scriptblock]$Action) {
    try { & $Action } catch { [void](Show-Msg $_.Exception.Message 'Error') }
}

$rbDir.Add_CheckedChanged({ $txtOut.Enabled = $rbDir.Checked; $btnOut.Enabled = $rbDir.Checked })
$lv.Add_SelectedIndexChanged({ Show-Details })
$chkDef.Add_CheckedChanged({ Show-Details })

$btnAdd.Add_Click({ Invoke-Safe {
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Filter = 'ISO images (*.iso)|*.iso'; $dlg.Multiselect = $true; $dlg.Title = 'Add Windows ISO(s)'
    if ($Settings.LastFolder -and (Test-Path -LiteralPath $Settings.LastFolder)) { $dlg.InitialDirectory = $Settings.LastFolder }
    if ($dlg.ShowDialog($Form) -eq 'OK') { foreach ($f in $dlg.FileNames) { Add-IsoToQueue $f } }
} })
$lv.Add_DragEnter({ if ($_.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) { $_.Effect = 'Copy' } })
$lv.Add_DragDrop({
    $dropped = @($_.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop))
    Invoke-Safe { foreach ($f in $dropped) { Add-IsoToQueue $f } }
})
$btnRemove.Add_Click({ foreach ($it in @($lv.SelectedItems)) { $lv.Items.Remove($it) }; Show-Details })
$btnClear.Add_Click({ $lv.Items.Clear(); Show-Details })

$btnOut.Add_Click({
    $d = New-Object System.Windows.Forms.FolderBrowserDialog; $d.Description = 'Folder for the new ISOs'
    if ($d.ShowDialog($Form) -eq 'OK') { $txtOut.Text = $d.SelectedPath }
})
$btnWork.Add_Click({
    $d = New-Object System.Windows.Forms.FolderBrowserDialog; $d.Description = 'Work folder (local NTFS drive, no spaces, ~60 GB free)'
    if ($d.ShowDialog($Form) -eq 'OK') { $txtWork.Text = $d.SelectedPath }
})

$btnCheck.Add_Click({ Invoke-Safe {
    if ($lv.Items.Count -eq 0) { [void](Show-Msg 'Add at least one ISO first.'); return }
    $null = Get-WorkDir
    $targets = @($lv.Items | Where-Object { -not $_.Tag.Plan })
    if ($targets.Count -eq 0) { $targets = @($lv.Items) }     # everything checked already: refresh all
    $script:Pending.Clear()
    foreach ($it in $targets) { $script:Pending.Enqueue(@{ Kind = 'Plan'; Item = $it }) }
    Save-Settings
    Set-Busy $true
    $tabs.SelectedTab = $tabLog
    Start-NextJob
} })

$btnStart.Add_Click({ Invoke-Safe {
    if ($lv.Items.Count -eq 0) { [void](Show-Msg 'Add at least one ISO first.'); return }
    $unchecked = @($lv.Items | Where-Object { -not $_.Tag.Plan })
    if ($unchecked.Count) { [void](Show-Msg "$($unchecked.Count) ISO(s) haven't been checked yet. Click '1. Check for updates' and review the list first." 'Warning'); return }
    if (-not $chkStd.Checked -and -not $chk2023.Checked) { [void](Show-Msg 'Tick at least one boot media type (standard and/or new Secure Boot certificates).' 'Warning'); return }
    if ($rbDir.Checked -and -not $txtOut.Text.Trim()) { [void](Show-Msg 'Choose the output folder.' 'Warning'); return }
    if (-not (Find-Oscdimg)) {
        [void](Show-Msg ("The Windows ADK 'Deployment Tools' feature is needed to build ISOs (oscdimg.exe) and wasn't found.`n`n" +
                         "Install it from https://aka.ms/adk or run:`n  winget install --id Microsoft.WindowsADK`nthen click Start again.") 'Warning')
        return
    }
    $wd = Get-WorkDir
    $ready = @($lv.Items | Where-Object { $_.Tag.Status -in 'Ready', 'Failed', 'Cancelled' -and $_.Tag.Plan -and -not $_.Tag.Plan.UpToDate })
    if ($ready.Count -eq 0) { [void](Show-Msg 'Nothing to do - every ISO is either up to date or already done.'); return }

    $need = if ($chk2023.Checked) { 60 } else { 45 }
    $free = [math]::Floor((Get-PSDrive ($wd.Substring(0, 1))).Free / 1GB)
    $what = @()
    if ($chkStd.Checked)  { $what += 'standard ISO' }
    if ($chk2023.Checked) { $what += 'new Secure Boot certificate (UEFI CA 2023) ISO' }
    $msg = "Patch $($ready.Count) ISO(s), one after another?`n`n" +
           (($ready | ForEach-Object { "  - $([IO.Path]::GetFileName($_.Tag.Path))  ($($_.Tag.Plan.Label), $(@($_.Tag.Plan.Packages).Count) updates)" }) -join "`n") +
           "`n`nOutput for each: $($what -join ' + ')`nWork folder: $wd  ($free GB free, about $need GB needed)`n`n" +
           "Server ISOs take about 1.5-3 hours each, Windows 11 ISOs 4-8 hours. You can cancel at any time."
    if ($free -lt $need) { [void](Show-Msg "Only $free GB free on the work folder's drive - about $need GB is needed." 'Warning'); return }
    if ((Show-Msg $msg 'Question' 'YesNo') -ne 'Yes') { return }

    Save-Settings
    $script:Pending.Clear()
    foreach ($it in $ready) { $script:Pending.Enqueue(@{ Kind = 'Run'; Item = $it }) }
    Set-Busy $true
    $tabs.SelectedTab = $tabLog
    Start-NextJob
} })

$btnCancel.Add_Click({
    if ((Show-Msg 'Stop the current job? Work in progress on that ISO is discarded (the original ISO is never changed).' 'Warning' 'YesNo') -eq 'Yes') { Stop-CurrentJob }
})

$btnOpenOut.Add_Click({ Invoke-Safe {
    $dir = $null
    if ($lv.SelectedItems.Count -eq 1) {
        $t = $lv.SelectedItems[0].Tag
        if (@($t.Outputs).Count) { $dir = Split-Path $t.Outputs[0] } elseif ($rbSame.Checked) { $dir = Split-Path $t.Path }
    }
    if (-not $dir -and $rbDir.Checked) { $dir = $txtOut.Text.Trim() }
    if (-not $dir -and $lv.Items.Count) { $dir = Split-Path $lv.Items[0].Tag.Path }
    if ($dir -and (Test-Path -LiteralPath $dir)) { Start-Process explorer.exe -ArgumentList (Quote-Arg $dir) } else { [void](Show-Msg 'No output folder yet.') }
} })
$btnOpenLogs.Add_Click({ Invoke-Safe {
    $d = Join-Path (Get-WorkDir) 'logs'; New-Item -ItemType Directory -Path $d -Force | Out-Null
    Start-Process explorer.exe -ArgumentList (Quote-Arg $d)
} })

$Form.Add_FormClosing({
    if ($script:Job) {
        if ((Show-Msg 'A job is still running. Stop it and close? Work in progress is discarded.' 'Warning' 'YesNo') -ne 'Yes') { $_.Cancel = $true; return }
        $item = $script:Job.Item
        Stop-CurrentJob
        try {   # clean up mounts in the background after the window closes
            $wd = Get-WorkDir
            Start-Process -FilePath "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" -WindowStyle Hidden -ArgumentList (
                "-NoProfile -ExecutionPolicy Bypass -File $(Quote-Arg $Engine) -SourceIso $(Quote-Arg $item.Tag.Path) -WorkDir $(Quote-Arg $wd) -CleanupOnly")
        } catch { }
    }
    $timer.Stop()
    Save-Settings
})

# ---------------------------------------------------------------------------------------------
$Form.Add_Shown({
    Show-Details
    Add-GuiLog "Engine: $Engine"
    if (-not (Find-Oscdimg)) { Add-GuiLog "Windows ADK Deployment Tools (oscdimg.exe) not found - install it before clicking Start (winget install --id Microsoft.WindowsADK)." }
    $b = [Environment]::OSVersion.Version.Build
    if ($b -lt 26100) { Add-GuiLog "This PC is build $b - Server 2022 ISOs work; Server 2025 / Windows 11 ISOs need Windows 11 24H2 or newer." }
    $Form.Activate()
})
$timer.Start()
[void]$Form.ShowDialog()
$timer.Dispose(); $Form.Dispose()
