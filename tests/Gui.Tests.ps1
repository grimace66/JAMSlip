# Tests the GUI's non-visual logic (argument building, readiness, detail text) with stand-in controls.
$ErrorActionPreference = 'Stop'
$File = Join-Path $PSScriptRoot '..' 'JAMSlip-gui.ps1'
. $File
$ast = [System.Management.Automation.Language.Parser]::ParseFile($File, [ref]$null, [ref]$null)
foreach ($n in 'Get-EditionCount','Test-RemovesEditions','Test-NeedsRun','Update-ReadyStatus','Get-EngineArgument','Get-DetailText','Get-ErrorSummary') {
    . ([scriptblock]::Create(($ast.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $args[0].Name -eq $n }, $true) | Select-Object -First 1).Extent.Text))
}
$fail = 0; function Assert($c, $m) { if ($c) { "  PASS $m" } else { "  FAIL $m"; $script:fail++ } }
$SelfPath = 'C:\Tools\JAMSlip\JAMSlip-gui.ps1'
$chkStd = [pscustomobject]@{ Checked = $true }; $chk2023 = [pscustomobject]@{ Checked = $true }; $chkNet = [pscustomobject]@{ Checked = $false }
$chkReset = [pscustomobject]@{ Checked = $false }; $chkDef = [pscustomobject]@{ Checked = $true }
$rbDir = [pscustomobject]@{ Checked = $false }; $txtOut = [pscustomobject]@{ Text = '' }
$plan = Get-Content (Join-Path $PSScriptRoot 'plan-sample.json') -Raw | ConvertFrom-Json
$tag = @{ Path = 'D:\ISO\Server 2022 x64 [X22-74290].ISO'; Plan = $plan; PlanFile = 'C:\WinMediaRefresh\gui\plan-abc.json'; Keep = @(1,2,3,4); Status = 'Ready' }

"== readiness"
Assert (Test-NeedsRun $tag) 'out-of-date ISO needs a run'
$plan.UpToDate = $true; $tag.Status = 'Ready'; Update-ReadyStatus $tag
Assert ($tag.Status -eq 'Up to date' -and -not (Test-NeedsRun $tag)) 'current ISO with all editions: Up to date, skipped'
$tag.Keep = @(2,4); Update-ReadyStatus $tag
Assert ($tag.Status -eq 'Ready (remove only)' -and (Test-NeedsRun $tag)) 'current ISO with editions unticked: remove-only run'
$tag.Status = 'Running...'; Update-ReadyStatus $tag
Assert ($tag.Status -eq 'Running...') 'busy status is never overwritten'
$plan.UpToDate = $false; $tag.Status = 'Ready'

"== engine arguments"
$a = Get-EngineArgument -Kind 'Run' -Tag $tag -WorkDir 'C:\WinMediaRefresh' -UiLog 'C:\WinMediaRefresh\gui\Run-1.log'
Assert ($a -match '-SourceIso "D:\\ISO\\Server 2022 x64 \[X22-74290\]\.ISO"') 'ISO path quoted as one argument'
Assert ($a -match '-KeepEditions 2,4' -and $a -match '-BootMedia Both' -and $a -notmatch 'SkipDefender') 'KeepEditions, BootMedia, Defender on'
$tag.Keep = @(4,3,2,1); $a = Get-EngineArgument -Kind 'Run' -Tag $tag -WorkDir 'C:\WinMediaRefresh' -UiLog 'x.log'
Assert ($a -notmatch 'KeepEditions') 'no -KeepEditions when every edition is kept'
$chkStd.Checked = $false; $chkDef.Checked = $false; $rbDir.Checked = $true; $txtOut.Text = 'D:\ISO out\'
$a = Get-EngineArgument -Kind 'Run' -Tag $tag -WorkDir 'C:\WinMediaRefresh' -UiLog 'x.log'
Assert ($a -match '-BootMedia PCA2023' -and $a -match '-SkipDefender' -and $a -match '-OutputDir "D:\\ISO out\\\\"') 'PCA2023 only, Defender off, output folder quoted (trailing \ doubled)'
$a = Get-EngineArgument -Kind 'Plan' -Tag $tag -WorkDir 'C:\WinMediaRefresh' -UiLog 'x.log'
Assert ($a -match '-PlanOnly -PlanPath C:\\WinMediaRefresh\\gui\\plan-abc\.json' -and $a -match '-NonInteractive') 'plan job arguments'
$tag.Path = 'C:\evil" -Command "calc.iso'
Assert ($(try { Get-EngineArgument -Kind 'Plan' -Tag $tag -WorkDir 'C:\W' -UiLog 'x'; $false } catch { $true })) 'path with a double quote is refused'
$tag.Path = 'C:\x.iso'

"== ADK job"
$a = Get-EngineArgument -Kind 'AdkInstall' -Tag $null -WorkDir 'C:\JAMSlip' -UiLog 'C:\JAMSlip\gui\a.log'
Assert ($a -eq '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File C:\Tools\JAMSlip\JAMSlip-gui.ps1 -WorkDir C:\JAMSlip -UiLog C:\JAMSlip\gui\a.log -InstallAdk') "ADK job runs this file with -InstallAdk: $a"
"== detail text"
$tag.Keep = @(2,4)
$d = Get-DetailText $tag
Assert ($d -match 'keeping 2 of 4' -and $d -match 'removing: Windows Server 2022 Standard, Windows Server 2022 Datacenter$' -or $d -match 'removing: Windows Server 2022 Standard, Windows Server 2022 Datacenter\r?\n') 'detail text names the removed editions'
Assert ($d -match 'KB5134140') 'detail text lists the cumulative update'
"== failure reason"
$err = "Unsupported Windows client build 22000: Windows 11, version 21H2 isn't supported.`r`nAt C:\Users\x\Downloads\JAMSlip-gui.ps1:470 char:19`r`n+ ...   default { throw `"Unsupported ...`"`r`n+                 ~~~~~~~~`r`n    + CategoryInfo          : OperationStopped: (:) [], RuntimeException`r`n    + FullyQualifiedErrorId : Unsupported`r`n"
Assert ((Get-ErrorSummary $err) -eq "Unsupported Windows client build 22000: Windows 11, version 21H2 isn't supported.") 'error record reduced to its message'
Assert ((Get-ErrorSummary "C:\Tools\JAMSlip\JAMSlip-gui.ps1 : Only x64 media is supported.`r`n    + CategoryInfo : NotSpecified") -eq 'Only x64 media is supported.') 'script-name prefix removed'
Assert ((Get-ErrorSummary '') -eq '' -and (Get-ErrorSummary "`r`n  `r`n") -eq '') 'empty error text gives an empty reason'
$failed = @{ Path = 'D:\ISO\Win11_21H2.iso'; Plan = $null; Keep = @(); Status = 'Check failed'; Error = 'Windows 11, version 21H2 is not supported.' }
$d = Get-DetailText $failed
Assert ($d -match 'Problem:  Windows 11, version 21H2 is not supported\.' -and $d -notmatch 'Not checked yet') 'failed check shows its reason instead of "Not checked yet"'
$failed.Error = $null
Assert ((Get-DetailText $failed) -match 'Not checked yet') 'no reason: "Not checked yet" hint'
"== end-of-servicing notice"
$tag.Plan | Add-Member -NotePropertyName Notice -NotePropertyValue 'Windows 11, version 22H2 reached end of servicing.' -Force
Assert ((Get-DetailText $tag) -match 'NOTE: Windows 11, version 22H2 reached end of servicing\.') 'plan notice shown in the details'
"$fail failure(s)"
