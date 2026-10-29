$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..' 'JAMSlip-gui.ps1')
$fail = 0
function Assert($c, $m) { if ($c) { "  PASS $m" } else { "  FAIL $m"; $script:fail++ } }
function Throws([scriptblock]$s) { try { & $s; $false } catch { $true } }
$D = Join-Path ([IO.Path]::GetTempPath()) 'jamslip-common-tests'
Remove-Item $D -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory "$D/tree/a/b", "$D/clean/x/y" -Force | Out-Null
New-Item -ItemType File "$D/clean/x/y/f" -Force | Out-Null
New-Item -ItemType SymbolicLink -Path "$D/tree/a/link" -Target "$D/clean" | Out-Null   # needs admin or Developer Mode on Windows
"== quoting"
Assert ((ConvertTo-ProcessArgument 'C:\WinMediaRefresh') -eq 'C:\WinMediaRefresh') 'plain path left unquoted'
Assert ((ConvertTo-ProcessArgument 'C:\a b\c.iso') -eq '"C:\a b\c.iso"') 'path with space quoted'
Assert ((ConvertTo-ProcessArgument 'C:\a b\') -eq '"C:\a b\\"') 'trailing backslash doubled inside quotes'
Assert ((ConvertTo-ProcessArgument '') -eq '""') 'empty argument becomes ""'
Assert (Throws { ConvertTo-ProcessArgument 'x" -Evil "y' }) 'embedded double quote rejected'
Assert ((Join-ProcessArgument @('-File','C:\x y\e.ps1','-SourceIso','D:\Server [X22].iso')) -eq '-File "C:\x y\e.ps1" -SourceIso "D:\Server [X22].iso"') 'argument list joined'
"== reparse points"
Assert ((Find-ReparsePoint "$D/tree") -like '*link') 'symlink found'
Assert ($null -eq (Find-ReparsePoint "$D/clean")) 'clean tree has none'
"== work folder validation (fails before any ACL change)"
foreach ($bad in 'C:\', 'C:\Win Media', 'C:\a[1]', 'relative\path', '\\server\share\x') {
    Assert (Throws { Initialize-WorkDirectory -Path $bad }) "rejects '$bad'"
}
"$fail failure(s)"
