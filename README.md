# JAMSlip

Slipstreams the newest updates into **Windows Server 2022**, **Windows Server 2025** and **Windows 11 (22H2 / 23H2 / 24H2 / 25H2 / 26H2)** installation ISOs. You can remove editions you don't need, and it can build an extra ISO that boots with the new Secure Boot certificate (**Windows UEFI CA 2023**).

Everything is in one PowerShell file: [`JAMSlip-gui.ps1`](JAMSlip-gui.ps1).

## Quick start

1. Right-click `JAMSlip-gui.ps1` and choose **Run with PowerShell**, then approve the administrator prompt.
   *Or, from PowerShell:* `powershell -ExecutionPolicy Bypass -File .\JAMSlip-gui.ps1`
2. On first start JAMSlip checks for the **Windows Assessment and Deployment Kit** (ADK), which provides `oscdimg.exe` for building ISOs. If it's missing, JAMSlip offers to install it (winget package `Microsoft.WindowsADK`).
3. **Add ISO…** → **1. Check for updates** → on the **Selected ISO** tab, tick the editions to keep (untick to remove) and review the updates → **2. Start**.

The **Help** button in the GUI has the full user guide. For every command-line option, run `Get-Help .\JAMSlip-gui.ps1 -Full`.

```powershell
# command line (elevated PowerShell)
.\JAMSlip-gui.ps1 -SourceIso D:\ISO\Server2022.iso
.\JAMSlip-gui.ps1 -SourceIso D:\ISO\Win11_25H2.iso -KeepEditions 6 -BootMedia PCA2023 -ExpectedOs Win11
```

## What it does

Each run follows Microsoft Learn's [Update Windows installation media with Dynamic Update](https://learn.microsoft.com/windows/deployment/update/media-dynamic-update):

| Image | Steps |
|---|---|
| WinRE (inside each edition) | cumulative update (with servicing stack) → Safe OS Dynamic Update → cleanup |
| Each kept edition | cumulative update → cleanup → [.NET 3.5] → .NET cumulative update |
| boot.wim (WinPE + Setup) | cumulative update → cleanup |
| Media | Setup Dynamic Update; setup.exe/setuphost.exe, boot manager and boot.stl copied from the serviced WinPE |
| Then | Defender update for OS images, a clean install.wim with only the kept editions, the ISO(s) |

It also handles a few cases automatically:
- **Server 2022 RTM:** original-release media first gets KB5030216, which current updates need when installed offline.
- **Checkpoint updates:** Server 2025 and Windows 11 24H2+ checkpoint cumulative updates (KB5043080) are installed only where an image needs them.
- **Windows 11 22H2 / 23H2:** both versions share one servicing branch, which reached end of servicing on November 10, 2026. Their ISOs get the branch's final updates (the "version 23H2" packages from November 2026), and JAMSlip warns that no newer updates will come. A 22H2 ISO stays 22H2. For new installs, prefer 25H2 or later media.
- **`install.esd`:** media in this format is converted to `install.wim`, keeping only the editions you chose.
- **Up to date:** an ISO that's already current is skipped, unless you remove editions; then it's rebuilt without them and no updates are applied.

**Output:** a standard ISO (boot manager signed with the 2011 certificate, "Microsoft Windows Production PCA 2011") and/or a `- PCA2023` ISO built with Microsoft's [`Make2023BootableMedia.ps1`](https://support.microsoft.com/help/5053484) (KB5053484), whose boot manager is signed with Windows UEFI CA 2023. Microsoft's script is embedded in JAMSlip; see [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md). The original ISO is never changed, and existing output ISOs are never overwritten.

## Security

JAMSlip runs as administrator and installs or executes downloaded files, so:

- **Locked work folder:** it's limited to Administrators and SYSTEM (Users can only read). Its contents are re-owned and reset at each run, and a run stops if it finds a junction or symbolic link inside.
- **Microsoft-only downloads:** files come only over HTTPS from Microsoft hosts (`*.windowsupdate.com`, `*.microsoft.com`).
- **Verified update packages:** every package must match the SHA-1 checksum the Microsoft Update Catalog publishes and carry a valid Microsoft Authenticode signature.
- **Signed scripts and installers:** `Make2023BootableMedia.ps1`, the Defender kit script and `adksetup.exe` each need a valid Microsoft signature, checked on the copy that actually runs.
- **Reviewed plan:** the GUI shows a fixed list of exact files and URLs, and a run applies only that list.
- **Safe arguments:** values passed to child processes go through one quoting helper that rejects embedded quotes.

Keep `JAMSlip-gui.ps1` in a folder only you or administrators can write to (for example `C:\Tools\JAMSlip`): anyone who can edit it can run code as administrator the next time you use it.

## Requirements

- **Host:** Windows 11 24H2 or newer, or Windows Server 2025. A Windows 11 22H2 or newer host can patch Windows 11 22H2/23H2 media; any Windows 11 host can patch Server 2022 media.
- **PowerShell:** Windows PowerShell 5.1.
- **ADK:** the Windows ADK (offered on first start).
- **Disk:** about 60 GB free in the work folder (45 GB for one ISO).

## Versions

The full history is in the commits. Each version is tagged; see [CHANGELOG.md](CHANGELOG.md) for details.

| Tag | Date | What changed |
|---|---|---|
| `v1.0` | 2026-10-25 | Original `Update-WS2022Media.ps1`: patches every Server 2022 edition |
| `v1.1` | 2026-10-26 | Fix: relative `-SourceIso` paths (Mount-DiskImage needs an absolute path) |
| `v2.0` | 2026-10-26 | Multi-OS engine (Server 2022/2025, Windows 11), checkpoint updates, Make2023 2023-boot ISO, per-OS launchers |
| `v2.1` | 2026-10-26 | Windows Forms GUI with ISO queue and a review step |
| `v3.0` | 2026-10-29 | Edition removal; code review: work-folder lockdown, signature checks, PE signer check, quieter logs |
| `v4.0` | 2026-10-29 | **JAMSlip**: single file, ADK check and installer on startup, embedded Microsoft-signed Make2023 |
| `v4.1` | 2026-12-17 | Windows 11 22H2/23H2 media (final updates, end-of-servicing warning); responsive, DPI-aware GUI |
| `v4.1.1` | 2026-12-17 | Fix: the editions found by a check are shown in the edition picker |

## Tests

[`tests/`](tests) contains simulation tests for PowerShell 7. Every Windows-only command (DISM, image mounting, downloads, oscdimg) is replaced by a stand-in, so the tests never touch real images:

```powershell
pwsh -File tests/Engine.Tests.ps1    # 79 checks: plan, edition removal, remove-only, Windows 11 ESD, Windows 11 22H2/23H2, cleanup, failures, ADK install, catalog lookup, OS detection
pwsh -File tests/Gui.Tests.ps1       # 19 checks: GUI readiness rules, child-process arguments, failure reasons and notices
pwsh -File tests/Common.Tests.ps1    # argument quoting, junction detection, work-folder validation
```

## License

No license: all rights reserved. Microsoft's embedded `Make2023BootableMedia.ps1` is under its own BSD-2-Clause-Patent license ([THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md)).
