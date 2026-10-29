# Changelog

## v4.0 - 2026-10-29: JAMSlip (single file)
- **One file:** `JAMSlip-gui.ps1` now contains the engine, the shared helpers and the GUI. With no parameters it opens the GUI (and elevates itself); with `-SourceIso` it runs from the command line. The GUI runs the same file as a hidden child process for each job.
- **ADK check on startup:** if `oscdimg.exe` is missing, JAMSlip asks to install the full Windows ADK. It uses `winget install --id Microsoft.WindowsADK --exact --silent` when winget is available. Otherwise it downloads Microsoft's `adksetup.exe`, checks its Microsoft signature, and runs it with `/quiet`. If the ADK is installed without Deployment Tools, JAMSlip explains how to add them.
- **Embedded Make2023 script:** Microsoft's `Make2023BootableMedia.ps1` v1.4 is embedded byte-for-byte as published, with its Microsoft signature intact. It's the fallback when the latest copy can't be downloaded, and its SHA-256 and signature are checked before use.
- **Built-in user guide:** the Help button replaces the separate README files.
- **Retired files:** the per-OS launchers (replaced by `-ExpectedOs`), the `.cmd` and the separate module and README files.
- **Renamed:** settings move to `%APPDATA%\JAMSlip` (migrated from the previous location). The default work folder is `C:\JAMSlip`.

## v3.0 - 2026-10-29: Edition removal and code review
- **Edition picker:** on the GUI's Selected ISO tab, tick an edition to patch and keep it, or untick it to remove it from the new ISO. An ISO that's already current can be rebuilt just to remove editions. On the command line: `-KeepEditions`.
- **Security:**
  - **Work folder:** locked to Administrators and SYSTEM, with a marker file. Contents are re-owned and reset at each run, and junctions or symbolic links are refused.
  - **Downloads:** HTTPS from a Microsoft host allowlist only.
  - **Update packages:** each is checked against the catalog's SHA-1 checksum and for a Microsoft Authenticode signature.
  - **Executed scripts:** must carry a valid Microsoft signature.
  - **Child-process arguments:** go through one quoting helper that rejects embedded quotes.
- **Fixes:**
  - **Certificate check:** the PCA2023 check now reads the boot file's own embedded signature. Before, it could report a Windows catalog signer instead.
  - **ISO tool output:** oscdimg's progress no longer floods the error stream.
  - **Server 2022 target build:** it's now read from the KB article, so "Up to date" detection works for Server 2022 too.
  - **Log size:** DISM log level is set to Warnings; detailed logs had reached several GB per run.
  - **Disk space:** the ~15 GB working copy is deleted after a successful run.
- **Structure:** the engine is reorganized into documented sections, shared code moves into a module, and `Update-WS2022Media.ps1` becomes a launcher.
- **Built-in package list:** updated to the October 26 out-of-band updates: KB5134140 (Server 2022), KB5134137 (Server 2025), KB5134133 (Windows 11).

## v2.1 - 2026-10-26: GUI
- **GUI:** queue several ISOs and check the catalog for each. Review exactly which updates will be applied before anything is patched; ISOs that are already current are skipped. Includes a live log, Cancel with automatic cleanup, the boot-media / Secure Boot 2023 choice, and saved settings.
- **Engine support for the GUI:** new `-PlanOnly` / `-PlanPath`, `-UiLog`, `-CleanupOnly` and `-OutputDir` options. Output ISOs get " (2)", " (3)" … instead of overwriting.

## v2.0 - 2026-10-26: Multi-OS engine and Windows UEFI CA 2023 boot media
- **Shared engine:** `Update-WindowsMedia.ps1` detects Windows Server 2022, Server 2025 or Windows 11 24H2/25H2/26H2 from the ISO.
- **Checkpoint updates:** support for checkpoint cumulative updates (KB5043080).
- **`install.esd`:** converted to `install.wim` so DISM can service it.
- **2023 boot ISO:** optional "- PCA2023" ISO built with Microsoft's `Make2023BootableMedia.ps1` (KB5053484).
- **Launchers:** `Update-WS2022Media-PCA2023.ps1`, `Update-WS2025Media.ps1` and `Update-Win11Media.ps1`.

## v1.1 - 2026-10-26: Fix
- **Relative paths:** a relative `-SourceIso` path now works. ISO, work and output paths are resolved to absolute paths first, because `Mount-DiskImage` needs one. An existing output ISO is never overwritten.

## v1.0 - 2026-10-25: Original
- **`Update-WS2022Media.ps1`:** slipstreams the latest updates into every Windows Server 2022 edition on the ISO, plus WinRE and boot.wim, following Microsoft's Dynamic Update media guidance. RTM media gets the KB5030216 baseline first. Also applies the Defender update for images and rebuilds the ISO with oscdimg.
