Windows media refresh (Server 2022 / Server 2025 / Windows 11)
=============================================================

EASIEST: THE GUI
  Double-click "Start Windows Media Refresh.cmd" (Windows asks for administrator rights).
    1. Add ISO...           add one or more ISOs (or drag them onto the list). Mix OSes freely.
    2. Check for updates    for each ISO: detects the OS, build and editions, then looks up the
                            newest updates it needs on the Microsoft Update Catalog.
    3. Review               click an ISO to see exactly which KBs will be applied (and the editions).
                            ISOs that are already current show "Up to date" and are skipped.
    4. Start                patches the ISOs one after another, using exactly the reviewed list.
                            Live progress is on the Log tab. Cancel discards work in progress and
                            cleans up mounted images; the original ISOs are never changed.
  Boot media / Secure Boot:
    [x] Standard ISO                      boot manager signed with the current certificate (PCA 2011)
    [x] Insert new Secure Boot certificates  an extra "- PCA2023" ISO made by Microsoft's
                                          Make2023BootableMedia.ps1 (Windows UEFI CA 2023 signed)
    Tick one or both. This changes only the boot files on the ISO - not the firmware of the PCs you
    install on.
  Options: Defender update for images (on), .NET 3.5 (off), Reset base (off), output folder (next to
  each ISO, or one folder you choose), work folder (default C:\WinMediaRefresh). Settings are
  remembered in %APPDATA%\WindowsMediaRefresh.
  New ISOs are never overwritten: if a name exists, " (2)", " (3)" ... is added.

Files (keep them together in one folder)
  Start Windows Media Refresh.cmd   double-click to open the GUI
  WindowsMediaRefresh-GUI.ps1       the GUI
  Update-WindowsMedia.ps1           the engine - detects the OS from the ISO and does the work
  Update-WS2022Media-PCA2023.ps1    Windows Server 2022, second version (adds the 2023 boot ISO)
  Update-WS2025Media.ps1            Windows Server 2025
  Update-Win11Media.ps1             Windows 11 24H2, 25H2 or 26H2 (any x64 edition mix)
  Make2023BootableMedia.ps1         Microsoft's script (KB5053484), v1.4 - offline fallback only;
                                    the latest is downloaded from Microsoft on every run
  Make2023BootableMedia-License.txt its BSD license
  Update-WS2022Media.ps1            the original Server 2022 script (unchanged, still works)

What every run does
  - Every edition in install.wim (or install.esd, converted to WIM) is serviced on its own and kept,
    plus the WinRE inside each edition and both boot.wim images.
  - Order follows Microsoft Learn "Update Windows installation media with Dynamic Update":
    latest cumulative update (with servicing stack), Safe OS Dynamic Update into WinRE, component
    cleanup, .NET cumulative update, Setup Dynamic Update onto the media, setup.exe/setuphost.exe and
    boot manager + boot.stl copied from the serviced WinPE, Defender update for OS images.
  - Looks up the newest packages on the Microsoft Update Catalog each run; if that fails it uses the
    October 2026 list below. Every download is checked against Microsoft's published SHA1.
  - Builds two ISOs next to the source (-BootMedia Both, the default):
      "<name> - Updated yyyy-MM.iso"          boot manager signed by Microsoft Windows Production PCA 2011
      "<name> - Updated yyyy-MM - PCA2023.iso" made by Make2023BootableMedia.ps1, boot manager signed by
                                               Windows UEFI CA 2023
    Use the standard one on hardware/VMs that haven't received the 2023 certificate yet; use the
    PCA2023 one on machines where the 2011 certificate has been revoked (DBX updated) - the standard
    one won't boot there. -BootMedia PCA2011 or PCA2023 builds just one.
  - Prints every image's build at the end and the issuer of each ISO's boot manager.

October 2026 packages (verified on the catalog 2026-10-26)
  Server 2022 (20348.5761): KB5030216 baseline if RTM, KB5126655 CU, KB5126667 Safe OS, KB5126658 Setup,
                            KB5127687 .NET 3.5/4.8
  Server 2025 (26100.33650): KB5126646 CU (+ checkpoint KB5043080), KB5126660 Safe OS, KB5127359 Setup,
                             KB5127690 .NET 3.5/4.8.1
  Windows 11 24H2/25H2/26H2 (26100/26200/26300.9711): KB5127648 CU (+ checkpoint KB5043080),
                             KB5127654 Safe OS, KB5127650 Setup, .NET KB5127690 (24H2/25H2) or KB5127694 (26H2)
  Checkpoint updates sit in the same folder as the CU, and DISM installs only the ones each image needs.

Before you run
  1. Windows ADK "Deployment Tools" installed (winget install --id Microsoft.WindowsADK).
  2. Host OS: any Windows 11 for Server 2022; Windows 11 24H2 or newer (or Server 2025) for
     Server 2025 and Windows 11 media. Your PC needs the same or newer servicing stack.
  3. Free space on C: - 60 GB with the default -BootMedia Both (45 GB for one ISO).
  4. Optional, much faster: exclude C:\WinMediaRefresh from antivirus real-time scanning while it runs.
  5. Run one script at a time - they share C:\WinMediaRefresh (downloaded packages are reused).

Command line instead of the GUI (elevated PowerShell, from the folder with the scripts)
  powershell -ExecutionPolicy Bypass -File .\Update-WS2022Media-PCA2023.ps1 -SourceIso ".\Server 2022 x64 --MAPS-- [X22-74290].ISO"
  powershell -ExecutionPolicy Bypass -File .\Update-WS2025Media.ps1 -SourceIso "D:\ISO\Server2025.iso"
  powershell -ExecutionPolicy Bypass -File .\Update-Win11Media.ps1  -SourceIso "D:\ISO\Win11_25H2_English_x64.iso"

  Options (all scripts): -BootMedia PCA2011|PCA2023|Both   -EnableNetFx3   -ResetBase   -SkipDefender
                         -UsePinnedUpdates   -WorkDir D:\WMR   -OutputIso <path>   -Make2023ScriptPath <file>
  Each launcher stops if you give it the wrong OS's ISO.

Time: Server ~1.5-3 h. Windows 11 consumer ISOs have about 10 editions, so plan on 4-8 h.

Notes
  - Make2023BootableMedia.ps1 is published by Microsoft but not code-signed. The run log shows its
    version and SHA256; v1.4 (SHA256 49223606...C8F1AD) is the one these scripts were checked against.
  - The PCA2023 ISO's volume label is set by Microsoft's script ("WIN2023PCAISO").
  - USB: install.wim exceeds 4 GB. Make2023BootableMedia.ps1 -TargetType USB splits it automatically
    for FAT32, or use dism /Split-Image.
  - Test-install one Server Core, one Desktop Experience (or a Home and a Pro edition) in a VM
    before relying on new media - use a VM with Secure Boot to test the PCA2023 ISO.
