Windows Server 2022 media refresh - how to run
==============================================

Source ISO : Server 2022 x64 --MAPS-- [X22-74290].ISO
             install.wim: 4 editions, all build 20348.169 (RTM, Aug 2021)
               1 Standard (Server Core)      2 Standard (Desktop Experience)
               3 Datacenter (Server Core)    4 Datacenter (Desktop Experience)
             boot.wim: 1 WinPE, 2 Windows Setup
Result     : same 4 editions + both boot images, each serviced separately, at 20348.5761

Updates applied (verified on the Microsoft Update Catalog 2026-10-25)
  KB5030216  2023-09 cumulative update - baseline required because RTM images must have an
             update from on/after Sept 12 2023 before current CUs install offline
  KB5126655  2026-10 cumulative update, build 20348.5761 (includes servicing stack KB5126654)
  KB5126667  2026-10 Safe OS Dynamic Update (WinRE)
  KB5126658  2026-10 Setup Dynamic Update (setup files on the media)
  KB5127687  2026-10 .NET Framework 3.5 and 4.8 cumulative update
  Microsoft Defender update for OS installation images (latest platform + definitions)
  Run it again next month without -UsePinnedUpdates and it picks up the newest packages itself.

Before you run it
  1. Windows 11 (or Server 2022/2025) machine, admin rights, ~45 GB free on C:.
  2. Install the Windows ADK "Deployment Tools" feature (provides oscdimg.exe):
        winget install --id Microsoft.WindowsADK
     During setup tick only "Deployment Tools".
  3. Optional but much faster: temporarily exclude C:\WS2022Refresh from antivirus
     real-time scanning while it runs.

Run (elevated PowerShell)
  cd "D:\ISO"
  powershell -ExecutionPolicy Bypass -File .\Update-WS2022Media.ps1 -SourceIso ".\Server 2022 x64 --MAPS-- [X22-74290].ISO"

  Options:
    -EnableNetFx3       also turn on .NET 3.5 in every edition (from \sources\sxs)
    -ResetBase          smaller image; updates can't be uninstalled from installed servers
    -SkipDefender       leave out the Defender image update
    -UsePinnedUpdates   use exactly the October 2026 list above, no catalog lookup
    -WorkDir D:\WSRefresh   scratch on another drive (no spaces)

  Takes roughly 1.5-3 hours. The original ISO is never changed. New ISO lands next to it:
    "Server 2022 x64 --MAPS-- [X22-74290] - Updated 2026-10.iso"
  Logs: C:\WS2022Refresh\logs. Delete C:\WS2022Refresh afterwards (packages\ can be kept to save
  re-downloading).

After it finishes
  - The last screen lists every image with its build; all rows should show 5761.
  - Test-install one Core and one Desktop Experience edition in a VM, then run
    "winver" / Windows Update to confirm nothing further is offered beyond newer months.

Secure Boot note (2026 certificate rollover)
  The ISO uses the standard boot manager from the serviced WinPE, which boots on machines that
  still trust the Microsoft Windows Production PCA 2011 certificate (most hardware and Hyper-V
  today). If you have machines where the 2011 certificate has been revoked (DBX updated), also
  run Microsoft's Make2023BootableMedia.ps1 (KB5053484) against the new ISO to make a
  "Windows UEFI CA 2023" copy for those machines.

USB note: install.wim will be larger than 4 GB, so for a FAT32 USB stick split it with
  dism /Split-Image ... /FileSize:3800  (or use an NTFS/exFAT-capable USB layout).
