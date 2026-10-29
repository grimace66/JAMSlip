Windows Media Refresh
=====================
Slipstreams the newest updates into Windows Server 2022, Windows Server 2025 and Windows 11
(24H2 / 25H2 / 26H2) ISOs, lets you remove editions you don't need, and can build an extra ISO
that boots with the new Secure Boot certificate (Windows UEFI CA 2023).


QUICK START (GUI)
-----------------
1. Install the Windows ADK "Deployment Tools" feature once (it provides oscdimg.exe):
     winget install --id Microsoft.WindowsADK
2. Double-click "Start Windows Media Refresh.cmd" and approve the administrator prompt.
3. Add ISO...            one or more ISOs, or drag them onto the list. Mixing OSes is fine.
4. 1. Check for updates  for each ISO: detects the OS, build and editions, and looks up the newest
                         updates it needs on the Microsoft Update Catalog.
5. Selected ISO tab      click an ISO in the list:
                           - tick the editions to patch and keep; untick editions to REMOVE them
                             from the new ISO (at least one must stay)
                           - the right side shows exactly which updates (KBs) will be applied
                         An ISO that is already current shows "Up to date" and is skipped - unless
                         you untick editions, then it is rebuilt without them ("remove only").
6. 2. Start              processes the ISOs one after another with exactly the reviewed list.
                         Progress is on the Log tab. Cancel discards the work in progress; the
                         original ISOs are never changed.

Boot media / Secure Boot (tick one or both):
  Standard ISO                          boot manager signed with Microsoft Windows Production PCA 2011
  Insert new Secure Boot certificates   extra "- PCA2023" ISO, made by Microsoft's
                                        Make2023BootableMedia.ps1 (KB5053484); boot manager signed
                                        with Windows UEFI CA 2023. Needed for PCs where the 2011
                                        certificate has been revoked. Only the ISO's boot files change -
                                        never the firmware of the PCs you install on.

Options: Defender update for images (on), .NET 3.5 (off), Reset base (off), output folder (next to
each ISO, or one folder), work folder (default C:\WinMediaRefresh). Settings are remembered in
%APPDATA%\WindowsMediaRefresh. Existing ISOs are never overwritten - " (2)", " (3)" ... is added.

Time: Server ISOs about 1.5-3 hours, Windows 11 consumer ISOs (about 10 editions) 4-8 hours.
Removing editions you don't need makes it faster. Disk: about 60 GB free in the work folder
(45 GB for one ISO); the ~15 GB working copy is deleted after a successful run.


FILES (keep them together in one folder)
-----------------------------------------
  Start Windows Media Refresh.cmd     double-click to open the GUI
  WindowsMediaRefresh-GUI.ps1         the GUI
  Update-WindowsMedia.ps1             the engine: does all the work (GUI and launchers call it)
  WindowsMediaRefresh.Common.psm1     shared helpers: work-folder protection, safe argument quoting
  Update-WS2022Media.ps1              command-line launcher, Server 2022, standard ISO
  Update-WS2022Media-PCA2023.ps1      command-line launcher, Server 2022, standard + PCA2023 ISO
  Update-WS2025Media.ps1              command-line launcher, Server 2025
  Update-Win11Media.ps1               command-line launcher, Windows 11 24H2/25H2/26H2
  Make2023BootableMedia.ps1           Microsoft's script (v1.4, Microsoft-signed) - offline fallback;
                                      the latest is downloaded from Microsoft on every run
  Make2023BootableMedia-License.txt   its BSD license


WHAT A RUN DOES
---------------
Follows Microsoft Learn "Update Windows installation media with Dynamic Update":
  WinRE (inside each edition)  cumulative update (with servicing stack), Safe OS Dynamic Update, cleanup
  Each kept edition            cumulative update, cleanup, [.NET 3.5], .NET cumulative update
  boot.wim (WinPE + Setup)     cumulative update, cleanup
  Media                        Setup Dynamic Update; setup.exe/setuphost.exe, boot manager and boot.stl
                               copied from the serviced WinPE so they match
  Then                         Defender update for OS images, a clean install.wim with only the kept
                               editions, and the ISO(s)
Extras handled automatically:
  - RTM Server 2022 media first gets KB5030216 (Sept 2023), which current updates need offline.
  - Server 2025 / Windows 11 checkpoint updates (KB5043080) are downloaded next to the cumulative
    update; DISM installs them only where an image needs them.
  - install.esd (Media Creation Tool) is converted to install.wim - only the kept editions.
  - At the end every image's build is listed and the signer of each ISO's boot manager is checked.


COMMAND LINE
------------
  powershell -ExecutionPolicy Bypass -File .\Update-WS2022Media-PCA2023.ps1 -SourceIso ".\Server2022.iso"
  powershell -ExecutionPolicy Bypass -File .\Update-Win11Media.ps1 -SourceIso "D:\Win11.iso" -KeepEditions 6
  Options: -BootMedia PCA2011|PCA2023|Both  -KeepEditions 2,4  -EnableNetFx3  -ResetBase  -SkipDefender
           -UsePinnedUpdates  -OutputDir <folder>  -WorkDir <folder>  -KeepWorkFiles  -DetailedDismLog
  Edition numbers are the index numbers on the source ISO
  (dism /Get-ImageInfo /ImageFile:<drive>:\sources\install.wim lists them).
  Get-Help .\Update-WindowsMedia.ps1 -Full describes everything.


SECURITY
--------
The engine runs as administrator and installs/executes downloaded files, so:
  - The work folder is locked to Administrators and SYSTEM (Users can read logs). A folder created
    under C:\ would otherwise let any program running as a normal user swap update packages or
    scripts between download and use. Existing contents are re-owned and reset at each run, and the
    run stops if a junction or symbolic link is found inside. The work folder must be a new/empty
    folder or one created by this tool (it carries a ".windowsmediarefresh" marker).
  - Downloads only over HTTPS from Microsoft hosts (*.windowsupdate.com, *.microsoft.com).
  - Every update package must match the SHA-1 the Microsoft Update Catalog publishes and is checked
    for a valid Microsoft Authenticode signature (a bad or non-Microsoft signature stops the run).
  - Scripts that are executed - Make2023BootableMedia.ps1 and the Defender kit's script - must carry
    a valid Microsoft signature, checked on the copy inside the protected work folder that is run.
  - The GUI reviews a fixed "plan" (exact files and URLs); the run applies only that plan.
  - Arguments to child processes are quoted by one helper that rejects embedded quotes.
  - The source ISO is mounted read-only; output ISOs are never overwritten.
  - "-ExecutionPolicy Bypass" applies only to the processes this tool starts; it is needed because
    these scripts are not code-signed. Keep this folder somewhere only you (or administrators) can
    write to - anyone who can edit these .ps1 files can run code as administrator next time you use them.


TROUBLESHOOTING
---------------
  Logs:      C:\WinMediaRefresh\logs   (run-*.log = full transcript, dism-*.log = DISM, oscdimg/make2023 *.log)
             C:\WinMediaRefresh\gui    (what the Log tab showed, per job)
  After a crash: open the GUI and click Check for updates or Start - left-over mounted images are
  discarded automatically (or run Update-WindowsMedia.ps1 -SourceIso <iso> -CleanupOnly).
  Test new media in a VM before relying on it: one Core and one Desktop Experience edition (or Home
  and Pro), and a VM with Secure Boot for the PCA2023 ISO.
  USB sticks: install.wim is larger than 4 GB. Make2023BootableMedia.ps1 -TargetType USB splits it
  automatically for FAT32, or use dism /Split-Image.
