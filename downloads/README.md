# Download Tracker v3.3.1

**[Download the portable Windows x64 ZIP](Tracker-V3-win-x64.zip?raw=1)**

1. Download the ZIP. If GitHub opens the file page, use **Download raw file**.
2. Extract the complete archive into a writable folder.
3. Run `Tracker.exe`. No installer, administrator rights or separate .NET installation is required.

Windows 10/11 x64 is required. The archive includes the runtime, PDF extraction, user manual and required license/notice files. Keep those notices with redistributed copies. Tracker is provided under PolyForm Noncommercial 1.0.0; see [LICENSE](../LICENSE).

Verify the ZIP with [SHA256SUMS.txt](SHA256SUMS.txt). In PowerShell, `(Get-FileHash .\Tracker-V3-win-x64.zip -Algorithm SHA256).Hash` calculates the value for comparison.

The [illustrated manual](../docs/Tracker-V3-User-Manual.pdf) explains libraries, imports, Active Folders, filters, Undo and recovery. The unpacked executable is not committed because it exceeds GitHub's regular file limit; this compressed ZIP fits. Release maintainers can also attach the same ZIP to GitHub Releases. `src/scripts/Package-Release.ps1` refreshes the download and checksums after a new build.
