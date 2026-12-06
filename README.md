# Tracker

<img src="docs/images/tracker-icon.png" width="136" alt="Tracker's connected-books icon">

Tracker is a portable Windows desktop application for organizing papers, documents, project notes, and cabinets like conference proceedings files.

Long story short, I started coding the first version of Tracker in 2010, when I was starting my PhD, to help me digest the papers I was reading. It was originally written in Visual Basic 6.0, which is a legend, but quite outdated now. Unfortunately, the original Tracker became slow as the database grew over time. There were so many bugs here and there. So I couldn't use it in recent years. Recently, I wanted to give Codex a shot at resurrecting the code, but this time I wanted it to be much faster, less buggy, and easier to use. I think Codex did a remarkable job and took the original VB6 code, understood its functionality, and converted it to C#. I was also able to add new features. I'm quite happy with this new one.

The most important feature of this tool is Active Folder, which uses keywords to find records. This is essentially tagging (I think software like Zotero, etc may support it somehow). For me, this is essential because I go through many papers each week, and I don't want to lose them. I also don't want to store them in the usual Windows folders because I cannot find them later. Storing them all in a database alone isn't very useful either. So I came up with this Active Folder idea (around the 2010s, which was also supported by the original Tracker). Basically, you still have the database, but by adding keywords to virtual folders, you can find relevant papers with the corresponding keywords. I call it an "active" folder because the content can change over time as I add more papers to the database. One paper may relate to many projects I am working on. 

This tool has helped me a lot because it keeps me organized and quick. I hope it helps others too.

This new version has a much more stable database, supports indexing, and requires no installation or admin rights. I also use the same library on different computers, synced over the Dropbox app. The new version also supports drag-and-drop and bulk additions.

Originally created by **Alphan Sahin**, developed and improved with assistance from **OpenAI Codex**. Source-available under PolyForm Noncommercial 1.0.0.

**[Download Tracker v3.3.1 for Windows x64](downloads/Tracker-V3-win-x64.zip?raw=1)** · [Checksums](downloads/SHA256SUMS.txt) · [PDF manual](docs/Tracker-V3-User-Manual.pdf)

## Quick start

1. Download and extract the complete portable ZIP into a writable folder, then run `Tracker.exe`. Windows 10/11 x64 is required; no installer, administrator rights or separate .NET installation is needed.
2. Use the adjacent `library` folder, or choose **Library > New library** or **Open existing library** to use another location. To try the [example library](example-library/), copy it to a writable location and open that copy.
3. Choose **New document**, select a source file and complete its details. Optional PDF autofill copies the first `max(1, min(10, page count - 2))` pages: at least one page and at most ten, leaving the last two pages out when possible. Choose **Create** and confirm.
4. Keep the addition window open to try **Undo addition (Ctrl+Alt+Z)**. It reverses the latest addition or batch while preserving your original source files and drafts. Closing the window keeps completed additions and clears the Undo history.
5. Select a result to read its details, or double-click it to open its attachment. Use the checkboxes to select records for copying, export or deletion. The header checkbox selects or clears the entire current filtered list.
6. To try **Active Folders**, add keyword rules such as `radio, network` for AND or `radio; MIMO` for OR. Note the different punctuation for AND and OR conditions. Select an **Active Folder** to apply its saved keyword rules; the content **Filter** further narrows those results using AND. The live filter above the tree finds folder names and, optionally, keywords.
7. Use **Settings** to manage your default author, check library health, locate files and view About information. **Refresh** updates the index, and **Issues** explains detected problems.

**Create writes immediately** to the library. **Delete checked is permanent** and is not covered by addition Undo. Export copies attachments without JSON; back up or move a collection by copying the whole closed library. Let cloud syncing finish before opening it on another computer.

![Tracker V3 workspace with synthetic demonstration records](docs/images/01-workspace.png)

## Main features

- Add files individually, in bulk or by drag and drop; autofill details from PDFs locally and undo additions while the window remains open, without a fixed batch limit.
- Find content using Active Folders, independent AND/OR filters and fast indexed metadata search; retain each category’s view.
- Create notes, chronicles and audio recordings; copy checked attachments by dragging them to a Windows folder or compatible browser drop area, or export them through a folder picker.
- Move libraries between computers using relative paths, identify issues through highlights, follow progress and locate JSON files through Settings. Delete records and their attachments with background progress and recovery from temporary file locks.
- Use the same library across computers through Dropbox or similar folder-sync apps, even when the library’s folder path differs between computers.

Tracker V3 reads JSON metadata.

## Revision details

### v3.3.1 - 6 December 2026

This version includes the following improvements:

- **Remember column widths:** keep separate widths for Documents, Chronicles and Cabinets in each library. Restore them after reopening or switching categories, alongside the saved column order. Saving waits briefly after resizing stops to reduce writes in Dropbox-synced libraries; older settings use safe defaults.
- **Copy checked attachments by dragging:** drag any attachment type from Documents or Cabinets to a Windows folder or compatible browser attachment/upload area. Confirm the number of files and total size after releasing over a supported target. Copying preserves library originals, avoids the confirmation freeze and leaves the mouse pointer alone throughout the transfer. Windows Explorer is verified; signed-in Outlook and reMarkable uploads in Chrome still depend on the destination and require manual verification.
- **Select and personalize results:** the header checkbox checks or clears every result in the current filtered list, including rows below the viewport, while preserving hidden checks. Reorder columns by dragging their headers; each category remembers its order. Defaults begin with Date, Author, Title, Year, Venue, Status, Source and Score.
- **Keep deletion responsive and sync-aware:** delete in the background with progress, retain one safety scan and update only the removed index entries. Temporary Dropbox-style locks preserve recovery journals for later cleanup; interrupted uncommitted operations restore paired files. Temporary work uses Tracker-owned user TEMP storage where possible.
- **Restore the workspace safely:** remember the main window size, position and maximized state. Fit oversized or partly hidden windows to available screens; recover positions from disconnected monitors while retaining valid multi-monitor layouts.
- **Simplify forms and export:** hide irrelevant PDF-autofill controls for notes and chronicles, keep them for documents and cabinets, and use a standard export folder picker without an extra description. Improve status text, UI callback handling and complete version identification.
- **Updated illustrated manual:** the v3.3.1 PDF and Markdown guide now explain remembered column widths, separate category/library layouts and debounced saving, with current proportional screenshots.

The final v3.3.1 executable passed 58 focused version/personalization checks. The same column-width implementation also passed 447 interface checks before the version-number correction. Tests use disposable data. The included manual is updated for v3.3.1. File-lock checks simulate sync contention, rather than simultaneous editing from multiple Dropbox clients. Close Tracker and let syncing finish before using the library on another computer.

## Documentation

- **User manual:** [PDF](docs/Tracker-V3-User-Manual.pdf) or [Markdown](docs/Tracker-V3-User-Manual.md)
- **[Build from scratch](docs/BUILDING.md)** — prerequisites, compiling, testing and packaging
- **[Architecture and data](docs/ARCHITECTURE.md)** — components, JSON, indexing and file operations
- **[Licensing](docs/LICENSING.md)** — permitted noncommercial use and modification

## Source code

`src/Tracker/` contains the C# WinForms application and its tests. `src/scripts/` contains build, test and package commands. [`example-library/`](example-library/) contains an example library with fictional records and sample import files, while `downloads/` contains the ready-to-run portable ZIP.

With the .NET 9 SDK and PowerShell 7 installed on Windows:

```powershell
pwsh -File src/scripts/Build-Release.ps1
pwsh -File src/scripts/Test.ps1 -InterfaceOnly
```

The source version is set in `src/Tracker/Version.props`. The portable output is `dist/win-x64/`. See [build instructions](docs/BUILDING.md) for the complete workflow.

## License

Tracker source and documentation use [PolyForm Noncommercial 1.0.0](LICENSE), with the attribution in [NOTICE](NOTICE). Keep [third-party notices](#third-party-notices) and bundled dependency licenses with redistributed builds.

## Third-party notices

Tracker source and this manual are licensed under PolyForm Noncommercial 1.0.0, copyright 2026 Alphan Sahin. Development assistance: OpenAI Codex.

### PdfPig 0.1.16

PDF reading is supplied by PdfPig, licensed under Apache License 2.0. Its complete supplied license/notices are retained in [src/Tracker/licenses/PdfPig-LICENSE.txt](src/Tracker/licenses/PdfPig-LICENSE.txt) and copied to the portable `licenses` folder. Upstream: <https://github.com/UglyToad/PdfPig>.

### .NET / Windows

The self-contained release embeds .NET runtime components. Microsoft publishes .NET under MIT with additional third-party notices: <https://github.com/dotnet/runtime/blob/main/LICENSE.TXT> and <https://github.com/dotnet/runtime/blob/main/THIRD-PARTY-NOTICES.TXT>. The runtime license and third-party notice files are included in the portable ZIP. No Microsoft endorsement is implied.

SQLite access uses the Windows-provided `winsqlite3.dll`; recording uses Windows `winmm.dll`. These operating-system components are not copied into this source package.
