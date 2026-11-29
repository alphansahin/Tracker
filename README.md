# Tracker V3

<img src="docs/images/tracker-icon.png" width="136" alt="Tracker's connected-books icon">

Tracker is a portable Windows desktop application for organizing papers, documents, project notes, and cabinets like conference proceedings files.

Long story short, I first started coding the first version of Tracker in 2010, when I was starting my PhD, to help me digest the papers I was reading. It was originally written in Visual Basic 6.0, which is a legend, but quite outdated now. Unfortunately, the original Tracker became slow as the database grew over time. There were so many bugs here and there. So I couldn't use it in recent years. Recently, I wanted to give Codex a shot at resurrecting the code, but this time I wanted it to be much faster, less buggy, and easier to use. I think Codex did a remarkable job and took the original VB6 code, understood its functionality, and converted it to C#. I was also able to add new features. I'm quite happy with this new one.

The most important feature of this tool is Active Folder, which uses keywords to find records. This is essentially tagging (I think software like Zotero, etc may support it somehow). For me, this is essential because I go through many papers each week, and I don't want to lose them. I also don't want to store them in the usual Windows folders because I cannot find them later. Storing them all in a database alone isn't very useful either. So I came up with this Active Folder idea (around the 2010s, which was also supported by the original Tracker). Basically, you still have the database, but by adding keywords to virtual folders, you can find relevant papers with the corresponding keywords. I call it an "active" folder because the content can change over time as I add more papers to the database. One paper may relate to many projects I am working on. 

This tool has helped me a lot because it keeps me organized and quick. I hope it helps others too.

This new version has a much more stable database, supports indexing, and requires no installation or admin rights. I also use the same library on different computers, synced over the Dropbox app. The new version also supports drag-and-drop and bulk additions.

Originally created by **Alphan Sahin**, developed and improved with assistance from **OpenAI Codex**. Source-available under PolyForm Noncommercial 1.0.0.

**[Download Tracker V3 for Windows x64](downloads/Tracker-V3-win-x64.zip?raw=1)** · [Download checksums](downloads/SHA256SUMS.txt) · [PDF manual](docs/Tracker-V3-User-Manual.pdf)

Extract the ZIP and run `Tracker.exe`. No installer or separate .NET installation is required.

![Tracker V3 workspace with synthetic demonstration records](docs/images/01-workspace.png)

## Start using Tracker

Use the **Download Tracker V3** link above, or get **Tracker-V3-win-x64.zip** from Releases. Extract the whole ZIP into a writable folder and run `Tracker.exe`. Windows 10/11 x64 is required. No administrator rights, OCX registration, database server or separate .NET installation is needed. The portable release includes the runtime, PDF extraction code, manual and icons.

On first launch, Tracker uses a `library` folder beside the executable. Use **Library > New library** or **Library > Open existing library** for a different location. Back up a library before changing it. Tracker V3 reads JSON document metadata; it does not convert the old AFD format. Use the previous release separately for that transition.

Read the **[illustrated PDF manual](docs/Tracker-V3-User-Manual.pdf)** or the **[Markdown manual](docs/Tracker-V3-User-Manual.md)**. The [quick start](docs/QUICKSTART.md) covers the first few minutes.

To upload this source to an existing repository named Tracker, follow the **[GitHub Desktop guide](docs/GITHUB-DESKTOP.md)**. A [feature coverage map](docs/FEATURE-COVERAGE.md) links every workflow to its manual chapter and screenshots.

## Main features

- Documents, Chronicles and Cabinets, with details, review state, score and addition method.
- Single, bulk and drag-and-drop addition for documents and cabinets; four-page PDF autofill.
- Create confirmation and unlimited window-local Undo batches; closing an addition window clears Undo.
- Active Folders hierarchy with embedded level/K/key icons, keyword rules and live tree filtering.
- Commas for AND; semicolons and separate keyword rows for OR. A content Filter is ANDed with an Active Folder's complete rules.
- Indexed substring metadata search, cached category views, status/progress feedback and issue highlights.
- Notes, chronicles and Windows audio recording; attachment export and explicit permanent deletion.
- Portable library-relative paths, JSON sidecars, a rebuildable SQLite index, and grouped temporary work files.
- Settings explains library/configuration files; About shows credits, compile date, full-file SHA-256 and embedded integrity checks.

Create saves immediately to the library. Undo removes only the newly created library copies and JSON; original external source files remain untouched. Normal Delete checked is permanent and has no post-close Undo.

## Repository layout

| Folder | Contents |
|---|---|
| `src/Tracker/` | C# WinForms source, regression checks, assets and dependency notices |
| `docs/` | PDF/Markdown manual, screenshots, quick start and technical guides |
| `examples/` | Entirely synthetic sample library and import sources |
| `scripts/` | Build, test, package and manual-generation commands |
| `tools/ManualCapture/` | Developer-only harness that renders real Tracker windows with sample data |
| `.github/workflows/` | Windows build and portable-release artifact workflow |
| `downloads/` | Ready-to-run portable ZIP and checksums, intentionally included for easy download |
| `release-assets/` | Locally prepared downloads; ignored by Git, upload to Releases |

## Build and test

On Windows, install the **.NET 9 SDK** for development, then run from the repository root:

```powershell
pwsh -File scripts/Build-Release.ps1
pwsh -File scripts/Test.ps1 -InterfaceOnly
```

The application appears in `dist/win-x64/`. A full regression run is `pwsh -File scripts/Test.ps1`; it creates isolated temporary libraries, including a 10,000-record benchmark. Do not point tests at a personal library. See [development](docs/DEVELOPMENT.md), [architecture](docs/ARCHITECTURE.md) and [release instructions](docs/PUBLISHING.md).

GitHub-ready means prepared for upload: this folder has not been pushed or published automatically. The unpacked executable is too large for an ordinary GitHub Git file. The smaller compressed portable ZIP is intentionally included in `downloads/`; it can also be attached to a GitHub Release.

## License and dependencies

[PolyForm Noncommercial 1.0.0](LICENSE) for Tracker source and documentation. Keep [third-party notices](THIRD_PARTY_NOTICES.md) and the bundled PdfPig license with redistributed builds. Building may download NuGet/runtime packs; running the portable application does not require those development tools or network services.
