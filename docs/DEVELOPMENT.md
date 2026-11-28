# Development and documentation

## Prerequisites

Build on Windows with the .NET 9 SDK and PowerShell. PowerShell 7 (`pwsh`) is used in the examples. NuGet restores PdfPig 0.1.16 and required runtime packs. The portable executable already contains runtime dependencies and needs no development tools to run.

```powershell
pwsh -File scripts/Build-Release.ps1
pwsh -File scripts/Test.ps1 -InterfaceOnly
pwsh -File scripts/Test.ps1
```

`dist/win-x64/Tracker.exe` is the self-contained published app. Build-Release also stamps the embedded integrity reference and copies the project and runtime/dependency notices. Do not change the binary after stamping except by republishing/restamping intentionally.

Test scripts explicitly use `examples/library` and temporary copies. The full run includes GUI rendering and a 10,000-record search benchmark; allow several minutes. An interactive Windows desktop is appropriate for UI checks. Reports/screenshots go to ignored `artifacts/tests`. Test data, not the main library, must be used for locking/deletion/error exercises.

## Source map

- `MainForm*.cs`: workspace, category grids/caches, tree and progress UI.
- `Library*.cs`, `Sqlite.cs`: metadata/index/search, ownership and transactional deletion.
- `NewDocumentDialog`, `DocumentImport`, `DroppedDocumentsPanel`: single/bulk/drop drafts and addition workflows.
- `AdditionConfirmation`, `AdditionUndoHistory`, `RecordEditor`: confirmation and window-local undo receipts.
- `DocumentAutofill`: local PDF/text suggestions and four-page details extraction.
- `FolderMap`, `KeywordRules`, `LibraryViewState`: tree persistence and condition grammar.
- `TrackerTemp`, `Recorder`: temporary-session ownership and Windows audio.
- `SettingsDialog`, `BuildInfo`, `BuildIntegrity`: location catalog, credits and two hash scopes.
- `*Tests.cs`: the built-in regression harness invoked with `--self-test`.

## Regenerate the manual

Use Python 3.11 or newer for documentation/package-audit tools. Install them in your own Python environment (not required by Tracker):

```powershell
python -m pip install -r scripts/manual-requirements.txt
pwsh -File scripts/Capture-Manual.ps1
python scripts/build-manual.py
```

Synthetic examples are already provided. `python scripts/create-demo.py` creates them only in a fresh examples location and refuses to overwrite an existing demo library.

The capture harness compiles the same application source into a documentation-only executable. It renders actual WinForms controls with copied synthetic examples, stamps its own integrity reference and normalizes displayed paths to `C:\Tracker`. It never opens a personal library. It is not distributed as Tracker. All app-feature screenshots are in `docs/images`; complete-window figures are generated into `docs/images/figures` at a common screen-proportional scale. Exact About hashes are specific to that documentation build.

Edit `docs/manual-content.json`, then regenerate the PDF and Markdown from the same content. The PDF is `docs/Tracker-V3-User-Manual.pdf`. Verify it visually with Poppler:

```powershell
pdfinfo docs/Tracker-V3-User-Manual.pdf
pdftoppm -r 90 -png docs/Tracker-V3-User-Manual.pdf artifacts/manual/page
```

Create the output directory before rendering. Review all pages for clipped text, unreadable screenshots and missing glyphs. The supplied generator also checks the PDF's page count and expected section headings.

## Scope of this source snapshot

The original development folders and personal library are not included. Application source is copied from v3. Two test-only adjustments make the standalone repository use public examples: the self-test's default directory is `examples/library`, and the supplied-PDF check compares the extracted title with the synthetic sidecar's expected title instead of a private fixture's hardcoded publication word. Test scripts pass the example path explicitly. The demo tree includes root keyword rules required by the existing navigation checks. Generated meshes, old previews, conversion fixtures and personal settings/indexes are excluded.

Review [CONTRIBUTING](../CONTRIBUTING.md) and the noncommercial license before redistributing modified versions.
