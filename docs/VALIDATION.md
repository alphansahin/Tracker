# Publication verification - Tracker V3

Prepared on 28 November 2026 using copied source and synthetic temporary libraries. No personal library was opened or copied into this package.

## Build and application checks

- The standalone source builds and publishes as a self-contained Windows x64 executable.
- Its initial interface/workflow run passed 326 checks. The final standalone build passed **547 full regression checks**, using only the public synthetic library and temporary fixtures. The full run includes application UI, current executable integrity, data preservation, source access/locks, four-page PDF extraction, all addition modes, window-local Undo, indexed search/performance and transactional deletion/recovery.
- Two test-only changes adapt the original development fixtures: a standalone example-directory locator and expected PDF titles read from synthetic sidecars. Runtime application behavior is unchanged.
- The original code_v3 project excludes this publication folder from default build inputs; a normal original v3 build still succeeds. All 99 audited v2 files remain unchanged.

## Manual

- 38 A4 pages, 36 illustrated chapters, 36 bookmarks and 36 clickable contents entries.
- Application views render actual WinForms controls with fictional data and normalized display paths; no personal library screenshots are used.
- PDF pages were rendered with Poppler and visually reviewed; the generator also checks page count, chapter placement and replacement-glyph absence.
- Source content, Markdown, full screenshot originals, screen-proportional figures and generation/capture scripts are included.

## Scope and limits

Microphone hardware capture, external file associations, GitHub-hosted CI execution and simultaneous real-world Dropbox clients were not exercised by this packaging task. File-lock and recovery behavior is covered with isolated Windows file-lock tests. The GitHub workflow is supplied for build artifacts; no repository was pushed or release published automatically.

Build/publish succeeded using pinned cached packages. NuGet's vulnerability-metadata endpoint was unreachable (NU1900), so a fresh online vulnerability audit could not finish. No dependency versions were changed for this publication.

The source is licensed under the full PolyForm Noncommercial 1.0.0 text with the supplied NOTICE; third-party terms remain separate. Release binaries are not code-signed. The stamped in-app integrity reference is not publisher authentication; verify release SHA-256 independently.

## Final distribution audit

The source ZIP and portable ZIP were inspected for unexpected contents. SHA-256 values match the final downloads and unpacked executable. The source archive excludes executables, build outputs, personal settings, SQLite indexes, test-work directories and private workstation paths. All local Markdown links resolve. The PDF has 38 pages, 36 bookmarks and 36 clickable contents entries. Public test reports are included in `docs/validation/`.

Run `python scripts/verify-package.py` after `scripts/Package-Release.ps1` to repeat the archive/hash/link checks. SOURCE-MANIFEST.sha256 describes the exact packaged source bytes; Git checkouts may normalize line endings according to .gitattributes.

Figure sizing update: all 36 chapter figures use the same screenshot-pixel-to-page scale, preserving both aspect ratios and relative window sizes. Full window screenshots replace the previous individually fitted crops; keyboard reference strips retain the common scale. All 38 pages were rendered and visually reviewed. The package audit checks the actual PDF image matrices for this scaling policy. Application code and executable are unchanged.

Repository download addition: downloads/ contains the same verified portable ZIP as the release asset, plus its checksum. This curated archive is intentional public content; the unpacked executable is still excluded. The source ZIP now includes this download convenience folder.
