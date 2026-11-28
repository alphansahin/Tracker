# Publish this repository and its downloads

This folder is prepared for GitHub; nothing has been uploaded automatically. The license is **PolyForm Noncommercial 1.0.0**, allowing permitted noncommercial use, modification and redistribution. Keep `LICENSE`, `NOTICE` and third-party notices. Describe the project as source-available, not unrestricted/open-source software. The [official license](https://polyformproject.org/licenses/noncommercial/1.0.0) controls permissions.

## 1. Review the source snapshot

Read README, LICENSE/NOTICE and docs. Confirm `examples/` contains only synthetic material. Do not copy a real library into this folder. `.gitignore` excludes local settings, indexes, `dist/`, `release-assets/` and build outputs.

To initialize and inspect locally, run inside this directory:

```powershell
git init -b main
git add .
git status --short
git diff --cached --stat
```

Inspect the staged list before committing. It should include C# sources, scripts, synthetic examples and docs/images/PDF, but no `Tracker.exe`, `bin`, `obj`, personal JSON or SQLite database. Then create a commit and connect your chosen GitHub repository using its actual URL. No account/repository URL is hardcoded here.

## 2. Build and verify

```powershell
pwsh -File scripts/Build-Release.ps1
pwsh -File scripts/Test.ps1 -InterfaceOnly
pwsh -File scripts/Test.ps1
pwsh -File scripts/Package-Release.ps1
```

Use an interactive Windows desktop for GUI checks. Do not use a real library for tests. Review `docs/VALIDATION.md` for the checks actually performed on this snapshot and their limits. Regenerate the manual when visible functionality changes.

## 3. Create a GitHub Release

Push the reviewed source commit to a repository you control. In GitHub's Releases area, draft a release from that commit/tag, use `CHANGELOG.md` as the starting point for notes, and upload these local `release-assets/` files:

- `Tracker-V3-win-x64.zip`: executable, README and required license/notice files.
- `Tracker-V3-source.zip`: clean source/docs/examples snapshot, without build products or private data.
- `Tracker-V3-User-Manual.pdf`: convenient direct manual download.
- `SHA256SUMS.txt`: hashes of all three downloads plus the standalone executable.

An unpacked executable is also available locally under `release-assets/win-x64/`. Keep that directory's notices with redistributed copies. Binaries belong in release assets: GitHub blocks ordinary Git files larger than 100 MiB, while this self-contained executable exceeds that size. Do not force-add ignored build products.

References: [GitHub large-file guidance](https://docs.github.com/en/repositories/working-with-files/managing-large-files/about-large-files-on-github), [creating/managing releases](https://docs.github.com/en/repositories/releasing-projects-on-github/managing-releases-in-a-repository).

## 4. Independent verification

From an extracted portable folder, `(Get-FileHash .\Tracker.exe -Algorithm SHA256).Hash` calculates the whole-file hash. Compare it with the release checksum obtained from a trusted source. About's Expected/Current pair excludes its stored reference field and is not that whole-file value. The embedded check detects changes but does not authenticate a publisher. The package is not code-signed.

Rebuilding changes compile timestamps/hashes. Always package and hash the final stamped executable. The build-only GitHub Actions workflow uploads artifacts but does not publish releases or use write credentials automatically.

## Repository download shortcut
The curated downloads/Tracker-V3-win-x64.zip is intentionally versioned and linked near the top of README. It fits the normal GitHub file limit. Include downloads/ in your commit so users can obtain the portable application before a Release exists. The unpacked executable and other build output remain excluded. Package-Release.ps1 refreshes this ZIP and its checksums and includes it in the repository source snapshot.
