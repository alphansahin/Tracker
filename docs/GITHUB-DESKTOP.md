# Push to your existing Tracker repository with GitHub Desktop

These steps assume you have already created a GitHub repository named **Tracker**. This preparation does not create commits, push source or publish releases for you.

## If you are on "Create a new repository"

That screen creates a local repository first. If Tracker already exists on GitHub, cancel it and use Clone below. Otherwise use Name `Tracker`, choose your parent local path, leave **Initialize this repository with a README** unchecked, and leave **Git ignore** and **License** as **None**. The source ZIP supplies the README, ignore rules and the selected noncommercial license. Do not select MIT from that dropdown.

For example, parent path `C:\Projects\GitHub` plus name `Tracker` creates `C:\Projects\GitHub\Tracker`. Click **Create repository**, extract the source ZIP directly into that new repository folder, review and commit the files, then click **Publish repository** to create the remote on GitHub. Choose its visibility deliberately. After publication, subsequent commits use **Push origin**. Skip the clone step in this new-repository workflow.

## Clone the existing repository

1. Sign in to GitHub Desktop using the account that owns Tracker.
2. Choose **File > Clone repository**. On the GitHub.com tab, select **Tracker**. You can use its URL tab if it is not listed.
3. Choose a new local folder, then **Clone**. If Tracker is already cloned, select that existing local repository instead.

Do not choose Create new repository for this workflow; the remote already exists. [Official clone instructions](https://docs.github.com/en/desktop/adding-and-cloning-repositories/cloning-and-forking-repositories-from-github-desktop).

## Add the prepared source

1. Extract **Tracker-V3-source.zip** into the cloned Tracker directory. Its contents go directly at the root: `README.md`, `LICENSE`, `NOTICE`, `.gitignore`, `.github/`, `src/`, `docs/`, `examples/`, `scripts/`, `tools/`.
2. Keep the clone's `.git` directory. Do not replace it, copy an unrelated `.git` directory, or nest the entire project under another TrackerV3 directory unnecessarily.
3. If the remote began with a placeholder README or license, review and deliberately replace those with this package's prepared README and **PolyForm Noncommercial 1.0.0** license/NOTICE. Preserve unrelated files you still need.
4. Return to Desktop's **Changes** tab and review what will be committed. Documentation screenshots/PDF and synthetic examples are intentional. Personal libraries, settings, SQLite databases, `Tracker.exe`, `bin/`, `obj/`, `dist/` and `release-assets/` must not be included.

The clean source ZIP excludes generated outputs. Do not copy the entire development workspace into the clone.

## Commit and push

1. Enter a summary such as **Add Tracker V3 source and illustrated manual**.
2. Click **Commit to main**, or commit to your chosen branch if you are using a review workflow.
3. Click **Push origin**. If your branch is protected, publish a branch and open a pull request instead.
4. Use **Repository > View on GitHub** to inspect the uploaded README, source folders, manual link and license.

For later updates, **Fetch origin/Pull origin** before editing if the remote changed; review your changes, commit, then push. [Official commit/review instructions](https://docs.github.com/en/desktop/making-changes-in-a-branch/committing-and-reviewing-changes-to-your-project-in-github-desktop).

## Publish downloads through Releases

Open Tracker on GitHub in a browser, choose **Releases > Draft a new release**, select a tag/commit, add release notes, and attach:

- `Tracker-V3-win-x64.zip`
- `Tracker-V3-User-Manual.pdf`
- `Tracker-V3-source.zip` (optional convenience snapshot; GitHub also creates source downloads from the tag)
- `SHA256SUMS.txt`

The executable exceeds GitHub's regular Git-file limit, so keep it in a Release asset rather than committing it. Keep bundled license/notice files with redistributed binaries. See [PUBLISHING.md](PUBLISHING.md) for checksums, build commands and the final review checklist.

## Include the ready-to-run download
The downloads/ folder is intentional: commit its portable ZIP, README and SHA256SUMS.txt so visitors can use the main README download link immediately. The compressed ZIP fits GitHub's regular file limit. Keep the unpacked Tracker.exe and dist/release-assets folders out of the commit.
