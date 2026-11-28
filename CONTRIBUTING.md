# Contributing

Use a feature branch and describe the user-visible problem and result. See [development](docs/DEVELOPMENT.md) for build/test commands. Keep changes focused and preserve JSON record IDs, relative attachment paths and custom JSON properties.

Use only disposable copied/synthetic libraries when developing or testing. Never commit a personal library, real publications, absolute workstation paths, `tracker-settings.json`, SQLite indexes, temporary files or release executables. Samples in `examples/` are intentionally fictional and redistributable.

For changes affecting writes, verify inaccessible sources, collisions, locked files and interrupted operations. Do not replace safe transaction recovery with silent destructive cleanup. Keep Undo scoped to the current addition window and keep its source attachments untouched.

Run the relevant existing checks; run the full suite for broad data/model/search changes. Hardware microphone capture and Dropbox behavior across real machines still need appropriate manual checks. Update the manual and screenshots if user-visible behavior changes.

Contributions are provided under the repository's PolyForm Noncommercial 1.0.0 license. Preserve third-party notices. Do not include credentials or confidential documents in issues or test fixtures.
