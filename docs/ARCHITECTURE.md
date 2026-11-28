# Architecture and data guide

Tracker V3 is a C# WinForms desktop application targeting `net9.0-windows`. The release is self-contained x64. It calls Windows SQLite (`winsqlite3.dll`) and recording APIs (`winmm.dll`); PdfPig is bundled. No OCX or server is used.

## Authoritative data

```
library/
  documents/YYYYMMDD/attachment.pdf
  documents/YYYYMMDD/attachment.pdf.tracker.json
  chronicles/YYYYMMDD/entry.txt[.tracker.json]
  cabinets/YYYYMMDD/reference.ext[.tracker.json]
  active-folders.tracker-map.json
  tracker-view.json                 # created when preferences are saved
  tracker-import-settings.json      # remembered source folders
  tracker-index.sqlite              # rebuildable library-relative search cache
```

The bracket notation above denotes separate attachment and metadata files, not literal brackets in filenames. `tracker-settings.json` lives beside the executable and holds its library locator and default personal author. It is not part of the public package.

Record metadata version 1 has a `Records` array with one current record. Stable `Id` and relative `Attachment` are essential. Date is the addition folder date; Year is publication year. `AddedVia` is Single/Bulk for new additions or Unknown when unspecified. Multi-record JSON keeps its final array entry. Backups are `*.json.bak`, not separate active records. Unknown custom root properties are retained as inert JSON. There is no AFD conversion in this release.

The tree uses `Version`, `Roots` and nodes with `Id`, `Title`, `Expanded`, `KeywordsExpanded`, `Keywords`, `Children`. Folder paths organize navigation; a selected branch uses its own keyword rows, not inherited ancestor rules. The separate old `map.txt`/`expansion.txt` tree importer remains available when a JSON map is absent.

## Search and views

Metadata is indexed into SQLite records and Unicode-aware trigram candidate tables. Queries check substring conditions after candidate intersection. Commas form AND groups; semicolons and separate rule rows form OR alternatives. An Active Folder group is ANDed with the independent Filter group. Search is over metadata, including PDF text copied into Details, not every attached file's complete contents.

Revision-aware caches reuse results, counts, parsed payloads and sorted virtual grids. Category views keep their selection/scroll position; changed records invalidate relevant cached data. Watcher events are debounced, with a quiet fallback reconciliation check. UI progress is throttled and read/issue results are cached for row painting.

## Writes, Undo and deletion

Imports validate/open source files before creating destination metadata. Attachments are copied; existing ones are not overwritten. Generated names are shortened safely with numeric collision suffixes. JSON replacements are flushed and atomic, retaining one rotating backup.

Addition windows hold lightweight in-memory receipts for their own successful additions. Each operation is one batch, with no fixed count cap. Create writes immediately. Undo preflights all receipts against JSON/attachment hashes and attributes, then uses transactional paired deletion. Source files and drafts remain; closing the window ends its Undo history. There is no undo JSON store.

Normal deletion permanently removes metadata, backup and owned attachment. `.tracker-delete-pending/<operation>/operation.json` supports rollback before commitment. After commitment, cleanup can move to `%TEMP%/TrackerV3/committed-deletions`; locked leftovers are retried. Pending journals must not be edited manually. Shared attachment links are repaired into independently owned copies; unavailable sources keep pending-copy information.

## Temporary files and privacy

Owned leased sessions under `%TEMP%/TrackerV3` hold recordings and staging. The same-volume rule may require a destination-side fallback. SQLite transaction files and uncommitted recovery journals stay beside library data; a separate `%TEMP%/.net` runtime cache may remain. Cleanup is scoped to Tracker-owned sessions and protects active instances. Cloud synchronization is supported for moving a closed collection, not simultaneous multi-user database writes.

No external metadata/autofill service is used. Launching an attachment delegates to its Windows file association, which can have its own behavior. See the [manual](Tracker-V3-User-Manual.pdf) for recovery and user procedures.
