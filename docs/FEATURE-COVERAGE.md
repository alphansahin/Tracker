# Manual feature coverage

The PDF and Markdown use the same 36-chapter source, `manual-content.json`. All figures are real Tracker controls with synthetic data. Full originals and proportional figures are in `images/` and `images/figures/`.

| Feature | Manual chapter | Screenshot(s) |
|---|---|---|
| First run, runtime/install requirements | 01 | 01-workspace |
| Main toolbar, panes, status/library path | 02 | 01-workspace |
| New/Open/Show library, root validation | 03, 28 | 02-library-menu, 03-new-library, settings-1 |
| Portable paths, moving machines, adjacent/custom root | 04 | settings-1 |
| Category counts and remembered views | 05 | 08-chronicles |
| Single document creation | 06 | 10-single-documents |
| Source browsing, source ordering, double-click open | 07 | 10-single-documents |
| Four-page PDF autofill, manual edits, score/review | 08 | 11-pdf-autofill |
| Bulk queue/checks/progress/stop/inaccessible source | 09 | 12-bulk-import |
| Selective shared-field propagation | 10 | 12b-apply-fields |
| Drag/drop from multiple directories, Explorer release | 11 | 13-drag-and-drop |
| Create confirmation without filename list | 12 | 14-create-confirmation |
| Window-local unlimited Undo and source preservation | 13 | 15-undo-ready, 16-undo-complete |
| Cabinets: single, bulk and drop | 14 | 17-single-cabinets, 17b-cabinet-bulk, 17c-cabinet-drop |
| Notes and chronicles, default author | 15 | 19-note-chronicle |
| Recording formats, playback, metadata, temporary audio | 16 | 18-recording |
| Metadata editing, stale edits, backups | 17 | 09-edit-details |
| Active Folder rules and combined path summary | 18 | 04-active-folder |
| Independent Filter AND/OR, semicolons, multiline paste | 19 | 05-content-filter |
| Live tree filter, Include keywords, retained children | 20 | 06-tree-filter |
| Branches, keywords, moving/deleting/reordering/saving | 21 | 07-collapse-tree, 01-workspace |
| Expand/collapse/Restore openings, embedded icons/depth | 21 | 07-collapse-tree |
| Indexed search, caching, list and scan progress | 22 | 22-indexing-progress |
| Result selection/checks/sorting and attachment-only export | 23 | 20-checked-records |
| Permanent paired deletion and transaction recovery | 24 | 21-delete-confirmation |
| Issue column/colors, unavailable files, invalid metadata | 25 | 23-issue-highlights |
| Issues, old hidden flags, Help | 26 | 24-issues, 25-help |
| Settings General/default name | 27 | settings-0 |
| Settings Library/read-only validation | 28 | settings-1 |
| Settings file catalog and Locate | 29 | settings-2 |
| Record/tree/view/import JSON schema and manual navigation | 30 | settings-2 |
| About icon/credits/compile date and two hash scopes | 31 | settings-3 |
| TEMP lifecycle, leases, Dropbox and volume fallback | 32 | settings-2 |
| Locks, long names, malformed JSON, cleanup recovery | 33 | 24-issues |
| Keyboard reference and context distinctions | 34, 35 | 25-help, addition footer |
| Source build/test/manual regeneration/release workflow | 36 | main toolbar; accompanying DEVELOPMENT/PUBLISHING guides |

OS-owned folder pickers and external file viewers are described rather than reconstructed as custom Tracker dialogs. Audio controls are shown without claiming a physical microphone recording test. Full attachment content is not indexed automatically: only record metadata, including extracted text saved in Details, is searched.
