TRACKER V3 — PORTABLE WINDOWS x64

Run Tracker.exe. No administrator rights, OCX registration, separately installed
.NET runtime, database server or external icons folder is required.
Keep the licenses folder with redistributed copies. PDF extraction runs locally
using bundled PdfPig; it needs no installed PDF reader or external executable.

LIBRARY AND PORTABILITY
By default the library folder is beside Tracker.exe. Library > New library creates
one; Open existing library opens an existing root; Show library folder opens it.
A custom location is remembered by tracker-settings.json beside the executable,
using a relative path where possible. No LocalAppData folder is used.
The library contains documents, chronicles, cabinets, JSON metadata, its map,
tracker-index.sqlite, tracker-view.json and tracker-import-settings.json.
Copy the whole library to transfer it. Close Tracker and finish Dropbox syncing
before opening it elsewhere. After an interrupted shutdown, retain index WAL/SHM
files until Tracker has reopened and closed cleanly.

TEMPORARY FILES AND DROPBOX
Tracker's disposable files use %TEMP%\TrackerV3: recordings, attachment/JSON
staging, and committed-deletion cleanup. Completed files are moved into the
library, reducing Dropbox activity while they are being prepared. Atomic moves
require the same drive; unavailable user TEMP storage or different-drive targets
fall back to staging beside the destination. No administrator rights are needed.
On normal exit Tracker removes its disposable session and retries pending cleanup.
File leases protect other running Tracker instances. Locked leftovers are retried
later; other applications' temporary files and unmarked folders are never cleaned.
PDF autofill processes text in memory. SQLite WAL/SHM files and uncommitted deletion
journals remain with the library for safe transactions. The bundled .NET runtime's
own extraction cache under %TEMP%\.net is managed separately and can remain.
Temporary destination locks receive bounded retries; persistent locks report an
error or pending cleanup without overwriting existing records or forcing access.

CREATE CONFIRMATION / UNDO
Create writes to the library immediately, using temporary storage for preparation.
Create and Create checked ask for confirmation before adding records. Declining
keeps your entries. Windows stay open after saving. Undo addition (Ctrl+Alt+Z)
removes the latest addition or complete batch, preserving original source files
and drafts for correction. All batches can be undone in reverse order.
Undo is only inside addition windows; closing one clears its history. No undo
files are stored. Recording metadata, notes and chronicles use the same behavior.
Undo asks for confirmation; changed, unavailable or locked files block the undo.
Filter fields join multiline pasted text into a single line.
NEW DOCUMENT / NEW CABINET
Both windows have Single document (or Single cabinet), Bulk import and Drag and
drop tabs. Alt+1 / Alt+2 / Alt+3 switch tabs; drafts and checks remain separate.
The library root is the initial source folder. Changing it is remembered for
future openings/restarts, separately per category, with portable relative paths.
If the saved location is unavailable, browsing falls back to the library.
New entries default Source to Internet. External documents/cabinets start with an
empty Author; autofill may suggest the publication's author. Notes, chronicles and
recordings use the default name configured in Settings, initially your Windows name.
The source-folder path is visible and editable. Ctrl+L focuses it; Enter/Go opens
it; Alt+Up opens its parent; F5 reloads. File lists support ordering by name,
modified/created date, type, size and bulk status. Alt+O focuses ordering; Alt+R
reverses it. Double-click a file or press Enter to open its original source.
Document bulk browsing defaults to PDFs; cabinet bulk browsing shows all types.

Check files, edit individual metadata, Autofill checked or Apply fields, then
Create checked. Drag files onto Documents/Cabinets to open the corresponding
Drag and drop tab; drop more onto its queue to combine files from other folders.
Repeated paths are queued once; identical names from different folders stay
separate. Folders and Tracker metadata companions are not imported as attachments.
Autofill suggests PDF metadata and copies max(1, min(10, page count - 2)) initial pages.
Details / keywords has no application character cap; TXT/MD autofill reads the complete text.
Manual edits are preserved. Scans need OCR, which is not bundled; failed extraction
permits manual editing. Review suggestions before saving.
New attachments are copied into category/YYYYMMDD with readable Title_Author_Year
names and numeric suffixes. Source files stay unchanged. The Date column is visible
but date is not editable; updating details preserves the original storage folder.
Added via is Single, Bulk or Unknown; missing values remain Unknown.
Stop/Esc during a batch finishes/stops current work safely and retains completed
imports. Failed files stay queued with a status explaining the problem.
Bulk shortcuts: Ctrl+Shift+A check all; Ctrl+Shift+U uncheck all; Ctrl+Shift+F
autofill; Ctrl+Shift+E apply fields; Ctrl+Shift+S create checked. Hover for hints.

ACTIVE FOLDERS AND LIVE TREE FILTER
Type above the tree to filter immediately. Include keywords sits beside the input
and is remembered per library in tracker-view.json across restarts (checked for
older settings). Uncheck it to match folder names only and keep keyword
groups collapsed in filtered results. Ctrl+Alt+K toggles it. Matching folders keep all their children for manual expansion. Only paths to
actual matches open automatically; unrelated descendants stay collapsed. Expand
all / Collapse all act on the current filtered tree; new input resets those toggles. No Enter or
button is required; only × to clear remains. Ctrl+Alt+F focuses the field. Esc, × or Ctrl+Alt+Backspace
clears it and restores the previous openings. Filtering only narrows the tree;
active document rules/results are retained even if the selected item is hidden.
Select a visible branch or keyword to apply its document rules normally.
Map edits/reloads clear the navigation filter.
Level labels L0 onward use Classic regular: Microsoft Sans Serif, 8.25 pt, navy,
regular weight, including L5, L10, L100 and beyond.
There is no configured 4/64-level cap. Ordinary system resources still bound size.
The original red K and gold key icons are embedded in Tracker.exe.
Expand all (Ctrl+Shift+X) / Collapse all (Ctrl+Shift+B) temporarily change openings.
The active button becomes Restore openings with the same shortcut. Clicking it
restores the previous mixture of openings and the original label. Saved normal
openings remain available after closing/reopening, even from a temporary view.
Tree edits: Ctrl+Ins root branch; Ins subbranch; Ctrl+K keyword; F2 rename; Del
remove tree item; Ctrl+Up/Down reorder; Ctrl+S save; Ctrl+R reload map.
Deleting a tree branch does not delete documents. Circular drag moves are rejected.
Legacy map.txt and expansion.txt can still be imported; JSON holds the modern map.

KEYWORDS, FILTER AND LIST FEEDBACK
Commas mean AND; semicolons mean OR. Separate Active Folder keyword entries mean
OR too. Example: radio, network; MIMO means (radio AND network) OR MIMO.
A branch uses its own keyword entries, not inherited/aggregated child rules.
The content Filter has its own AND/OR expression. In an Active Folder, the complete
keyword expression is ANDed with the complete Filter expression. Hover to read it.
Tabs retain their filter text; Documents retains its active folder/all-contents
choice. The header and status show the active path, keywords and filter.
Show all contents (Ctrl+Shift+F) clears current content filtering. Ctrl+F focuses
content Filter, Enter/Ctrl+Enter applies it, and F6 toggles the Documents folder.
List updates report phases, real processed/total counts and percentages when
known. Completion reads List updated — 100%, with result count and elapsed time.
Quick cached switches avoid flashing a progress bar. Idle ticks do not scan.
Startup/F5 show indexing progress; file notifications and a quiet five-minute
fallback reconcile changes. Search indexes metadata, including extracted details.
Result rows: Enter opens, Space checks, Ctrl+A checks visible rows, Ctrl+Shift+A
unchecks. Update details, Export checked and Delete checked are beneath details.
Export includes attachments only, without JSON, and protects matching filenames.
The Issue column shows No issue or a diagnostic. Red indicates unreadable metadata;
pink indicates missing attachments. Hover for details; review Issues after import.

JSON LIBRARIES AND INDEPENDENT ATTACHMENTS
Tracker V3 indexes *.tracker.json records directly. It has no alternate-format
processing, conversion warnings or migration checkpoints. Other files are left
alone unless explicitly selected for addition as an attachment. Missing Added via
values remain Unknown. Existing explicit Single/Bulk values are retained.
Each record owns an independent attachment. Existing shared links are separated
into copies, preserving record IDs, extra metadata and original file contents.
Missing shared sources retain a pending copy location and are copied independently
when they arrive. New imports always copy files. JSON updates are atomic, with one
rotating .bak; only the final record is kept per JSON and backups are not indexed.

DELETION
Delete checked permanently removes the JSON, its backup and owned attachment
after an explicit confirmation. Unrelated files are retained. There is no trash
checkbox. This cannot be undone in Tracker. Failed paired deletion restores files;
an interrupted uncommitted deletion is rolled back on the next load. Temporary
.tracker-delete-pending operation files are purged after success, not kept as trash.
Issues > Restore previously hidden records is only for records hidden by older
Tracker versions; it cannot recover files removed by the new permanent deletion.

OTHER CREATION / HELP
Settings (Ctrl+,), beside Refresh/Issues/Help, provides General, Library,
Files and folders, and About tabs. The initial personal author name comes from
Windows; a saved override applies to future notes, chronicles and recordings only.
Library checks the category folders and tree JSON without changing any files;
it reports tree validity, folder/keyword counts, levels and saved openings.
Files and folders uses a compact list. Select a row for its copyable full path
and purpose below. Locate opens Explorer and selects existing JSON, or shows the containing folder for a missing
file. Each category has a metadata-folder shortcut; open its date folders for the
attachment's *.tracker.json. Close Tracker before manually editing JSON.
The file catalog lists current library/TEMP operation.json recovery journals and
*.json.bak safety copies. Obsolete checkpoint files are not used or listed.
About includes the approved Tracker icon, Alphan Sahin, OpenAI Codex assistance,
the compilation timestamp in local time, and a copyable executable SHA-256 hash.
About also checks an embedded expected build-integrity hash against a freshly
calculated current value and reports Match, Changed or a missing/damaged reference.
It runs automatically whenever About is selected. This hash excludes only the
64-character embedded reference field; the separate full-file SHA-256 includes it
and has a different value. Release publishing stamps the reference automatically.
This is a change indicator, not digital signing or proof of publisher identity.
About explains both scopes: the full-file checksum covers every byte and is used
for independent verification with a separate trusted tool and published checksum.
The embedded Expected/Current pair excludes only the reference field; compare
those two values with each other. They normally differ from the full-file hash.

The New note split button creates a note by default; its arrow menu also offers
New chronicle. Ctrl+Shift+N creates a note and Ctrl+Shift+J creates a chronicle.
Both create text attachments. Pasted line breaks in Title, Author and other
single-line metadata fields become spaces; Details / keywords stays multiline.
New recording records WAV with
Windows audio support and adjustable rate, channels, bits and playback position.
Toolbar button names remain plain; hover for keyboard shortcuts and descriptions.
Refresh (F5), Issues (Ctrl+I) and Help (F1) are at the upper right. The library path
remains at the right side of the status bar. All data stays in the chosen library.






APPLICATION ICON
Tracker.exe and its windows use an embedded 3D connected-library icon: orange,
teal and navy books, with paired pages revealed through a rounded rectangular
inspection frame. The frame reveals connections without lens distortion.
The icon has Windows sizes from 16 to 256 pixels. No external icon file is needed.
The original tree K/key icons remain unchanged.
