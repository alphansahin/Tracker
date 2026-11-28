# Tracker V3 - illustrated user manual

28 November 2026. Created by Alphan Sahin; development assistance: OpenAI Codex.

[Download the PDF](Tracker-V3-User-Manual.pdf). Screenshots use synthetic examples and normalized display paths. Window figures retain their native aspect ratios and relative screen sizes at one consistent scale. The project is source-available for permitted noncommercial use under [PolyForm Noncommercial 1.0.0](../LICENSE).

## 01. Start in five minutes

<img src="images/figures/01.png" width="760" alt="Start in five minutes">

[Full screenshot](images/01-workspace.png)

Tracker V3 keeps document attachments and their searchable descriptions together in a portable library. Use Documents for publications and general records, Chronicles for dated writing, and Cabinets for other reference attachments. Active Folders are saved keyword views, not physical storage folders.

The x64 portable download runs on Windows 10/11 without administrator rights, OCX registration, a database server or a separately installed .NET runtime. Development tools are needed only to rebuild the program. Extract the complete ZIP into a writable folder; do not run it from inside the ZIP.

1. Run Tracker.exe. On a clean first launch, an adjacent library folder is used.
2. Use Library > New library to create a named library, or Open existing library to select an existing JSON library root.
3. Choose New document, select a file, enter details, then Create and confirm.
4. Select a record to read its details. Double-click or press Enter to open its attachment.
5. Try a Filter or select an Active Folder. Use Show all contents to clear the current view.

> All examples and screenshots in this manual use fictional demo records. Display paths are normalized to C:\Tracker; your actual paths and compile date will differ.

## 02. Find your way around the workspace

<img src="images/figures/02.png" width="760" alt="Find your way around the workspace">

[Full screenshot](images/01-workspace.png)

The top toolbar contains the Library menu and direct New document, New recording, New cabinet and New note actions. The arrow beside New note also offers New chronicle. Settings, Refresh, Issues and Help are at the upper right.

The left pane is the Active Folders tree. The upper right pane contains category tabs, the current keyword/filter summary and the record list. The content Filter sits directly below that list; it applies to the selected category. Details and record actions occupy the lower right pane.

The status bar reports list/index stages and completion. The library path is always shown at its right. Hover buttons for the action and shortcut. The toolbar keeps short captions, while many other buttons show their shortcuts in parentheses.

1. Click a category tab to change the record type. Counts show totals, or visible/total when filtered.
2. Drag splitters to give more space to the tree, list or details. Use the list scrollbars for columns beyond the visible area.
3. Use Tab and Shift+Tab to navigate controls; ordinary Windows copy/paste and arrow navigation remain available.

> Selecting a row and checking its box are different: selection displays details; checks choose records for export or permanent deletion.

## 03. Create, open and locate libraries

<img src="images/figures/03.png" width="392" alt="Create, open and locate libraries">

[Full screenshot](images/03-new-library.png)

The Library menu separates creation from opening an existing collection. New library asks for a parent directory and a new folder name. It refuses an existing destination instead of overwriting it. Open existing library expects the root that contains category folders or recognized Tracker files, not one individual PDF or date folder.

Show library folder opens the current root in File Explorer. You can also pass a library directory as the first command-line argument to Tracker.exe. Settings > Library provides the same New/Open/Show actions together with read-only validation.

1. Open Library > New library (Ctrl+Shift+L), choose the parent and enter a name. Review the destination preview, then Create.
2. To reopen a collection, choose Open existing library (Ctrl+O) and select its root. An empty unrelated directory is rejected.
3. Confirm the root on the right side of the status bar before adding or deleting records.

> Tracker V3 reads *.tracker.json metadata only. It does not read or convert old AFD document metadata. The earlier version must complete that transition before the JSON library is used here.

## 04. Portable layout and moving computers

<img src="images/figures/04.png" width="472" alt="Portable layout and moving computers">

[Full screenshot](images/settings-1.png)

A convenient layout is Tracker.exe beside a library subfolder. The executable-folder tracker-settings.json remembers your chosen root, using a relative location whenever possible. A custom library elsewhere is supported; paths on different drives may need to be selected again on another computer.

Inside the library, attachment links and indexed metadata paths are relative. The search index moves with the collection and can be reused even when its absolute root changes. Startup still checks for changed files; a change of computer alone is not a reason to rebuild every record.

Copy the complete library, including its documents, chronicles, cabinets, tree JSON and SQLite index. The application folder and the library may be moved separately when you deliberately reselect the root. The portable executable needs its license files, but no external icons folder.

1. Close Tracker before copying a collection or switching computers.
2. Allow cloud synchronization to finish, then open the same root on the other machine.
3. If a custom root is unavailable, select the correct existing library rather than initializing a replacement.

> Synchronizing the same library is not simultaneous multi-user database collaboration. Avoid editing the collection on multiple computers at the same time.

## 05. Documents, Chronicles and Cabinets

<img src="images/figures/05.png" width="760" alt="Documents, Chronicles and Cabinets">

[Full screenshot](images/08-chronicles.png)

Documents usually holds papers, PDFs and notes. Chronicles holds journal-style entries. Cabinets holds supporting attachments, configurations and reference material. All three categories use the same core record fields and indexed metadata filtering.

Each category remembers its content Filter and result view. Documents also retains whether you were using an Active Folder or all contents when you switch to Chronicles or Cabinets and back. Category changes reuse cached lists rather than reconstructing every row.

The Date column is the addition date used for the storage folder, in YYYYMMDD form. It is not the publication year and is not offered as an editable entry field. Added via is Single or Bulk for new records; unspecified older metadata remains Unknown.

1. Use the category tabs to select the collection to view.
2. Read the path/keyword summary above the list to understand what is active.
3. Use Show all contents when you want to clear the current category Filter and, in Documents, leave its Active Folder view.

> A zero visible count may reflect a Filter, not an empty library. Always check the current view summary.

## 06. Add a single document

<img src="images/figures/06.png" width="760" alt="Add a single document">

[Full screenshot](images/10-single-documents.png)

New document (Ctrl+N) opens the addition window first, without forcing a separate file picker. The Single document tab combines a folder tree and file list with a metadata editor. The full source directory stays visible. Its initial location is the library; your later source-folder choice is remembered for the next opening.

Select an actual source attachment. Title initially follows the filename, Author starts empty for external documents, and Source defaults to Internet. Edit the fields, optionally use Autofill, and choose Create. A confirmation appears before any record is added. A successful addition leaves the window open for Undo or more work.

1. Navigate the folder tree, or paste a directory into the source path and use Go/Enter. Ctrl+L focuses the path; Alt+Up opens its parent.
2. Select the source file and complete Title, Author, Year, Venue, Source, review, score and details as needed.
3. Press Create (Ctrl+S), review the count/category/library prompt and confirm.
4. Use Undo addition to correct a mistake, or Close to keep completed additions.

> Tracker copies the attachment into the library; the external source remains in its original location. Merely selecting a file does not import it.

## 07. Browse, order and inspect source files

<img src="images/figures/07.png" width="760" alt="Browse, order and inspect source files">

[Full screenshot](images/10-single-documents.png)

The source browser supports a typed path, folder tree, file list and ordering controls. The PDFs only checkbox restricts which candidates are displayed; clear it for other supported attachment types. Cabinet browsing starts with all file types visible.

Use Order to choose Name, Date modified, Date created, File type or Size. Bulk browsing also offers Status. Reverse the direction with Ascending/Descending or Alt+R; Alt+O focuses Order. Clicking a source-list column header orders by that field. Selection, checks and drafts are retained when ordering changes.

Double-click a file or press Enter while it is selected to open the original in its associated application. This does not add it or discard its current draft. A missing association or unavailable file is reported rather than silently importing an empty attachment.

1. Select different files to keep a separate draft for each during this window.
2. Use F5 to refresh the displayed folder after changing files externally.
3. Review the visible source directory before selecting a similarly named file.

> Changing the remembered source folder is separate from changing the library. The status bar in the main window identifies the library.

## 08. PDF autofill and editable metadata

<img src="images/figures/08.png" width="760" alt="PDF autofill and editable metadata">

[Full screenshot](images/11-pdf-autofill.png)

Autofill is optional and local. It uses bundled PdfPig to suggest available publication fields and copy selectable text from the first four PDF pages into Details / keywords. Shorter PDFs contribute their available pages. No installed PDF reader, remote service or additional runtime installation is required.

Embedded PDF metadata can be incomplete or wrong. Review suggestions, especially author, year and venue, before Create. Manual edits are protected during asynchronous autofill. A damaged or image-only PDF may provide little or no useful text; manual entry remains available. This is text extraction, not OCR.

Title, Author and other single-line metadata inputs normalize multiline pasted text to one line. Details / keywords stays multiline. Review supports Unreviewed, Abstract, Skim and Read. Score may be blank, a dash, or an integer from 0 to 100.

1. Select a PDF and check Autofill from selected file (Alt+F).
2. Wait for the inline result, then inspect and correct the proposed fields.
3. Use Clear keywords (Alt+K) for Details only, or Clear entries (Alt+A) to reset editable values.
4. Create only after reviewing the result. Autofill alone does not add a record.

> Text copied into Details becomes searchable metadata; Tracker does not continuously full-text-index every page of each attached PDF.

## 09. Bulk import from folders

<img src="images/figures/09.png" width="760" alt="Bulk import from folders">

[Full screenshot](images/12-bulk-import.png)

Bulk import is the second tab (Alt+2) in New document and New cabinet. Check candidates, select each one to review its draft, and import the checked queue. Checks and drafts can span source folders during this window. PDFs only starts enabled for Documents and can be cleared.

Autofill checked reads the selected PDFs in the background while preserving protected manual fields. Create checked adds only checked, not-yet-imported entries. Source access is tested before destination files are created: missing, locked or inaccessible sources are skipped and their status explains why.

During work, progress appears in the window. Stop (Esc) finishes the current file; successful additions remain saved, while remaining files can be resumed. Undo treats each Create checked operation as one batch, including the successful part of a stopped operation.

1. Check files in one or more folders. Check all applies to the displayed folder; Uncheck all clears the queued checks.
2. Select candidates to review their individual fields. Use Autofill checked or Apply fields when useful.
3. Choose Create checked (Ctrl+Shift+S), review its confirmation and wait for the outcome.
4. Inspect each unsuccessful Status and correct the source or details before retrying.

> Already imported entries are not silently re-added. There is no fixed 20-file or 20-batch cap.

## 10. Apply shared fields without overwriting everything

<img src="images/figures/10.png" width="271" alt="Apply shared fields without overwriting everything">

[Full screenshot](images/12b-apply-fields.png)

Apply fields copies selected values from the currently displayed draft to checked, not-yet-imported drafts. It is useful when several publications share a venue or source, or when a batch of cabinets needs the same description prefix. It does not edit records already saved in the library.

You explicitly choose which fields to propagate. Leave Title unchecked when titles should remain distinct. Leave Author, Year or Details unchecked when those values differ between documents. Unchecked fields keep their per-file draft values. The addition date is not a shared editable field.

1. Select a queued file with the values you want to reuse.
2. Open Apply fields (Ctrl+Shift+E).
3. Check only the metadata fields that should be copied, then Apply.
4. Select several target drafts afterward to verify the result before Create checked.

> Apply fields changes drafts, not source documents and not the existing saved catalog. Use Update details for an existing record.

## 11. Drag files from different directories

<img src="images/figures/11.png" width="760" alt="Drag files from different directories">

[Full screenshot](images/13-drag-and-drop.png)

The third addition tab is Drag and drop (Alt+3). Drag files from one or several Explorer directories onto this queue, or drop onto the main Documents/Cabinets list to open the corresponding addition window on this tab. Chronicles does not accept this attachment drop workflow.

Tracker returns control to Explorer before opening the modal review window. You can continue browsing or close the Explorer folder. The queue shows full source paths, so equal filenames from different directories remain distinguishable. Repeated paths are queued once; folders and Tracker metadata companions are excluded.

Queued items have individual drafts and checks. Autofill checked, Apply fields and Create checked work like the folder-based batch workflow. Added via is Bulk for drop batches, even if the current queue contains only one attachment.

1. Drop source files, review their paths and check the entries to import.
2. Select each file to complete its fields; double-click opens its original source.
3. Use Create checked, confirm, and inspect the outcome. Undo remains available within this window.

> A drop queues files; it does not itself import them. Your source files remain untouched.

## 12. Confirm Create before writing

<img src="images/figures/12.png" width="235" alt="Confirm Create before writing">

[Full screenshot](images/14-create-confirmation.png)

Create and Create checked ask for confirmation before the addition begins. The prompt deliberately stays short: it shows the number of records, category and destination library, followed by a reminder to finish the details. It does not list every title or filename.

No is the safe default. Declining keeps your entries and checks available and does not add the selected records. Choose Yes only after verifying that the root is correct and the metadata is ready. The confirmation applies to documents, cabinets and the metadata stage of recordings, notes and chronicles.

Create saves directly into the library when confirmed. Temporary storage is used to prepare files safely; records are not held until Close. A successfully saved record can be undone while its addition window remains open.

1. Read the count and category.
2. Verify the library root.
3. Choose No to return to drafts, or Yes to begin the addition.

> Closing the addition window keeps completed additions and discards its Undo history. It is not a separate commit step.

## 13. Undo additions while the window is open

<img src="images/figures/13.png" width="760" alt="Undo additions while the window is open">

[Full screenshot](images/15-undo-ready.png)

Undo addition (Ctrl+Alt+Z) appears only in addition windows. It reverses the latest successful addition from that window; each bulk/drop operation is one undo batch. Repeated Undo steps work in reverse order without a fixed history cap. A new window never inherits an earlier window's Undo history.

After confirmation, Undo removes the newly added JSON and its owned attachment copy from the library. Original external source files remain untouched. The current drafts and affected checks are restored for correction and another Create. A recording's temporary source remains available until its metadata addition window closes.

The entire batch is checked before deletion. Metadata hashes, attachment size/time and attachment SHA-256 must match the saved receipts. Changed, missing or locked files block Undo rather than risk deleting later edits. Undo uses the same transactional deletion/recovery system as permanent library deletion.

1. Choose Undo addition and confirm the affected addition/batch.
2. Correct the retained drafts; review checked entries before creating again.
3. Close only when you are ready to keep the additions and lose this window's Undo history.

> Undo is not a general restore system. It cannot undo permanent Delete checked or restore additions after this window closes.

## 14. Add cabinets and supporting attachments

<img src="images/figures/14.png" width="760" alt="Add cabinets and supporting attachments">

[Full screenshot](images/17-single-cabinets.png)

New cabinet (Ctrl+Shift+C) provides Single cabinet, Bulk import and Drag and drop tabs. Use it for supporting reference files, configurations or other attachments you want to track separately from publications. The target category is locked to Cabinets.

Cabinets share metadata, optional text/PDF autofill, source browsing, per-file drafts, shared-field application, confirmation and window-local Undo with Documents. Author starts empty for external attachments and Source defaults to Internet. The source-folder preference is remembered separately for Documents and Cabinets.

All file types are shown initially in the cabinet browser. PDFs only is available if you want to narrow candidates. As with documents, saving copies the source into cabinets/YYYYMMDD and writes one current JSON record beside the attachment.

1. Choose New cabinet and select the appropriate tab.
2. Select or queue source files and complete their individual descriptions.
3. Create or Create checked, confirm the destination and review statuses.
4. Use Undo for corrections before closing.

> A cabinet is a record category; adding one does not change the Active Folders hierarchy.

## 15. Write notes and chronicles

<img src="images/figures/15.png" width="415" alt="Write notes and chronicles">

[Full screenshot](images/19-note-chronicle.png)

The New note split button defaults to a note. Its arrow menu offers New note and New chronicle; choosing a chronicle does not change the default note action. Notes use Documents; chronicles use Chronicles. Neither requires an existing attachment file.

Enter a title and the writing in Details / keywords. Creating the record also writes a text attachment in the library. The initial author comes from Settings, whose initial default is the Windows user name. The About credit name does not set this default.

The creation editor supports confirmation and local Undo. It stays open after saving; Undo re-enables the entries so you can correct them and create again. Closing keeps completed additions and ends Undo. For an already saved record, Update details edits metadata; opening its attachment is a separate action.

1. Use Ctrl+Shift+N for a note or Ctrl+Shift+J for a chronicle.
2. Complete the text and any useful metadata, then Create and confirm.
3. Use Undo if necessary before closing the editor.

> Do not assume metadata editing rewrites an existing attachment's contents or filename. The stored description and the attached file are separate objects.

## 16. Record audio and enter its metadata

<img src="images/figures/16.png" width="368" alt="Record audio and enter its metadata">

[Full screenshot](images/18-recording.png)

New recording (Ctrl+Shift+R) opens Windows audio controls. Choose the sample rate, resolution and mono/stereo format before starting. Record begins capture; Stop ends recording or playback. The slider chooses the playback starting position in milliseconds.

Use recording saves the captured audio into Tracker's temporary session and opens a metadata creation editor. Complete its title, author, details and review information, then Create and confirm to copy audio into the library. This metadata window provides Undo and remains open after saving.

Undo removes the saved library record/copy and allows another Create from the temporary audio while the metadata window remains open. Closing the recording workflow removes its disposable source audio; completed library additions remain. Your microphone device/permissions must be usable by Windows.

1. Choose format, then Record (Ctrl+R).
2. Stop (Ctrl+T), then optionally Play (Ctrl+P) from the slider position.
3. Choose Use recording (Ctrl+S), complete the metadata and Create.
4. Check the saved result before closing its addition window.

> This manual's screenshots show the actual controls; physical microphone capture depends on your device and was not exercised by the documentation harness.

## 17. Update details, review and score

<img src="images/figures/17.png" width="415" alt="Update details, review and score">

[Full screenshot](images/09-edit-details.png)

Select a result and choose Update details (Ctrl+E). The editor updates the selected record's title, author, year, venue, source, review state, score and Details / keywords. Added via is informational. Date remains the original storage/addition date.

Unreviewed, Abstract, Skim and Read express review progress. Score accepts blank, a dash, or 0-100. A pasted multiline title/author is joined into a single line; Details retains its line breaks. Saving metadata preserves the attachment link and does not automatically rename or move the underlying file.

Tracker checks the metadata hash before saving. If the JSON changed externally after you opened the editor, refresh and review it instead of overwriting another change. JSON writes use a rotating .bak safety copy; that backup is not another visible record.

1. Select one row, open Update details and change the required fields.
2. Save with Ctrl+S, or cancel with Esc.
3. Confirm the updated details and filter results in the main window.

> The addition-window Undo feature does not provide a history of ordinary metadata edits. Use backups and careful manual recovery when necessary.

## 18. Use Active Folders as saved keyword views

<img src="images/figures/18.png" width="760" alt="Use Active Folders as saved keyword views">

[Full screenshot](images/04-active-folder.png)

An Active Folder is a saved set of keyword rules applied to Documents. Selecting a branch uses that folder's own keyword rows; selecting one keyword leaf uses that entry. The header shows the path and complete expression so you can distinguish an Active Folder view from all contents.

Folder paths organize projects and topics. Ancestor names or ancestor keyword rows are not automatically extra conditions. Matching is against searchable record metadata, which can include extracted PDF text saved in Details. Moving a tree branch does not move document files.

The content Filter is an additional independent expression. In Active Folder mode the entire folder expression is ANDed with the entire Filter expression. Switching to Chronicles/Cabinets and back preserves the remembered Documents mode and Filter.

1. Select an appropriate folder or keyword entry in the tree.
2. Read the active path and keyword summary above the list.
3. Enter a Filter to narrow those results further, or choose Show all contents to leave the folder view.

> An Active Folder with no keyword rows does not acquire conditions merely from its name.

## 19. Combine AND and OR conditions

<img src="images/figures/19.png" width="760" alt="Combine AND and OR conditions">

[Full screenshot](images/05-content-filter.png)

Use commas for AND and semicolons for OR. For example, wireless, network; MIMO means (wireless AND network) OR MIMO. Separate Active Folder keyword rows are OR alternatives too. Terms in one AND group may match different metadata fields of the same record.

An uninterrupted phrase such as reliable wireless is one substring term, not two automatically separated words. Type commas to require separate terms. The words AND and OR and parentheses are not a separate query language; the header displays parentheses to explain how commas and semicolons were grouped.

The content Filter works independently in every category. In Documents with an Active Folder selected, folder rules and Filter rules stay separate and are combined by AND. Multiline text pasted into a Filter becomes one line while preserving its contents. Hover the Filter field or a keyword for syntax hints.

1. Try radio, network for records containing both terms.
2. Try radio; MIMO for either alternative.
3. Select an Active Folder, then apply a Filter and inspect the combined header.

> Search covers metadata substrings, not hidden text in arbitrary attachment pages. Save useful extracted text into Details if it should be searchable.

## 20. Find folders as you type

<img src="images/figures/20.png" width="760" alt="Find folders as you type">

[Full screenshot](images/06-tree-filter.png)

The narrow input above the Active Folders tree is a navigation filter. It updates as you type and is separate from the document content Filter. It finds branch names and, when Include keywords is checked, keyword text. That preference is saved with the library and restored on reopening.

Only paths leading to actual matches open automatically. Matching folders retain their complete children so you can expand them manually; the filter does not permanently cut the tree. When keyword inclusion is off, keyword groups do not automatically open for keyword-only matches.

Changing this tree filter does not change the currently applied document rules or results. A selected folder can remain active even if the navigation filter temporarily hides it. Clear restores the normal openings; map editing/reloading clears this temporary navigation view.

1. Use Ctrl+Alt+F to focus the tree filter and type a name.
2. Toggle Include keywords with its checkbox or Ctrl+Alt+K.
3. Expand matching branches if needed; Expand all/Collapse all applies to the filtered view too.
4. Clear with the x button, Esc in the field, or Ctrl+Alt+Backspace.

> Use the content Filter below the list when you want to filter records rather than navigate the tree.

## 21. Edit the tree and restore openings

<img src="images/figures/21.png" width="760" alt="Edit the tree and restore openings">

[Full screenshot](images/07-collapse-tree.png)

Branch inserts a root; Subbranch inserts beneath the selected branch. Keyword adds an entry to the selected folder. Rename, Delete, Up and Down affect the selected tree item. Tree Delete removes organizational rules only, never document attachments.

Drag a branch onto another branch to reparent it; circular structures are rejected. Drag a keyword to a folder or its Keywords group to move the rule. Level labels are generated from L0 onward without a configured depth cap; the K and gold key icons are embedded.

Expand all and Collapse all are reversible temporary views. The active button becomes Restore openings; clicking it restores the previous mix of open/closed branches. Those normal openings are preserved when saved or when Tracker closes during a temporary expanded/collapsed view.

1. Create and organize branches, then add useful keyword rows.
2. Use Save (Ctrl+S) to persist map changes.
3. Use Reload map only when you want the saved version instead of current edits.
4. Use Restore openings to return from a temporary tree view.

> Importing an old map.txt/expansion.txt tree is separate from unsupported AFD document conversion. See the JSON/recovery chapter before replacing a map.

## 22. Indexing, progress and responsive views

<img src="images/figures/22.png" width="760" alt="Indexing, progress and responsive views">

[Full screenshot](images/22-indexing-progress.png)

Tracker stores a rebuildable metadata-search index as tracker-index.sqlite inside the library. Startup can display saved results before its background verification completes. Refresh (F5) scans for changed metadata, updates records and reconciles attachment availability.

The status bar reports the current stage: scanning categories, checking metadata, reading candidates, sorting/displaying or checking attachments. When a total is known it shows processed/total and percentage; an unknown-total stage is described without inventing a percentage. List updates finish at 100%.

Repeated indexed queries and category switches reuse caches. File notifications are debounced, and unchanged idle timer ticks do not scan the whole library. A slower reconciliation check covers missed notifications. Source content copied into Details can make the first index larger, while selective filters remain indexed.

1. Watch the stage and percentage before concluding that Tracker is idle or stuck.
2. Hover clipped status text for its complete message.
3. Use Issues after an indexing problem; do not delete the library to repair a search cache.

> An index is a cache, not the authoritative document collection. Close Tracker before replacing an index or copying database transaction files.

## 23. Select, check, sort and export records

<img src="images/figures/23.png" width="760" alt="Select, check, sort and export records">

[Full screenshot](images/20-checked-records.png)

Click a row to select it and read Details. Click its checkbox or press Space to include it in a checked action. Ctrl+A checks visible results; Ctrl+Shift+A clears their checks. Filters determine what is currently visible, so confirm the count before acting on a subset.

Click a results column header to change ordering; click again to reverse. Date is addition/storage date, Year is publication year, and Issue can help group problem records. Sorting does not rewrite JSON or rename attachments. The list uses compact rows and virtual rendering for large collections.

Export checked (Ctrl+Shift+E) asks for a destination folder and exports attachment files only. JSON metadata is excluded. Name collisions receive safe suffixes rather than overwriting a destination file. Export is a copy operation and does not remove the library record.

1. Filter to the desired set and check the correct records.
2. Choose Export checked and select the destination folder.
3. Inspect the exported attachments in File Explorer.

> Export is not a complete library backup. To transfer all metadata, tree rules and preferences, copy the entire closed library.

## 24. Delete checked records permanently

<img src="images/figures/24.png" width="357" alt="Delete checked records permanently">

[Full screenshot](images/21-delete-confirmation.png)

Delete checked (Ctrl+Shift+D) opens an explicit permanent-deletion confirmation. Confirming removes each selected record's JSON metadata, its backup and its independently owned attachment from the library. There is no normal Tracker trash and no post-close Undo for this operation.

Deletion stages paired files transactionally. A failure before commitment attempts rollback. An interrupted uncommitted operation is recovered on the next load. Committed staging is removed, preferably through Tracker's temporary cleanup area; temporary Windows or sync locks may delay physical cleanup and appear in Issues.

Each record owns an independent attachment copy. If shared-link repair has not completed, Tracker stops deletion rather than delete another record's attachment. Fix the indexing issue first. Original external files previously copied into the library are outside the deletion set.

1. Review the checked rows and count carefully.
2. Choose Delete checked, then read the confirmation.
3. Cancel if uncertain; otherwise choose Delete permanently.
4. If cleanup is pending, close file viewers or let syncing finish, then Refresh.

> Addition-window Undo and permanent Delete checked are different. Keep backups for data you may later need to recover.

## 25. Read issue colors and diagnose problems

<img src="images/figures/25.png" width="760" alt="Read issue colors and diagnose problems">

[Full screenshot](images/23-issue-highlights.png)

Healthy records show No issue. Unreadable metadata rows are red and may display the last successfully indexed details. Missing/unavailable attachments are pink. Metadata errors take color priority if several problems affect the same row; selected rows retain a darker issue color.

Hover any cell for the affected files, all detected problems and recovery guidance. A malformed metadata file that has never been indexed has no cached row to highlight, so always check Issues after an index failure. Issue information is cached for painting rather than re-reading files on every mouse movement.

Restore an unavailable attachment, finish cloud download/sync, or repair malformed JSON from a backup as appropriate. Refresh then updates availability and row colors. A file unavailable during addition is skipped rather than becoming a blank record.

1. Use the Issue column and hover text to identify the failure type.
2. Open Issues (Ctrl+I) for the complete last-refresh report.
3. Resolve the underlying file problem, then press F5.

> A red cached row is not proof that the on-disk JSON is safe. Resolve the reported metadata problem before editing or deleting it.

## 26. Issues, legacy hidden records and Help

<img src="images/figures/26.png" width="547" alt="Issues, legacy hidden records and Help">

[Full screenshot](images/24-issues.png)

Issues reports problems from the latest library refresh. Typical messages cover unreadable metadata, unavailable attachments, long paths, independently owned attachment copies still pending, or committed deletion cleanup awaiting release of a file lock.

Restore previously hidden records is only for the older hidden-record flag. It is not a trash browser and cannot recover files removed by current permanent deletion. Its confirmation should be used only when you understand why those old records were hidden.

Help (F1) describes the main workflow and lists context-sensitive button shortcuts. Hover hints are often the quickest reference: they explain syntax, operation scope and keyboard support without expanding toolbar captions.

1. Read the complete Issues message, including its path.
2. Check file availability or finish syncing before retrying.
3. Use Refresh to generate an updated report after correction.
4. Use Help for the current action/shortcut reference.

> Do not use Restore previously hidden records as a workaround for corrupt JSON or missing attachments. Those require file-level repair.

## 27. Settings: default user name

<img src="images/figures/27.png" width="472" alt="Settings: default user name">

[Full screenshot](images/settings-0.png)

Open Settings (Ctrl+,) at the upper right. General sets the default Author for new notes, chronicles and recordings. Initially it is the Windows user name. The creator's name in About is an attribution, not a default author setting.

External documents and cabinets begin with an empty Author in single, bulk and drop workflows. PDF autofill may suggest the publication author. Changing the personal default does not rewrite existing records.

Save persists the preference in tracker-settings.json beside Tracker.exe. Cancel leaves the saved preference unchanged. The application folder must be writable to remember settings; normal user-writable portable folders avoid administrator permission requirements.

1. Open Settings > General.
2. Enter the name you want for future personal writing and recordings.
3. Save (Ctrl+S), or Cancel (Esc) to discard the change.

> The public package includes no personal tracker-settings.json. A fresh user therefore starts from their own Windows name.

## 28. Settings: library health and navigation

<img src="images/figures/28.png" width="472" alt="Settings: library health and navigation">

[Full screenshot](images/settings-1.png)

The Library tab shows the current root and read-only folder/tree diagnostics. It checks whether a root is recognized, whether expected category folders exist, and the tree map's version/structure. Tree counts include folders, keyword rows, hierarchy depth and saved openings.

These checks do not repair files, import a map or validate every attachment. Missing or malformed tree JSON is reported without overwriting it. Issues and Refresh cover record/index failures. This distinction lets you inspect a questionable library without silently normalizing its tree.

New library and Open existing library in Settings save the name preference before opening the library chooser. Show library folder opens the existing root. The main toolbar Library menu exposes the same operations.

1. Confirm the displayed library root.
2. Read validation messages before changing a tree file manually.
3. Use Files and folders > Locate to inspect the relevant JSON.

> A valid tree is not a complete guarantee that every attachment or database page is healthy. Use backups and Issues alongside these diagnostics.

## 29. Settings: locate every active data file

<img src="images/figures/29.png" width="472" alt="Settings: locate every active data file">

[Full screenshot](images/settings-2.png)

Files and folders presents a compact catalog. Select a location to see its complete copyable path and purpose below, then Locate (Ctrl+L). Double-clicking a row locates it too. An existing JSON is selected in Explorer; a missing optional file opens its containing directory.

The catalog includes application settings, temporary work files, the library, Active Folders tree JSON, view and import preferences, each category's metadata directories, the SQLite index, current deletion-recovery journals and JSON backups. Obsolete conversion/migration marker files are not required or listed.

1. Select a row and read its purpose before navigating.
2. Use category metadata entries to reach date folders and attachment *.tracker.json sidecars.
3. Close Tracker before editing JSON by hand. Keep a copy of any file you change.

> Deletion operation.json files are recovery journals, not document descriptions. Do not edit or remove pending journals while an operation needs recovery.

## 30. JSON records, backups and map files

<img src="images/figures/30.png" width="472" alt="JSON records, backups and map files">

[Full screenshot](images/settings-2.png)

Each attachment normally has one *.tracker.json sidecar containing Version and a Records array with one current record. Fields include Id, Title, Author, Year, Venue, Source, Date, Review, Score, Details, Category, Attachment, OriginalFilename and AddedVia. Attachment is a relative filename/path; preserve Id and the link when editing.

A multi-record JSON is normalized to its last array entry, as previously requested. Unknown custom JSON properties are retained where supported. A rotating *.json.bak holds the previous metadata write for manual recovery; it is not another indexed row. Missing AddedVia remains Unknown.

active-folders.tracker-map.json stores Version and Roots. Each folder has Id, Title, Expanded, KeywordsExpanded, Keywords and Children. View preferences and source-folder preferences are separate files. The legacy map.txt/expansion.txt tree importer remains separate: preserve originals, and do not replace a newer JSON map casually.

1. Close Tracker and back up the whole library before manual edits.
2. Edit valid JSON without changing identities or attachment links.
3. Reopen and Refresh; inspect Issues and the intended record.

> The index is not JSON. Removing metadata or an attachment by hand can orphan its partner; prefer Tracker's paired deletion.

## 31. About: identity, compile date and integrity

<img src="images/figures/31.png" width="472" alt="About: identity, compile date and integrity">

[Full screenshot](images/settings-3.png)

About shows the embedded Tracker icon, creator Alphan Sahin, development assistance from OpenAI Codex and the compilation timestamp in local time. The full-file SHA-256 covers every byte of the running executable. Compare it with a checksum obtained from a trusted release source.

Expected and Current integrity hashes use a different scope: all executable bytes except the 64-character reference field. Expected is stamped after publishing; Current is calculated now. They should match one another, but normally differ from the full-file SHA-256. The check reruns automatically on entering About.

An embedded match is a useful change indicator, not publisher authentication. A deliberate attacker can alter the program and its verifier together. Independent verification uses a separate trusted process/tool and a checksum obtained independently from the file you downloaded.

1. Open Settings > About and read the automatic Match/Changed/reference status.
2. In a separate PowerShell session, run (Get-FileHash .\Tracker.exe -Algorithm SHA256).Hash from the executable folder.
3. Compare with the release checksum. Rebuilding legitimately changes the whole-file hash.

> Illustrations are captured from a documentation build; the exact compile date and hash values are build-specific.

## 32. Temporary files and Dropbox conflicts

<img src="images/figures/32.png" width="472" alt="Temporary files and Dropbox conflicts">

[Full screenshot](images/settings-2.png)

Disposable Tracker work lives under the current user's %TEMP%\TrackerV3. It includes leased sessions, recordings and same-volume staging, plus committed deletion cleanup. No administrator rights are required for the normal user TEMP folder. PDF extraction is performed in memory.

Normal exit cleans the current session and retries pending cleanup. Exclusive leases protect other running instances. Locked leftovers are retried later; other applications' files and unmarked folders are not cleanup targets. The .NET single-file runtime may keep a separate %TEMP%\.net extraction cache.

Atomic moves require the same volume. If TEMP is unavailable, unwritable or on another drive, safe staging can fall back beside the destination. SQLite WAL/SHM files, metadata backups and uncommitted deletion journals stay with the library for safety. These can still be seen by Dropbox; the design reduces transient work, not all synchronization activity.

1. Close viewers or let syncing finish if a sharing violation persists.
2. Use Refresh to retry checks or pending cleanup.
3. Close Tracker and allow sync to finish before switching machines.

> Do not delete all of %TEMP% to repair Tracker. Use the scoped location in Settings and let Tracker clean its own sessions.

## 33. Recover carefully from common failures

<img src="images/figures/33.png" width="547" alt="Recover carefully from common failures">

[Full screenshot](images/24-issues.png)

A missing attachment may be a cloud placeholder, incomplete synchronization, a moved file or an unavailable drive. Restore/download it and Refresh. A stale metadata-edit warning means the JSON changed after the editor opened: cancel, refresh and reopen instead of forcing an overwrite.

For a malformed JSON or tree, close Tracker and restore a known-good backup copy. Keep stable IDs and relative links. A filename/path-too-long message means the destination root may need to be shorter; Tracker already shortens generated names while preserving metadata and original filename information.

A pending committed deletion cleanup message means the records were already removed, but Windows or a sync application still has staged bytes open. Finish sync/close the holder, then Refresh or reopen. An uncommitted interrupted operation is instead rolled back from its journal. Do not discard that journal manually.

1. Read the exact path and stage in Issues.
2. Make a backup before any manual repair.
3. Resolve file availability/locks before rebuilding caches or editing metadata.
4. Verify the intended result after Refresh.

> No built-in recovery can replace a complete library backup. Do not open a main library with experimental development builds.

## 34. Keyboard reference: main window and tree

<img src="images/figures/34.png" width="518" alt="Keyboard reference: main window and tree">

[Full screenshot](images/25-help.png)

Shortcuts are context-sensitive. Tree-only operations require focus in the tree. Toolbar names stay concise; hover to see shortcuts. The generated Help list is a useful current reference.


| Shortcut | Action |
|---|---|
| Ctrl+N / Ctrl+Shift+C | New document / New cabinet |
| Ctrl+Shift+R | New recording |
| Ctrl+Shift+N / Ctrl+Shift+J | New note / New chronicle |
| Alt+L / Ctrl+O | Library menu / Open existing library |
| Ctrl+Shift+L / Ctrl+Shift+O | New library / Show library folder |
| Ctrl+F / Ctrl+Enter | Focus content Filter / Apply Filter |
| F5 / F6 | Refresh / Toggle remembered Active Folder view |
| Ctrl+Shift+F | Show all contents |
| Ctrl+E / Ctrl+Shift+E | Update details / Export checked |
| Ctrl+Shift+D | Delete checked (confirmation) |
| Ctrl+, / Ctrl+I / F1 | Settings / Issues / Help |
| Ctrl+Ins / Ins / Ctrl+K | Root branch / Subbranch / Keyword (tree) |
| F2 / Del / Ctrl+Up / Ctrl+Down | Rename / Delete / Reorder tree items |
| Ctrl+S / Ctrl+R | Save / Reload Active Folders map |
| Ctrl+Shift+X / Ctrl+Shift+B | Expand / Collapse or Restore openings |
| Ctrl+Alt+F / Ctrl+Alt+K | Focus tree filter / Toggle Include keywords |
| Ctrl+Alt+Backspace | Clear tree navigation filter |

## 35. Keyboard reference: records and additions

<img src="images/figures/35.png" width="760" alt="Keyboard reference: records and additions">

[Full screenshot](images/10-single-documents.png)

Ctrl+A has ordinary text-selection behavior in text fields, but checks visible files/records in the corresponding lists. Ctrl+Alt+Z is addition Undo, leaving normal text Ctrl+Z available to text controls.


| Context / shortcut | Action |
|---|---|
| Results: Enter or double-click | Open selected attachment |
| Results: Space / Ctrl+A / Ctrl+Shift+A | Toggle check / Check visible / Clear checks |
| Addition: Alt+1 / Alt+2 / Alt+3 | Single / Bulk import / Drag and drop |
| Source browser: Ctrl+L / Alt+G | Focus path / Go |
| Source browser: Alt+Up / F5 | Parent directory / Reload |
| Source browser: Alt+O / Alt+R | Order options / Reverse direction |
| Bulk: Ctrl+Shift+A / Ctrl+Shift+U | Check displayed / Uncheck queue |
| Bulk: Ctrl+Shift+F | Autofill checked |
| Bulk: Ctrl+Shift+E / Ctrl+Shift+S | Apply fields / Create checked |
| Addition: Ctrl+Alt+Z | Undo latest addition/batch in this window |
| Metadata: Ctrl+S / Esc | Create or save / Cancel or Close |
| Metadata: Alt+F / Alt+K / Alt+A | Autofill / Clear keywords / Clear entries |
| Recording: Ctrl+R / Ctrl+T / Ctrl+P | Record / Stop / Play |
| Recording: Ctrl+S | Use recording and enter metadata |
| Deletion: Alt+D / Esc | Delete permanently / Cancel |
| Settings file catalog: Ctrl+L | Locate selected file/folder |

## 36. Build, test and maintain this repository

<img src="images/figures/36.png" width="760" alt="Build, test and maintain this repository">

[Full screenshot](images/01-workspace.png)

Running the portable download needs no SDK. Building source requires Windows, the .NET 9 SDK and access to restore the pinned PdfPig dependency/runtime packs, unless they are already cached. Use scripts/Build-Release.ps1 from the repository root. Its single-file self-contained x64 output is dist/win-x64/Tracker.exe.

Publishing stamps the embedded integrity reference after the executable is finished. Rebuilding changes the compile date and checksum, so regenerate SHA256SUMS.txt when packaging. scripts/Test.ps1 runs the full isolated suite; -InterfaceOnly runs the GUI/workflow subset. Tests use synthetic copied libraries, not your live collection.

The repository includes the source of this manual, all screenshots and a developer-only capture harness. See DEVELOPMENT.md and PUBLISHING.md for regeneration and release steps. The license permits noncommercial use/modification under PolyForm Noncommercial 1.0.0; third-party components keep their own terms.

1. Build the portable executable and run the relevant checks.
2. Regenerate screenshots/manual after a user-visible change.
3. Inspect release contents: no personal library, settings, cache or real documents.
4. Publish the portable ZIP and checksums as GitHub Release assets, not executable files in Git history.

> GUI rendering tests do not prove microphone hardware or concurrent Dropbox behavior on all computers. Keep those limits in release notes.
