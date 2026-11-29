# Example library

This folder is an example library that can be opened directly in Tracker using **Library > Open existing library**. Copy it elsewhere before experimenting so your repository stays clean.

It contains 12 fictional records in Documents, Chronicles and Cabinets, plus an Active Folders tree. No real publications or private records are included. `import-sources/` contains two example PDFs and a checklist for trying single, bulk and drag-and-drop addition. The PDFs have five selectable-text pages; autofill copies the first three under the max(1, min(10, page count - 2)) rule.

The example has no prebuilt index or personal preferences. Tracker builds its index on first opening. The test script uses temporary copies of this library, not a personal collection.

## Generate another example library

The corresponding generator and its optional dependency list are together in `scripts/`. Python 3 with ReportLab is needed only for generation, not for opening the supplied example or running Tracker.

From the repository root:

```powershell
python -m pip install -r example-library/scripts/requirements.txt
python example-library/scripts/create-example-library.py --output "$env:TEMP/Tracker-example-library"
```

Choose a new output folder. The generator refuses to overwrite an existing Tracker example library. Open the resulting folder directly in Tracker. Example material uses the project's noncommercial license.
