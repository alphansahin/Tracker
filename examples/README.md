# Synthetic examples

`library/` contains 12 entirely fictional records in Documents, Chronicles and Cabinets, plus an Active Folders JSON map. `import-sources/` has two generated PDFs and a text checklist. The PDFs have five selectable-text pages to demonstrate the four-page autofill boundary. No real publications or private records are included.

Copy `library/` elsewhere before experimenting. Open its root in Tracker, or use the test/capture scripts, which copy it into isolated temporary libraries. The distributed example has no prebuilt SQLite index or personal application preferences. First open builds its index.

Regenerate from scratch with `python scripts/create-demo.py` using ReportLab. The generator refuses to overwrite an existing example library. Example material is distributed under the same noncommercial project license.
