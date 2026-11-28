# Third-party notices

Tracker source and this manual are licensed under PolyForm Noncommercial 1.0.0, copyright 2026 Alphan Sahin. Development assistance: OpenAI Codex.

## PdfPig 0.1.16

PDF reading is supplied by PdfPig, licensed under Apache License 2.0. Its complete supplied license/notices are retained in [src/Tracker/licenses/PdfPig-LICENSE.txt](src/Tracker/licenses/PdfPig-LICENSE.txt) and copied to the portable `licenses` folder. Upstream: <https://github.com/UglyToad/PdfPig>.

## .NET / Windows

The self-contained release embeds .NET runtime components. Microsoft publishes .NET under MIT with additional third-party notices: <https://github.com/dotnet/runtime/blob/main/LICENSE.TXT> and <https://github.com/dotnet/runtime/blob/main/THIRD-PARTY-NOTICES.TXT>. These are upstream references; the release records the included SDK/runtime details in its build information. No Microsoft endorsement is implied.

SQLite access uses the Windows-provided `winsqlite3.dll`; recording uses Windows `winmm.dll`. These operating-system components are not copied into this source package.

## Documentation tooling

The optional Python manual generator uses ReportLab, Pillow and pypdf, plus Poppler for PDF rendering/inspection. These tools are development/documentation dependencies and are not needed to run Tracker. Their packages retain their own licenses. Screenshot assets show Tracker's real controls with synthetic demonstration records and normalized example display paths.
