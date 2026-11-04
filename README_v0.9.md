# Sorter Bot v0.9 — Python / Power Automate Desktop

**v0.9 improves identification, document dates, PDF extraction, and OneDrive-compatible routing.** This is a source-code release; test on a fictional copy before letting it move client documents. The software makes no network/API calls, but OneDrive-synced folders may sync changed files under your organization's policies.

## Installation (Windows, IT-approved environment)

1. Extract the ZIP into a dedicated folder. Do **not** replace or overwrite your existing v0.8 folder; keep it as a rollback copy.
2. In PowerShell or Command Prompt, change to the extracted folder, then run `python -m pip install -r requirements.txt` (or use `py -m pip ...` if `py` is installed).
3. Launch `run_sorter.bat` for the normal review GUI. If you use the Power Automate Desktop **Run application** action, launch `run_from_power_automate.bat` via `cmd.exe /c` and wait for completion. A manual launch always opens the GUI.
4. Set your own workbook, source and report paths in the GUI; the distributed `settings.json` refers to **fictional demo data**. Do not upload actual client statements or company paths to public services.
5. Use **Settings → Approved client storage base** for the **existing** parent directory that contains all the client PathTbl locations, e.g. `C:\Users\<username>\OneDrive - Company`. A Pathway outside the chosen root is refused. This is an authorization boundary, not a folder to create. The Brain, Stomach and Reports may be elsewhere beneath the same broad parent, but no destination may overlap a working folder.
6. Start with a normal GUI **Preview Sort**. Check each suggested destination and document date. **Finalize Decisions / Sort** and **Trust Mode** perform real file moves. Default Trust Mode is **off**.

The ZIP includes a fictional `demo_v08` environment and regression tests. To execute tests from the installation folder, run `python -m unittest discover -s tests -v`.

## Single Excel Brain

Use one `.xlsx` workbook containing Excel **tables** named exactly:

| Worksheet | Table | Columns |
|---|---|---|
| `Sorter Brain` | `SorterTbl` | `Client`, `Document Type`, `Institution/provider`, `Name on document`, `Account/Employer Identifier`, `Rename`, optional `File Type` |
| `Pathfinder 3e` | `PathTbl` | `Client`, `Document Type`, `Pathway`, `Path Sequence`, `Fiscal Year Start` |

Column order is not significant. If present, `File Type` is read and retained by the GUI Brain editor. `PDF` matches `.pdf`; `Excel` matches `.xls`, `.xlsx`, `.xlsm`, and `.csv`. Blank File Type remains allowed for older brains, but is less decisive when formats overlap. Do not include actual client data in the demo workbook.

`Document Type` is a **classification output** from the matched row, not an exact text phrase required inside the document. Automatic matching still requires the configured full account/employer identifier **and** one independent corroborating attribute. If several known identifiers occur, unattended matching is permitted only when a uniquely labeled primary account in the document header resolves the ambiguity; otherwise the file stays for review.

`Path Sequence` is one of:
- **`subfolder/year/month`**: `Pathway` already ends at the appropriate document subfolder; the sorter appends calendar/fiscal year and month.
- **`year/subfolder/month`**: `Pathway` ends at the base; the sorter appends year, `Document Type` as a subfolder, then month.

Existing month folders are reused; missing folders are created **only at execution**, after approval. This works for OneDrive-synced local filesystem paths as long as they are accessible and within the approved base. Month names are inherited from existing siblings where possible.

## Document dates and classification

- **Bank statements and other period reports:** use labeled statement/reporting period evidence; do not infer from file creation time or download filename.
- **Transfer Letter / Schwab Letter:** use a single unambiguous labeled document issue/letter date.
- **CC Statement / Credit Card Statement:** use the calendar month containing the most **inclusive days** in a clearly stated billing-period range, while naming the file with the actual closing date. An equal split or incomplete range requires review.
- The output CSV records **both** accounting period (`document_period`) and actual document date (`document_date`), because these may differ.
- For documents missing exact dates, or whose dates conflict, the sorter holds them for human correction instead of guessing.

## PDF and legacy Excel support

- `.xls` is supported via `xlrd` (installed by requirements file). `.xlsx` and `.xlsm` use `openpyxl`; `.csv` and `.txt` have text-based readers.
- PDF text extraction first uses `pypdf`, then `PyMuPDF` for sparse or unreadable text. Encryption that opens with an empty password is permitted; a PDF requiring a password is held for review.
- **Optional local OCR** is off by default. It requires an IT-approved local Tesseract installation and language data accessible to PyMuPDF. Turn it on in Settings only after a fictional test. No remote OCR or AI service is called.
- Only the first 12 PDF pages and a capped number of spreadsheet cells are read by default to control workload. If needed identification text is beyond these limits, the document can still require review.

## Power Automate / Trust Mode

- Manual launch: `run_sorter.bat` → normal review GUI.
- Power Automate launch: `run_from_power_automate.bat` → "Running File Sort" dialog offering **Run Trust Mode**, unless **Default Trust Mode** is enabled in the GUI Settings tab.
- Trust Mode opens no review GUI, moves only uniquely identified `READY` documents, and writes standard CSV audit reports plus `LATEST_AUTOMATION_STATUS.json` to the configured reports folder.
- Trust Mode never overwrites existing destinations and does not try to bypass password-protected documents. Uncertain documents remain in Stomach and are reported.

## Known limitations / verification still required

- Windows executable building (`build_exe.bat`), OneDrive sync semantics, corporate permissions, and PAD invocation were **not** validated in the Linux test environment; verify on an IT-approved Windows machine.
- Optional OCR requires separate approved installation and may not read every scanned payroll PDF. A non-password-protected PDF may still have no extractable text without OCR.
- Existing unsanitized spreadsheet imports, unusual masking, file naming, OCR mistakes, and date-label variations may still require manual review.
- Keep an independent copy of source files during test runs; a successful preview is not authorization for unattended sorting.
