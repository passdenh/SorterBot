# Sorter Bot v1.0 — local Python document sorter

**v1.0 is a tested source-code update to v0.9.** The review GUI, Trust Mode, Power Automate Desktop launcher, and sorted/unsorted audit reports remain. **Test with fictional documents and leave Default Trust Mode off until work-computer validation.** No client PDFs, payroll details, or populated company Brain are included.

## Install or upgrade

1. Extract into a **new directory**. Keep v0.9 for rollback. Do not overwrite a live `settings.json` or populated Sorter Brain without a backup.
2. In PowerShell or CMD opened in this directory, run `python -m pip install -r requirements.txt` with an IT-approved Python installation. Run `check_environment.bat` to identify the interpreter and confirm `xlrd`, `pypdf`, `PyMuPDF`, and `openpyxl` are actually installed. If `python` is unrecognized, run the environment checker with the exact Python installation your IT department supports.
3. Launch `run_sorter.bat`. In the GUI, configure the real Sorter Brain, Stomach, Reports, and **Settings → Approved client storage base**. Your operating folders may live under that parent, but PathTbl routes must be client-specific and must not overlap operating folders.
4. In **Settings**, choose the preferred new month folder style (`##-MMM` or `##-month`), which is no longer shown on the main Sort Documents tab.
5. Run a normal **Preview Sort**, check dates and destinations, and only then execute approved moves. Use `Inspect Date Clues...` in the document review dialog to examine short candidate-date excerpts locally.

Power Automate Desktop's **Run application** action can continue to launch `run_from_power_automate.bat` via `cmd.exe /c`, waiting for the process to finish. Default Trust Mode on skips dialogs; off shows the Running File Sort prompt. **Trust Mode makes real file moves, so keep it off during testing.**

## Excel Brain — single workbook

Two named Excel tables, located by table name (column positions don't matter):

| Worksheet | Table | Columns |
|---|---|---|
| `Sorter Brain` | `SorterTbl` | `Client`, `Document Type`, `Institution/provider`, `Name on document`, `Account/Employer Identifier`, `Rename`; optional `File Type` and `Additional Identifiers` |
| `Pathfinder 3e` | `PathTbl` | `Client`, `Document Type`, `Pathway`, `Path Sequence`, `Fiscal Year Start` |

`File Type` narrows matches: `PDF` for PDFs, `Excel` for `.xls`, `.xlsx`, `.xlsm`, and `.csv`. `Document Type` is an output of a matching identification rule, not words required in the file. If linked accounts share a compact ID, formatting-sensitive comparison can separate them. You may **add `Additional Identifiers` as a column *inside the named SorterTbl table*** for distinctive phrases such as `Treasury MMF`; multiple phrases can be separated with `|` or `;`. It is optional; its value strengthens a match but is not required in every statement.

### Path Sequence

- **`subfolder/year/month`**: Pathway ends at the document-type folder; append the calendar/fiscal year, then month.
- **`year/subfolder/month`**: Pathway ends before the year; append year, document type, then month.
- **`none`**: Pathway is the **exact destination folder**. The sorter does not require a reporting date, does not append year/month folders, and **retains the original filename**. Useful for bank-transaction files destined for another cleanup robot.

The program reuses a uniquely matching existing target-month folder. Unrelated folders and different month-name conventions are ignored. If none exists, it uses the format saved in Settings. If two folders appear to represent the same target month, the document remains in review. Missing destination subfolders are created **only during an approved move**, not during preview. The approved *storage base* must exist.

### Document-specific date policies

- Bank statements and reporting-period documents prioritize a labeled period or a consistent, recognizable statement range, excluding unrelated interest and comparison periods. Full document date is required for date-based naming.
- Credit card statements recognize opening/closing billing ranges (including `Opening/Closing Date: 09/07/26 - 10/06/26`) and route by the calendar month containing the most billing days, but name the file using the actual closing date. Tied month counts require review.
- Transfer letters accept an explicitly labeled issue date, or one **unique full date near the top** when the entire letter contains no conflicting dates.
- `Path Sequence=none` requires **no period at all**, but still requires reliable client identification and an unambiguous approved route.
- A payroll journal uses its identifiable payroll period. The exact naming-date policy can be revisited for particular client requirements.

## PDF and Excel handling

PDF extraction starts with `pypdf` and can fall back to PyMuPDF in **natural drawing order** (`sort=False`), which is more reliable on some payroll journals. PDF parser warnings are reduced, while unrecoverable failures become review reasons. Optional Tesseract-based local OCR remains off by default and needs IT approval. Files requiring a real PDF password remain unsorted. Legacy `.xls` files require **`xlrd` in the same Python environment used to launch the sorter**; run `check_environment.bat` if `.xls` fails.

## Safety and limitations

- The sorter reads locally and does not call remote services; files under OneDrive-synced folders may still sync according to your company's settings.
- `READY` means the bot found a qualifying identification, date (where required), and unique route—not that the content is independently audited.
- Existing destinations are never overwritten; the executor verifies source contents and rechecks routes and collisions before moving.
- Where multiple account identifiers appear in one direct-intake CSV, automatic sorting requires corroborating evidence, a single client/document-type route, and no known other-client account identifier. Unknown or competing clients remain in review.
- A single blank month-only date is **not** silently renamed to month-end. The original filename is retained only for `none` routes.
- Windows executable building, work-PC Python dependencies, Power Automate integration, OneDrive permissions, and customer document-specific layouts must still be validated in your approved environment.

## Tests

Run `python -m unittest discover -s tests -v` from the project folder. The release includes fictional tests covering v0.8, v0.9, and v1.0. The sensitive payroll PDF supplied during debugging is **not included**. The build was independently checked locally against its date text, confirming an October period using the alternative PDF extraction order.
