# Sorter Bot v0.8 — Python sorter with one Excel Brain and Trust Mode

**Purpose:** Conservatively identify accounting documents, propose safe filenames and folders, review exceptions, and keep CSV audit trails. Processing stays on the local Windows computer running the app; the application makes no web/API calls.

## Important first-run safety

- **The included settings point only at fictional demo documents.** Replace paths with IT-approved storage locations before using at work.
- Test with the demo first. Normal GUI preview does not move anything; **Finalize Decisions / Sort** and **Trust Mode** **do** move eligible source files after checksum-verifying each copy.
- Unreadable, unmatched, ambiguous, missing-date, duplicated, changed, or existing-target files are held or logged, not automatically overwritten.
- A working GUI was tested under a Linux test display, and the sorting engine under Linux. Windows EXE builds and Power Automate Desktop connections require validation on your approved Windows PC.

## Install and start

On a Windows computer with IT-approved Python 3.10+ installed:

```powershell
py -m pip install -r requirements.txt
py sorter_launcher.py
```

Or double-click `run_sorter.bat`. The standard launch **always opens the full review GUI**, regardless of the Default Trust Mode setting.

To package as an EXE, ask IT to approve/install PyInstaller, then run `build_exe.bat`. The build will create `Sorter Bot.exe` (unverified on Windows in this environment). Keep `settings.json` and your Brain workbook available next to it or at the configured location.

## One-workbook rules

Use **one file**: `Sorter Brain.xlsx`, with **two actual Excel Tables** (not merely named cell ranges):

| Worksheet | Table | Exact columns |
|---|---|---|
| `Sorter Brain` | `SorterTbl` | `Client`, `Document Type`, `Institution/provider`, `Name on document`, `Account/Employer Identifier`, `Rename` |
| `Pathfinder 3e` | `PathTbl` | `Client`, `Document Type`, `Pathway`, `Path Sequence`, `Fiscal Year Start` |

`SorterTbl` **Rename** is the prefix, without an extension or date suffix. The app reads the exact statement/reporting date from the document and appends `-m.d.yyyy` followed by the original file extension. A missing full date is held for review.

`PathTbl` has exactly one route per `(Client, Document Type)`. Its `Pathway` is resolved under the configured approved `destination_root`, unless it is an absolute path inside that approved boundary. Supported `Path Sequence` values:

- `subfolder/year/month`: `Pathway / year / month`. The Pathway **already ends in the document subfolder**; only year/month need to be found or created.
- `year/subfolder/month`: `Pathway / year / Document Type / month`. The Pathway is the base folder; the **Document Type value is the new subfolder name**. Year, subfolder, month can all be created.

**Fiscal Year Start:** `1` (or blank) for calendar-year folders; `4`/`April` gives `2026-2027` for a September 2026 statement. Existing month folders such as `09-Sep` and `09-September` are reused. Missing folders are created **only at sort execution**, not during preview.

The renamed **Account/Employer Identifier** column is used for account/employee recognition. Automatically sorting requires a complete configured identifier match and at least one independent matching attribute. Masked/partial identifiers without a complete match are held for manual review. File type is detected from the source filename extension, not from a Brain field.

The Sorter Brain workbook may optionally contain a named source cell `Source_Folder`, `Source Folder`, or `source_file`; the Stomach source override in Settings takes precedence.

## Normal GUI use

1. Choose the `Sorter Brain.xlsx` file in the **Sort Documents** tab, and set Stomach, Reports, and approved storage boundary (Advanced Storage Settings).
2. Use the **Brain Editor** and **Routing Brain** tabs to inspect or edit `SorterTbl` and `PathTbl`. The two tabs save into the **same workbook** with a backup and conflict detection; close Excel before saving. Don't leave unsaved edits in both tabs at once.
3. Click **Preview Sort**. Review/approve/correct held documents as needed, then **Finalize Decisions / Sort** when satisfied.
4. Use **Last Sort** and the local CSV reports to review outcomes. The app never silently overwrites existing destination files.

## Power Automate Desktop integration

Power Automate can launch the batch file with **Run application** (or launch `Sorter Bot.exe` directly with arguments `--from-power-automate`). For a Python installation, use `run_from_power_automate.bat`; for a packaged build, use `run_exe_from_power_automate.bat`.

- **Default Trust Mode OFF**: a small **Running File Sort** dialog appears with the `Run Trust Mode` checkbox, OK, and Cancel. Checking it and clicking OK runs unattended. Leaving it unchecked and clicking OK opens the ordinary review GUI. Cancel makes no changes.
- **Default Trust Mode ON**: Power Automate launches directly into automatic sorting, **without a startup dialog or review GUI**. Change this preference in the GUI **Settings** tab and click **Save Settings**. Normal GUI launches still open the GUI.
- **Trust Mode is live sorting**, not a dry run. It moves only unambiguous `READY` records, leaves other files untouched, and generates the regular sorted/unsorted/history/attribute CSV reports. A machine-readable `LATEST_AUTOMATION_STATUS.json` is also placed in the Reports folder.
- Successful automatic runs return process exit code **0**, cancellation **2**, and fatal exceptions **1**. Configure Power Automate to wait for the launched process to finish and inspect exit code and `LATEST_AUTOMATION_STATUS.json` for monitoring. If using a wrapper batch, ensure PAD waits for that wrapper.

Sample argument for a custom work settings file: `--from-power-automate --config "C:\\Approved\\sorter_settings.json"`.

## Demo and tests

`demo_v08/` contains only fictional test files and a **compatible v0.8 workbook**. Default `settings.json` points to this demo. Trust Mode modifies/moves demo source files, so copy/reset the demo before repeated test runs.

Run tests:

```powershell
py -m unittest discover -s tests -p test_v08.py -v
```

Unit tests verify both path sequences, fiscal year, named-table editing, stale-edit protection, no-overwrite, source-change rejection, Trust Mode exit/CSV reports and prompt cancellation. The old v0.7 test suite targets a different workbook schema and should not be used as the v0.8 acceptance test.

## Known limitations

- Image-only scanned PDFs are held for review; no paid OCR, AI Builder, or web API is used.
- An account number masked in the document will generally not satisfy a full configured identifier match, so the record is held for manual review.
- GUI review is Tkinter, not a Power Apps dashboard. Batch Trust Mode is intentionally noninteractive.
- GUI may still need usability changes when reviewed with full-scale real-world files on the approved work PC; parsing and rule quality depend on each institution's statement layout.
- A locked Excel workbook, inaccessible network/OneDrive path, insufficient permissions, or partial filesystem failure can produce a logged error. Never assume a sorting attempt succeeded without checking the generated reports.
