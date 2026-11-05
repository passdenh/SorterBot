# Sorter Bot v1.1 — Python source distribution

This is a focused reliability update to v1.0. The full GUI, Power Automate launchers and fictional demo remain included. See `RELEASE_NOTES_v1.1.md` for details and safety notes.

**Install:** Extract to a new directory. Run `check_environment.bat` to verify Python and dependencies, then `run_sorter.bat` for the GUI. The optional Power Automate launcher remains `run_from_power_automate.bat`. Retain your existing Excel Sorter Brain and configure its path in Settings. Keep **Default Trust Mode off** during live testing.

**Date policies:** Reconciliation uses `Period Ending`, not `Reconciled On`. Bank statements prioritize explicit statement periods or labeled closing dates. Credit cards prioritize the complete opening/closing range and its majority-month rule; a labeled closing date is used only when the range isn't found. Payroll allocation/report exports prioritize `Pay Date`, payroll journals preserve their period-end date, and invoices prefer `Invoice Date`. Missing or conflicting required evidence holds the document for review.

**Reconciliation identification:** The document must have a supported reconciliation heading near the top. An account name alone is insufficient. If an accounting platform uses different wording, review it manually and adjust the recognition rules only after evaluating that platform's sample reports. This release does not claim to have verified Sage Intacct reconciliation formats.

**Diagnostics:** In the document review dialog, use `Inspect Date Clues...` and `Inspect Identification...` to see why the sorter selected or rejected a rule. Displays information locally.

**Security:** No customer documents, financial data, or uploaded test examples are included in the ZIP. Use approved company storage and dependency-installation processes. Source files are read locally; OneDrive syncing remains governed by your organization's settings. The executor revalidates sources and destinations before moving files, and refuses overwrite conflicts.

**Testing:** `python -m unittest discover -s tests -v` executes the fictional regression suite. Optional OCR requires a separately approved Tesseract setup. `.xls` files require `xlrd` in the same interpreter used by Sorter Bot.
