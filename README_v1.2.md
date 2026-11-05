# Sorter Bot v1.2 — Reliability and Trust Mode Policy Release

Sorter Bot is a local Python/Tkinter review-and-route tool for accounting documents. Files are read on the computer running the tool; the application does not upload extracted text.

**Keep v1.1 available for rollback.** Deploy v1.2 into a new folder and initially leave unattended Trust Mode disabled. Carry over your existing approved client/Brain/Stomach/Reports settings as appropriate; do not overwrite the workbook. Use a fictional or redacted batch for initial deployment testing.

## Install / launch

1. Extract the entire ZIP. Do not run individual Python modules out of the compressed archive.
2. Install Python if your firm's IT department has approved it.
3. Run `check_environment.bat`; if dependencies are missing, run your approved Power Automate pip-install flow or `python -m pip install -r requirements.txt`.
4. Open `run_sorter.bat` (normal GUI) or use the existing `run_from_power_automate.bat` launcher.
5. In Settings, confirm your approved client storage root, preferred new-month naming convention, and OCR setting. Previous settings files remain compatible with the new optional keys.
6. Review a fictional test batch and confirm proposed filenames/periods before moving real data. Test the same scenarios on the work computer and verify audit reports.

## New in v1.2

* Fixed `UnboundLocalError` in the bank-statement closing-date fallback, which previously turned ordinary REVIEW events into ERROR.
* Better payroll date parsing for `Pay Date:09/15/2026 P/E Date:09/15/2026` and for repeated identical dates. In **Payroll report** types, Pay Date takes precedence over P/E Date. Payroll Journal still prioritizes its reporting period.
* For invoices, a clear `Billing Date` is permitted if no `Invoice Date` can be found. Due Date is never used as the invoice date.
* Spreadsheet extraction now inspects the top 80 rows of **every sheet** before the deeper, bounded scan. Cell-boundary/adjacent-header context is preserved to help with company-code and name detection. Legacy `.xls` requires `xlrd` installed with the same Python used to launch the sorter.
* Among eligible rules for the **same client and document type**, a unique strict superset of matched evidence can win; a matching `Name on document` helps disambiguate multiple account IDs. Conflicting clients or truly tied candidates remain REVIEW.
* Semimonthly payroll reports with different report dates retain their actual dates. When two genuinely distinct payroll documents would share an identical destination, numbered filenames `(1)`, `(2)`, etc. can be used safely. Identical duplicates stay in REVIEW; existing destinations are never overwritten.
* Inspect Date Clues and Inspect Identification now open as nested modal windows that can close independently. Date Clues can also toggle a limited local view of extracted text.
* Added rule-by-rule approval of **previous-month inference in unattended Trust Mode**, detailed below.

## Trust Mode: missing statement date (new)

The fallback is **not enabled for any rule by default**, even if you have turned on default unattended Trust Mode.

To approve individual rules:

1. Open Sorter Bot normally (`run_sorter.bat`).
2. Open **Settings → Trust Mode safety policies → Manage approved statement rules...**.
3. Select the statement rules for which you independently verified the recurring document format and are comfortable treating an unrecognized date as the **previous calendar month**. Click **Save approved rules**.
4. Confirm that `Default Trust Mode for Power Automate launches` is still **unchecked** while doing supervised tests. Later, turn it on only if company policy allows unattended moves.

Approvals are fingerprints of the client, document type, file type, institution/provider, name on document, identifier, and additional identifiers. They are **not based only on Excel row number**. Changing those values requires reapproval. The approvals live in `settings.json`, not in the Excel Brain. They do not transfer merely by sharing the Brain; review permissions when configuring a new PC.

Only when launched in **Trust Mode**, a document identified confidently as a statement can use the approved previous-calendar-month fallback **if ordinary date detection fails because the relevant date is missing, and no contradictory primary statement-date evidence is present**. Regular Preview Sort still leaves missing-date statements in REVIEW. Conflicting or ambiguous dates also remain in REVIEW.

An inferred document routes to the month folder, but its filename contains `-Period-YYYY-MM-INFERRED` instead of an invented day. The sort report's `period_evidence` field explicitly begins with `TRUST_MODE_INFERRED_PREVIOUS_MONTH`. This is an assumption based on the work computer's local clock, **not** a verified document date; supervisors should monitor the audit file. An approved rule does not waive identity, access-control, duplicate, or overwrite checks.

## Payroll filename collision setting

`Settings → Trust Mode safety policies → Give distinct payroll reports numbered filenames when dates/prefixes collide` is **enabled by default**. This policy also applies to normal previews; it does not cause a REVIEW document to become READY unless it had already been confidently identified. A different report with the same target gets a new free numbered name. An identical incoming or preexisting payroll report is held for review rather than filed twice. All moves still use verified SHA-256 copies and exclusive destination creation.

## Diagnostics, auditing, and limitations

* Preview does not move files. Finalize moves only READY or manually APPROVED documents.
* The underlying document's identity and accounting period remain the basis for routing; the file-download timestamp is not treated as an accounting date.
* Date clues and extracted text shown in inspectors are **local only** and are not written into the audit report.
* Your specific uploaded legacy `.xls` workbook could not be exercised during this build because `xlrd` is not available in the packaging environment. The code and mocked legacy reader are covered by tests, but confirm the real file on your work computer before enabling unattended runs.
* The original payroll PDF and other client documents are NOT included in this release.
* `run_from_power_automate.bat` works as in v1.1. No updates to that Power Automate launcher action are required when its path points to the installed v1.2 folder.

## Validation

Run `python -m unittest discover -s tests -p "test_v*.py" -q` from the extracted application folder. In this release, **66 regression tests** passed, including end-to-end fictional Trust moves, inferred-month audit evidence, payroll collision cases and old v0.8–v1.1 regressions. The GUI was smoke-tested under a graphical test display. Real customer accounting data was not processed in automated tests.
