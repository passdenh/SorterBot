# Sorter Bot v1.3.1 — Targeted Date-Policy Patch

This is a **small maintenance update** built on v1.3. It keeps the existing five-tab GUI, one-workbook Sorter Brain, PathTbl routing, Trust Mode, approved previous-month inference, payroll filename suffixes, PDF/Excel extraction, reports, and Power Automate launchers. No Brain columns or settings were added.

## Changes

1. **Payroll invoice workbooks classified as `Payroll report`:** If the extracted document header looks like an invoice (invoice number or similar invoice heading **and** `Billing Date`), the sorter chooses the labeled **Billing Date** even when the Brain's document type is `Payroll report`. An ordinary payroll report still uses **Pay Date** / **P/E Date** as before. A document with only `Due Date` is never assigned a billing date. The `Payroll invoice` document type also prefers Billing Date; ordinary `Invoice` retains its v1.3 `Invoice Date`-first policy.
2. **Historical credit-card disclosures:** Dates in credit-card cost/pricing disclosures (such as *"information about the cost of the credit card account ... accurate as of 12/31/2025"*) are excluded from accounting-period selection.
3. **Repeated dated statement-page headers:** When a bank or credit card statement has no usable explicit period or closing date, the sorter can select one consistent **full date** repeated next to page numbers on **at least two different numbered pages**, such as `October 31, 2026 Page 1 of 6`, `October 31, 2026 Page 2 of 6`. A single occurrence, conflicting dates, or duplicate copies of one page number do **not** qualify. An explicitly labeled statement/billing period still takes precedence. Fee periods are not used as primary evidence.

The date diagnostics now show the selected page-header evidence or correctly categorize the unrelated disclosure as comparison/other. The original error-handling and conservative routing safeguards are retained.

## Upgrade and work-computer test

1. Extract the **entire** v1.3.1 ZIP to a **new** folder. Keep v1.3 as your rollback version.
2. Run `check_environment.bat` or your existing approved Power Automate requirements-installation flow. `.xls` files still require `xlrd` installed into the Python interpreter launched by Sorter Bot.
3. Launch `run_sorter.bat`. Verify Brain, Stomach, destination root, and reports paths. If your Power Automate Run application action points to a version-specific folder, repoint it to v1.3.1.
4. If transferring your previous `settings.json`, review its paths, Trust Mode option and per-rule inferred-period approvals. The included settings file is **fictional demo configuration**, not your work configuration.
5. **Run Preview with Trust Mode off.** Check the remaining payroll invoices (Billing Date instead of Due Date) and the October credit-card statement (Oct 31, 2026 instead of the historical disclosure date). Confirm **READY**, client, exact reporting date and the full destination **before moving** documents.
6. Keep your normal supervised testing, audit reporting and no-overwrite workflow. The patch does not make Trust Mode approval automatic for new rules.

## Regression verification

From the extracted folder, run:

```
python -m unittest discover -s tests -p "test_v*.py" -q
```

**98 automated tests passed in the build environment** (81 previous + 17 v1.3.1), including fictional end-to-end previews that must reach READY with the intended dates and filenames. They cover invoice-vs-payroll dates, the disclosure, repeated headers, conflicting dates, and the prior statement/credit-card policies. They do **not** replace validation against your actual bank PDFs and legacy `.xls` files on your work machine.

**Confidentiality:** No actual client documents, account records, source payroll/invoice files or company Sorter Brain are included in the release. The `demo_v08` content is fictional.
