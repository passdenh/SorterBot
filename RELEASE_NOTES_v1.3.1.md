# Sorter Bot v1.3.1 Release Notes

**Type:** Targeted v1.3 patch — no GUI redesign, routing changes, Brain schema changes or Power Automate changes.

- Recognize invoice-style payroll files classified as `Payroll report` by their invoice header and Billing Date; choose the labeled **Billing Date** ahead of the Due Date and employee-level transaction dates. Ordinary payroll reports continue using Pay Date/P/E Date, and normal invoices keep the Invoice Date-first policy.
- Exclude old dates in credit-card pricing/cost disclosures from statement-period recognition, including `accurate as of 12/31/2025` language.
- When explicit bank/credit-card statement period and labeled closing date are absent, recognize a consistent **full date repeated across multiple distinct numbered statement pages** as a safe date source. Hold if only one page provides the date, if headers conflict, or if there are no usable dates. Existing explicit period rules keep priority.
- Exclude fee-period ranges from generic statement period selection.
- Preserve Trust Mode per-rule approval, audit evidence, duplicate protections and no-overwrite safeguards.

**Tests:** All 81 previously packaged v1.3 regressions plus 17 new checks pass, including two fictional end-to-end READY previews.

**Workstation validation:** Preview your actual two outstanding document formats and verify the target paths and audit records. `xlrd` must be present for `.xls` extraction; this build has not moved any of your real client files.
