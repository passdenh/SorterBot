# Sorter Bot v1.3 Release Notes

**Release type:** Narrow corrective update built on v1.2. All prior routing, Trust Mode policies and collision safeguards retained.

## Resolved source defects

- Fixed a missing assignment after the winning Brain rule was selected from competing eligible rules. Unique strict-superset matches can now reach READY; conflicts across clients or accounts remain REVIEW when unresolved.
- Added validated shared-month ranges such as `October 1-31, 2026` and `Oct 1 – Oct 31, 2026` on bank/brokerage statements, including label-on-preceding-line layouts.
- Improved selection of a single numeric statement-header range when an opening/beginning balance supports that period and other conflicting ranges are absent. Unrelated transaction ranges and competing periods still hold.
- Improved Date Clues to report the **selection result** as well as extracted candidates.
- Improved Inspect Identification to display relevant rules filtered out by File Type or missing reconciliation headings and a warning for too-short identifiers.

## Brain entry for a three-digit company code

Leave the four-character minimum enabled. For the labeled code `019`, set `Account/Employer Identifier` to **`Company Code 019`**, not `019`, and do not substitute letter `O` for zero `0`. Confirm the rule's `File Type` includes `Excel`/`.xls`. This uses existing phrase matching; **no hardcoded special-case for codes was added**. `Billing Date` remains the invoice-date fallback when no `Invoice Date` exists.

## Testing and safety

- Previous 66 regressions remain in the suite; 15 new regression checks added, including end-to-end READY routing with synthetic documents.
- No real client files, customer Brain workbook, bank account numbers, or payroll records are included in this ZIP.
- Real legacy `.xls` workbooks could not be tested here without `xlrd`. Retest your real invoice on the work PC with the dependency installed and confirm its File Type and expanded identifier rule.
- The **previous-month inferred statement** feature still requires explicit per-rule approval and Trust Mode; normal previews continue to hold genuine missing-date cases. Existing destinations are never overwritten.
