# Sorter Bot v1.3 — Focused Date and Matching Corrections

Sorter Bot is a **local-only** Python/Tkinter accounting document sorter. The GUI, single Excel Brain (SorterTbl and PathTbl), optional OCR, Power Automate launchers, review workflow, Trust Mode, audit CSVs, and overwrite safeguards from v1.2 are retained.

**Upgrade:** Extract the entire v1.3 ZIP into a **new folder**. Keep v1.2 for rollback. Repoint your Power Automate launch action to the new folder if it uses an explicit absolute path. Do not overwrite your real Sorter Brain workbook, Stomach, Reports, or approved client folder tree. Reconfigure the local settings for the new folder (or copy your existing `settings.json` only after reviewing its paths, permissions, and Trust Mode approvals). Leave Trust Mode disabled during initial tests.

## The main v1.3 corrections

1. **Actually select the strongest qualifying Brain rule.** A previously existing disambiguation path reduced competing rules to one without assigning that rule as the document's selection. When a unique stricter rule wins for the same client and document type, the selected rule now proceeds through date extraction and routing. Cross-client conflicts and genuine ties still require review.
2. **Schwab-style statement ranges:** Understand `October 1-31, 2026`, `October 1 through 31, 2026`, and `Oct 1 – Oct 31, 2026`, including when `Statement Period` appears on the line above. The closing date is the correct filename date.
3. **HSBC-style header period ranges:** A unique `10/01/26 TO 10/30/26` statement range near the top of a bank account report can be selected when an opening/beginning balance follows within the initial header region. Competing periods remain in review, and this does **not** treat every transaction range as a statement period.
4. **Better local diagnostics:** Date Clues shows both detected dates and the actual selected/held date decision. Identification diagnostics now reports promising Brain rules excluded by a configured File Type or missing reconciliation heading, and flags short configured identifiers.

## Configure the Brain for short company codes (no code change required)

The minimum identifier length of **four characters remains in effect**. If an invoice displays:

```
Company Code: 019
Company Name: Propagate Digital Inc
Billing Date: 2026-10-01
Due Date: 2026-10-10
```

use this **Account/Employer Identifier** value in the relevant SorterTbl rule:

```
Company Code 019
```

Use **zero `0`** in `019`, not the letter **O**. The identifying phrase matches complete adjacent tokens, even with `:` in the document. A bare `019` will still be rejected as too short. The file must actually preserve `019` as text or an equivalent displayed value; a numeric cell stored as `19` is **not** silently converted back to `019` because that would guess leading zeros.

Ensure the rule's **File Type** accepts `.xls` files: select `Excel` (or `xls`; the existing parser treats the Excel file family as compatible). A `PDF`-only rule excludes `.xls`, even when the code/name are present. Keep the correct **Document Type** in SorterTbl and a matching Client + Document Type entry in PathTbl. For invoice documents, a labeled `Invoice Date` takes priority, with `Billing Date` as the fallback; `Due Date` does not control routing.

**No Brain columns have been added or modified by v1.3.** Update your workbook values manually or with the existing Brain Editor after saving a backup. Settings approvals for previous-month Trust inference remain off by default and require review when reconfiguring.

## Installation / testing

1. Extract the ZIP completely to a new folder.
2. Run `check_environment.bat`. If packages are missing, use your approved Power Automate pip-install flow (or `python -m pip install -r requirements.txt`). The legacy `.xls` reader requires `xlrd` in the exact Python interpreter used by the launch script.
3. Launch `run_sorter.bat`. Confirm Brain, Stomach, destination root, reports, month naming and Trust Mode settings.
4. Preview the known problem cases and verify **READY**, correct date, **correct target account/client** and full destination. Do not infer correctness solely from the local diagnostics.
5. Finalize only after checking the proposed destinations; inspect the CSV audit reports and perform several supervised runs before enabling unattended Trust Mode.

## Test coverage and limitations

The packaged regression suite uses fictional files only. Run it from the install folder:

```
python -m unittest discover -s tests -p "test_v*.py" -q
```

The v1.3 tests cover: winning-rule assignment through to READY, brokerage statement periods, balance-anchored HSBC ranges, labeled company-code identification in a fictional `.xlsx` workbook, short-ID safeguards, File Type exclusion diagnostics, and Trust inference conflict checks, in addition to all v0.8–v1.2 tests.

The *actual uploaded client `.xls` invoice* has **not** been validated here because `xlrd` is not installed in this isolated build environment. The package intentionally does **not** contain any real client documents or exported Excel Brain files.
