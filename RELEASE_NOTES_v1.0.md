# Sorter Bot v1.0 release notes

## Changes since v0.9

- **Date extraction:** Bank statement period formats, payroll period start/end labels, and competing interest dates; `Opening/Closing Date` credit-card ranges; single unambiguous top-of-letter full dates.
- **PDF:** Natural-order PyMuPDF fallback for difficult but selectable-text PDFs. Suppresses repetitive low-level pypdf warnings during extraction while retaining review reasons.
- **Routing:** New `Path Sequence = none` directly uses the Pathway, keeps original filename, and skips date/year/month requirements. Missing folders are created during authorized execution only.
- **Month folders:** Existing unique target folder is reused; unrelated naming styles do not block sorting. New folder style is chosen under Settings, not on the main tab.
- **Matching:** A punctuation-sensitive identifier tie-break, optional `Additional Identifiers` phrases in `SorterTbl`, and conservative same-client CSV direct-intake resolution using accompanying account-name evidence.
- **UI and environment:** `Inspect Date Clues...` local review helper and `check_environment.bat` for the `.xls` dependency problem.
- **Existing safeguards retained:** Source hash checks, approved storage boundary, no-overwrite, review/Trust Mode separation, audit CSVs, and Power Automate launcher.

## Validation

34 automated fictional regression tests passed, including a live filesystem move in a disposable test directory. The uploaded real payroll journal was inspected locally for the extraction issue and excluded from this release. Windows GUI launch, PyInstaller build, Tesseract OCR, and actual OneDrive-client paths remain untested in this environment.
