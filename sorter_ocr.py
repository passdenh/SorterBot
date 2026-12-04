"""Read-only check: can this computer OCR a scanned PDF for Sorter Bot?

Nothing is installed, changed, or sent anywhere. The decisive test builds a tiny
image-only PDF page in memory and runs the same PyMuPDF OCR call the sorter uses
(`page.get_textpage_ocr`). If that works, turning on "Enable optional local OCR
fallback" will work too.

Adobe Acrobat's own OCR (Recognize Text) is a separate engine inside Acrobat. The
sorter cannot call it, but a PDF you have run through it carries a normal text
layer, which the sorter reads without any OCR at all.
"""
from __future__ import annotations

import os
import shutil
from pathlib import Path

SAMPLE = 'STATEMENT PERIOD 10/01/2026 TO 10/31/2026'


def _existing(paths):
    return [str(p) for p in paths if p and Path(p).exists()]


def _tesseract_exes() -> list[str]:
    found = shutil.which('tesseract')
    roots = [os.environ.get('ProgramFiles'), os.environ.get('ProgramFiles(x86)'),
             os.path.join(os.environ.get('LOCALAPPDATA', ''), 'Programs')]
    guesses = [Path(r) / 'Tesseract-OCR' / 'tesseract.exe' for r in roots if r]
    return _existing([found, *guesses])


def _acrobat_exes() -> list[str]:
    roots = [os.environ.get('ProgramFiles'), os.environ.get('ProgramFiles(x86)')]
    guesses = []
    for root in filter(None, roots):
        guesses += [Path(root) / 'Adobe' / 'Acrobat DC' / 'Acrobat' / 'Acrobat.exe',
                    Path(root) / 'Adobe' / 'Acrobat' / 'Acrobat.exe',
                    Path(root) / 'Adobe' / 'Acrobat Reader DC' / 'Reader' / 'AcroRd32.exe']
    return _existing(guesses)


def _tessdata_candidates(pymupdf_module, exes: list[str]) -> list[Path]:
    dirs: list[Path] = []
    if os.environ.get('TESSDATA_PREFIX'):
        dirs.append(Path(os.environ['TESSDATA_PREFIX']))
    if pymupdf_module is not None:
        try:
            auto = pymupdf_module.get_tessdata()
            if auto:
                dirs.append(Path(auto))
        except Exception:
            pass
    for exe in exes:
        dirs.append(Path(exe).parent / 'tessdata')
    return dirs


def _synthetic_scan(pymupdf_module):
    """Image-only page: render some text to pixels, then drop the text layer."""
    source = pymupdf_module.open()
    page = source.new_page(width=560, height=140)
    page.insert_text((20, 80), SAMPLE, fontsize=22)
    pixmap = page.get_pixmap(dpi=200)
    scan = pymupdf_module.open()
    scan_page = scan.new_page(width=page.rect.width, height=page.rect.height)
    scan_page.insert_image(scan_page.rect, pixmap=pixmap)
    return scan, scan_page


def ocr_report() -> tuple[bool, list[str]]:
    """Return (ocr_works, human-readable lines)."""
    lines: list[str] = ['OCR CHECK  (read-only; nothing is installed or changed)', '']
    ok = False
    pymupdf_module = None

    try:
        import pymupdf as pymupdf_module  # type: ignore
        lines.append(f'OK       PyMuPDF {getattr(pymupdf_module, "__version__", "installed")} is available.')
    except ImportError:
        lines.append('MISSING  PyMuPDF is not installed for this Python. Run run_first.bat, then check again.')

    exes = _tesseract_exes()
    lines.append(('FOUND    Tesseract program: ' + '; '.join(exes)) if exes
                 else 'NONE     No Tesseract program found on PATH or in the usual install folders.')

    dirs = _tessdata_candidates(pymupdf_module, exes)
    english = [d for d in dirs if (d / 'eng.traineddata').is_file()]
    if english:
        lines.append(f'FOUND    English language data (eng.traineddata) in: {english[0]}')
    else:
        lines.append('NONE     English language data (eng.traineddata) not found. '
                     + (f'Looked in: {", ".join(str(d) for d in dirs)}' if dirs
                        else 'TESSDATA_PREFIX is not set.'))

    acrobat = _acrobat_exes()
    lines.append(('FOUND    Adobe Acrobat/Reader: ' + acrobat[0]) if acrobat
                 else 'NONE     Adobe Acrobat was not found in the standard folders (it may be installed elsewhere).')

    lines.append('')
    if pymupdf_module is not None:
        try:
            scan, page = _synthetic_scan(pymupdf_module)
            try:
                textpage = page.get_textpage_ocr(language='eng', dpi=200, full=True)
                text = page.get_text('text', textpage=textpage) or ''
            finally:
                scan.close()
            hits = sum(word in text.upper() for word in ('STATEMENT', 'PERIOD', '2026'))
            if hits >= 2:
                ok = True
                lines.append('PASS     Real OCR test: read a synthetic scanned page correctly.')
            else:
                lines.append(f'PARTIAL  OCR ran but read it poorly. Output was: {text.strip()[:120]!r}')
        except Exception as exc:  # report the real reason; this is a diagnostic
            lines.append(f'FAIL     Real OCR test could not run: {type(exc).__name__}: {str(exc)[:300]}')

    lines.append('')
    if ok:
        lines += ['RESULT: OCR works here. Tick "Enable optional local OCR fallback" in Settings and scanned '
                  'PDFs will be read automatically.']
    else:
        lines += [
            'RESULT: The sorter cannot OCR on its own yet. Your options:',
            '  1. No install: open the scanned PDF in Acrobat, choose Recognize Text (the prompt that '
            'appears when you try to highlight), and save. The saved file has a real text layer, so the '
            'sorter reads it normally. Acrobat can also do this for a whole folder at once through '
            'Tools > Action Wizard.',
            '  2. Give the sorter its own OCR: it needs Tesseract English data (eng.traineddata), '
            'either from a Tesseract install or placed in a folder named by the TESSDATA_PREFIX '
            'environment variable. This likely needs IT approval.',
        ]
    return ok, lines


if __name__ == '__main__':
    print('\n'.join(ocr_report()[1]))
