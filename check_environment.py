"""Local dependency diagnostics for the interpreter used by launcher batch files."""
import importlib
import sys
from pathlib import Path

REQUIRED = [('openpyxl','Excel xlsx and Brain tables'),
            ('pypdf','PDF first-pass reader'),
            ('pymupdf','Alternate PDF reader'),
            ('xlrd','Legacy .xls files')]

def main():
    print('Sorter Bot v1.0 environment check')
    print('Python executable:',sys.executable)
    print('Python version:',sys.version.split()[0])
    missing=[]
    for name, description in REQUIRED:
        try:
            module=importlib.import_module(name)
            version=getattr(module,'__version__','installed')
            print(f'OK      {name} ({version}) - {description}')
        except (ImportError, OSError) as exc:
            print(f'MISSING {name} - {description}: {type(exc).__name__}')
            missing.append(name)
    if missing:
        print('\nInstall from this folder with the exact launcher Python:')
        print(f'"{sys.executable}" -m pip install -r "{Path(__file__).resolve().parent / "requirements.txt"}"')
        print('Request IT approval for the package installation if required.')
        return 1
    print('\nAll required Python packages import successfully. This does not prove OCR or Windows permissions work.')
    print('To test whether scanned PDFs can be read (OCR), run check_ocr.bat.')
    return 0

if __name__=='__main__':
    raise SystemExit(main())
