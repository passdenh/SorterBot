"""Redacted structural inspection of both named tables, without client details."""
from __future__ import annotations
from pathlib import Path
from openpyxl import load_workbook
from sorter_tables import TABLES, locate


def inspect_brain(path: Path) -> str:
    path = Path(path)
    if not path.is_file():
        raise ValueError('Sorter Brain workbook not found')
    wb = load_workbook(path, data_only=False, keep_links=False)
    try:
        lines = ['SORTER BOT v0.8 — REDACTED STRUCTURE CHECK',
                 'No client names, account identifiers, document text, or folder paths.',
                 f'Workbook type: {path.suffix.lower()}', f'Worksheet count: {len(wb.worksheets)}']
        for table_name, (_, headings) in TABLES.items():
            try:
                _, table, (_, start, _, end), cols = locate(wb, table_name)
                lines.append(f'{table_name}: FOUND | data rows: {max(0,end-start)} | columns: {len(cols)}')
                lines.extend(f'  {name}: present' for name in headings)
            except ValueError as exc:
                # Table headings only; no information from cells or paths.
                lines.append(f'{table_name}: INCOMPATIBLE ({exc})')
        lines.append('READ ONLY — NO FILES SORTED; NO WORKBOOK CELLS MODIFIED.')
        return '\n'.join(lines)
    finally:
        wb.close()
