"""SorterTbl GUI editor: same workbook as the PathTbl, protected by backups."""
from __future__ import annotations
from pathlib import Path
from sorter_tables import load_table, save_table, TableGrid

COLUMNS = ('Client', 'Document Type', 'File Type', 'Institution/provider', 'Name on document',
           'Account/Employer Identifier', 'Rename', 'Additional Identifiers', 'File Name Identifier')
COLUMN_LABELS = {key: key for key in COLUMNS}
BrainGrid = TableGrid


def load_brain_grid(path: Path, sheet_hint: str = '') -> TableGrid:
    return load_table(path, 'SorterTbl')


def save_brain_grid(grid: TableGrid, rows: list[dict]) -> Path:
    return save_table(grid, rows)


def read_last_sort(reports: Path) -> tuple[str, list[dict]]:
    import csv
    matches = sorted(Path(reports).glob('*_SORT_REPORT.csv'), reverse=True) if Path(reports).exists() else []
    if not matches:
        return '', []
    with matches[0].open(newline='', encoding='utf-8-sig') as handle:
        entries = list(csv.DictReader(handle))
    return (entries[0].get('timestamp', '') if entries else matches[0].stem, entries)
