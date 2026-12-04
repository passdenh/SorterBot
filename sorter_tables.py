"""Read and safely edit named Excel tables in the one Sorter Brain workbook.

No external connections. Editing is transactional, makes a timestamped backup,
and rejects stale edits. The original workbook is never changed by sorting.
"""
from __future__ import annotations

import os
import shutil
import tempfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries, get_column_letter


def canonical(value):
    return ' '.join(str(value or '').strip().casefold().replace('_', ' ').split())


TABLES = {
    'SorterTbl': ('Sorter Brain', ('Client', 'Document Type', 'Institution/provider',
                                 'Name on document', 'Account/Employer Identifier', 'Rename')),

    'PathTbl': ('Pathfinder 3e', ('Client', 'Document Type', 'Pathway',
                                'Path Sequence', 'Fiscal Year Start')),
}


# v0.9: the File Type column is optional for old workbooks but read and
# preserved whenever it exists in the user's SorterTbl.
OPTIONAL_COLUMNS = {'SorterTbl': ('File Type', 'Additional Identifiers', 'File Name Identifier'), 'PathTbl': ()}


@dataclass
class TableGrid:
    path: Path
    sha256: str
    table_name: str
    sheet_name: str
    start_row: int
    rows: list[dict]


def locate(wb, table_name):
    sheet_name, headers = TABLES[table_name]
    if sheet_name not in wb.sheetnames:
        raise ValueError(f'Missing worksheet {sheet_name!r} in Sorter Brain')
    ws = wb[sheet_name]
    if table_name not in ws.tables:
        raise ValueError(f'Missing named Excel table {table_name!r} on {sheet_name!r}')
    table = ws.tables[table_name]
    min_col, min_row, max_col, max_row = range_boundaries(table.ref)
    found = {}
    for col in range(min_col, max_col + 1):
        heading = canonical(ws.cell(min_row, col).value)
        if heading in found:
            raise ValueError(f'Duplicate table header {heading!r} in {table_name}')
        found[heading] = col
    # Accept the common spelling 'Filename Identifier' for the optional file-name column.
    if 'file name identifier' not in found and 'filename identifier' in found:
        found['file name identifier'] = found['filename identifier']
    missing = [h for h in headers if canonical(h) not in found]
    if missing:
        raise ValueError(f'{table_name} missing columns: {", ".join(missing)}')
    # Detect unwanted renamed/misplaced table columns without relying on column order.
    columns = {h: found[canonical(h)] for h in (*headers, *OPTIONAL_COLUMNS[table_name]) if canonical(h) in found}
    return ws, table, (min_col, min_row, max_col, max_row), columns


def rows_from_workbook(wb, table_name):
    ws, _, (_, min_row, _, max_row), columns = locate(wb, table_name)
    rows = []
    for line in range(min_row + 1, max_row + 1):
        row = {name: str(ws.cell(line, col).value).strip()
               if ws.cell(line, col).value is not None else '' for name, col in columns.items()}
        if any(row.values()):
            row['_excel_row'] = line
            rows.append(row)
    return rows


def load_table(path: Path, table_name: str) -> TableGrid:
    from sorter_core import file_hash
    path = Path(path).resolve()
    if path.suffix.lower() != '.xlsx' or not path.is_file():
        raise ValueError('Choose an existing Sorter Brain .xlsx workbook')
    wb = load_workbook(path, data_only=True, keep_links=False)
    try:
        ws, _, (_, min_row, _, _), _ = locate(wb, table_name)
        rows = rows_from_workbook(wb, table_name)
        return TableGrid(path, file_hash(path), table_name, ws.title, min_row, rows)
    finally:
        wb.close()


def save_table(grid: TableGrid, incoming: list[dict]) -> Path:
    from sorter_core import file_hash
    if file_hash(grid.path) != grid.sha256:
        raise ValueError('Sorter Brain changed since reload. Reload before saving; no changes written.')
    name = grid.table_name
    _, headers = TABLES[name]
    wb = load_workbook(grid.path, data_only=False, keep_links=False)
    temp = None
    try:
        ws, table, (min_col, min_row, max_col, max_row), columns = locate(wb, name)
        if ws.title != grid.sheet_name or min_row != grid.start_row:
            raise ValueError('Excel table moved or changed; reload before saving')
        # Only write managed columns that physically exist; never discard File Type.
        # A legacy table lacking File Type must be upgraded in Excel before
        # users can set a nonblank value through the GUI.
        optional_missing = set(OPTIONAL_COLUMNS[name]) - set(columns)
        needed = sorted(h for h in optional_missing
                        if any(str(obj.get(h, '') or '').strip() for obj in incoming))
        if needed:
            raise ValueError('Add the ' + ' and '.join(needed) + ' column(s) to SorterTbl in Excel '
                             'before saving values for them here.')
        sanitized = []
        for obj in incoming:
            row = {h: str(obj.get(h, '') or '').strip() for h in columns}
            if any(row.values()):
                sanitized.append(row)
        new_end = min_row + max(1, len(sanitized))
        # Protect cells outside the table: expanding cannot overwrite other content.
        for line in range(max_row + 1, new_end + 1):
            for col in range(min_col, max_col + 1):
                if ws.cell(line, col).value is not None:
                    raise ValueError('Cannot enlarge table: non-empty cells below it. Edit in Excel.')
        for other in ws.tables.values():
            if other.name == name:
                continue
            a, b, c, d = range_boundaries(other.ref)
            if min_col <= c and max_col >= a and min_row <= d and new_end >= b:
                raise ValueError('Cannot enlarge table into another Excel table')
        # Avoid overwriting formula columns outside managed table fields.
        for line in range(min_row + 1, max(max_row, new_end) + 1):
            for col in columns.values():
                ws.cell(line, col).value = None
        for index, row in enumerate(sanitized, min_row + 1):
            for heading, col in columns.items():
                ws.cell(index, col, value=row[heading] or None)
        # Keep an empty row when all rules are removed; valid Excel Table range.
        table.ref = f'{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{new_end}'
        if table.autoFilter is not None:
            table.autoFilter.ref = table.ref
        fd, filename = tempfile.mkstemp(prefix='.sorter-brain-', suffix='.xlsx', dir=grid.path.parent)
        os.close(fd)
        temp = Path(filename)
        wb.save(temp)
    finally:
        wb.close()
    try:
        # Confirm the resulting file can actually be loaded before replacement.
        check = load_workbook(temp, data_only=True, keep_links=False)
        try:
            rows_from_workbook(check, name)
        finally:
            check.close()
        if file_hash(grid.path) != grid.sha256:
            raise ValueError('Sorter Brain changed during save; no changes written.')
        stamp = datetime.now().strftime('%Y%m%d_%H%M%S_%f')
        backup = grid.path.with_name(f'{grid.path.stem}.backup-{stamp}.xlsx')
        shutil.copy2(grid.path, backup)
        os.replace(temp, grid.path)
        return backup
    finally:
        if temp is not None and temp.exists():
            temp.unlink()
