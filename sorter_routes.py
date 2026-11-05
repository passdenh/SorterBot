"""Single-workbook PathTbl routing rules. Never creates folders during preview."""
from __future__ import annotations
from dataclasses import dataclass
from pathlib import Path
from openpyxl import load_workbook
from sorter_periods import fiscal_start
from sorter_tables import rows_from_workbook


def norm(value):
    return ' '.join(str(value or '').strip().casefold().split())


RULE_COLUMNS = ('Client', 'Document Type', 'Pathway', 'Path Sequence', 'Fiscal Year Start')
RULE_LABELS = {v: v for v in RULE_COLUMNS}
SEQUENCES = {'subfolder/year/month', 'year/subfolder/month', 'none'}


@dataclass(frozen=True)
class Route:
    client: str
    document_type: str
    pathway: str
    path_sequence: str
    fiscal_start_month: str = ''
    route_row: str = ''
    # Compatibility: route prefix must always originate from the matching SorterTbl row.
    rename_prefix: str = ''

    @property
    def key(self):
        return (norm(self.client), norm(self.document_type))


def validate_routes(rows):
    seen = set()
    for index, row in enumerate(rows, 1):
        if not any(str(row.get(k, '') or '').strip() for k in RULE_COLUMNS):
            continue
        client = str(row.get('Client', '') or '').strip()
        kind = str(row.get('Document Type', '') or '').strip()
        pathway = str(row.get('Pathway', '') or '').strip()
        sequence = str(row.get('Path Sequence', '') or '').strip().casefold().replace(' ', '')
        if not client or not kind or not pathway or sequence not in SEQUENCES:
            raise ValueError(f'PathTbl entry {index} must have Client, Document Type, Pathway and one of {sorted(SEQUENCES)}')
        if any(token in pathway.replace('\\', '/').split('/') for token in ('.', '..')):
            raise ValueError(f'Unsafe Pathway in PathTbl entry {index}')
        fiscal_start(row.get('Fiscal Year Start', ''))
        key = (norm(client), norm(kind))
        if key in seen:
            raise ValueError(f'Duplicate PathTbl route for {client} / {kind}')
        seen.add(key)


def read_routes(path: Path) -> list[Route]:
    path = Path(path)
    if not path.is_file():
        raise ValueError(f'Sorter Brain workbook not found: {path}')
    wb = load_workbook(path, data_only=True, keep_links=False)
    try:
        rows = rows_from_workbook(wb, 'PathTbl')
    finally:
        wb.close()
    validate_routes(rows)
    routes = [Route(r['Client'], r['Document Type'], r['Pathway'],
                    r['Path Sequence'].casefold().replace(' ', ''), r['Fiscal Year Start'],
                    f'Pathfinder 3e!{r["_excel_row"]}')
              for r in rows if any(str(r.get(k, '')).strip() for k in RULE_COLUMNS)]
    if not routes:
        raise ValueError('PathTbl contains no routing rules')
    return routes


def choose_route(routes, client, document_type):
    found = [r for r in routes if r.key == (norm(client), norm(document_type))]
    if len(found) != 1:
        raise ValueError(f'No unique routing rule for client {client!r}, document type {document_type!r}')
    return found[0]
