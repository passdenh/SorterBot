from __future__ import annotations
 
import csv
import getpass
import hashlib
import json
import math
import os
import re
import shutil
import sys
import unicodedata
from dataclasses import asdict, dataclass, field, replace
from datetime import datetime, date, timedelta
from pathlib import Path
from typing import Optional
 
from sorter_periods import ReviewNeeded, PeriodChoice, extract_period, fiscal_start, year_folder, select_month_folder, reconciliation_heading_present, safe_previous_month_inference, TRUST_INFERRED_PREFIX
from sorter_routes import Route, read_routes, choose_route, norm as route_norm
from sorter_tables import rows_from_workbook, locate
 
from openpyxl import load_workbook
from pypdf import PdfReader
 
APP_ROOT = (Path(sys.executable).resolve().parent if getattr(sys, 'frozen', False)
            else Path(__file__).resolve().parent)
SUPPORTED_TYPES = {'.pdf', '.xlsx', '.xlsm', '.xls', '.csv', '.txt'}
HEADERS = {
    'client': ('client',), 'document_type': ('document type',),
    'file_type': ('file type',),
    'provider': ('institution/provider',), 'name_on_document': ('name on document',),
    'identifier': ('account/employer identifier',), 'rename_prefix': ('rename',),
}
REQUIRED_HEADERS = set(HEADERS) - {'file_type'}
CSV_COLUMNS = ['timestamp', 'run_id', 'status', 'source_filename', 'source_path', 'target_filename',
               'target_path', 'client', 'document_type', 'document_period', 'document_date', 'period_evidence', 'year_folder', 'month_folder',
               'rule_row', 'path_sequence', 'match_evidence', 'reason', 'sha256', 'review_decision', 'original_review_reason', 'reviewed_by', 'reviewed_at', 'routing_source', 'manual_correction', 'review_notes',
               'original_client', 'original_document_type', 'original_period', 'original_target_path']
 
 
@dataclass(frozen=True)
class Rule:
    client: str
    document_type: str
    file_type: str
    provider: str
    name_on_document: str
    identifier: str
    rename_prefix: str
    pathway: str
    rule_row: str
    fiscal_start_month: str = ''
    date_label: str = ''
    additional_identifiers: str = ''
    file_name_identifier: str = ''
 
 
@dataclass
class Item:
    source_filename: str
    source_path: str
    status: str
    reason: str = ''
    review_decision: str = ''  # APPROVED / REJECTED, or blank for automated decisions
    original_review_reason: str = ''
    reviewed_by: str = ''
    reviewed_at: str = ''
    target_filename: str = ''
    target_path: str = ''
    client: str = ''
    document_type: str = ''
    rule_row: str = ''
    match_evidence: str = ''
    document_period: str = ''
    document_date: str = ''  # YYYY-MM-DD, verified exact date on document or human override
    period_evidence: str = ''
    year_folder: str = ''
    month_folder: str = ''
    folder_base: str = ''  # internal: recheck conventions on approval
    fiscal_month_number: int = 1
    default_month_style: str = '##-MMM'
    post_month_folder: str = ''  # year/subfolder/month: document-type folder
    path_sequence: str = ''
    routing_source: str = ''
    identification_prefix: str = ''  # account-specific prefix from matching Brain row
    manual_correction: str = ''
    review_notes: str = ''
    original_client: str = ''
    original_document_type: str = ''
    original_period: str = ''
    original_target_path: str = ''
    sha256: str = ''
    auto_identified: bool = False  # internal: only strong matches qualify for automatic suffixes
    size: int = 0
    mtime_ns: int = 0
 
 
@dataclass
class Plan:
    brain_path: str
    brain_hash: str
    source: str
    destination_root: str
    reports_folder: str
    rules_count: int
    items: list[Item]
    routes: list[Route] = field(default_factory=list)
    route_brain_path: str = ''
    route_brain_hash: str = ''
    fiscal_by_client: dict = field(default_factory=dict)
    allow_absolute_paths: bool = False
    month_style: str = '##-MMM'
    identification_rules: list[Rule] = field(default_factory=list)
    scan_started: str = ''          # ISO time this scan began; becomes "last run" once finalized
    filter_note: str = ''           # plain-English description of the active date filter
    skipped_by_date: int = 0        # files left out because they were older than the cutoff
    skipped_unsupported: int = 0    # files left out because the sorter cannot read the type
 
 
def normalize(value: object) -> str:
    """Basic text normalization; does NOT fuzzily guess names/accounts."""
    text = unicodedata.normalize('NFKC', str(value or '')).casefold()
    return re.sub(r'[^a-z0-9]+', ' ', text).strip()
 
 
def compact(value: object) -> str:
    return re.sub(r'[^a-z0-9]', '', unicodedata.normalize('NFKC', str(value or '')).casefold())
 
 
def header_key(value: object) -> str:
    v = normalize(value)
    for key, aliases in HEADERS.items():
        if any(v == normalize(a) for a in aliases):
            return key
    return ''
 
 
def clean(v: object) -> str:
    return str(v).strip() if v is not None else ''
 
 
def parse_file_type(file_type: str) -> str:
    value = file_type.strip().casefold().lstrip('.')
    aliases = {'excel': 'excel', 'spreadsheet': 'excel', 'xls': 'excel',
               'xlsx': 'excel', 'xlsm': 'excel', 'csv': 'excel',
               'acrobat': 'pdf', 'adobe pdf': 'pdf', 'pdf document': 'pdf',
               'text': 'txt'}
    return aliases.get(value, value)
 
 
def file_type_compatible(rule_file_type: str, extension: str) -> bool:
    configured = parse_file_type(rule_file_type)
    ext = extension.casefold().lstrip('.')
    return (not configured or configured == ext or
            (configured == 'excel' and ext in {'xlsx', 'xlsm', 'xls', 'csv'}))
 
 
def read_named_source(workbook) -> str:
    """Read optional Source_Folder / source_file named Excel cell."""
    collections = [workbook.defined_names] + [ws.defined_names for ws in workbook.worksheets]
    for collection in collections:
        for name, defined in collection.items():
            if normalize(name) not in {'source folder', 'sourcefolder', 'source file', 'sourcefile'}:
                continue
            try:
                targets = list(defined.destinations)
            except (AttributeError, TypeError):
                targets = []
            if len(targets) == 1:
                sheet, ref = targets[0]
                cell = workbook[sheet][ref]
                if not isinstance(cell, tuple):
                    return clean(cell.value)
            if defined.attr_text and defined.attr_text.startswith('"'):
                return defined.attr_text.strip('"')
    return ''
 
 
def find_brain_sheet(workbook, sheet_hint: str = ''):
    """Compatibility helper for redacted structure inspection."""
    ws, _, (_, row, _, _), columns = locate(workbook, 'SorterTbl')
    mapping = {key: columns[label] - 1 for key, label in {
        'client': 'Client', 'document_type': 'Document Type',
        'provider': 'Institution/provider', 'name_on_document': 'Name on document',
        'identifier': 'Account/Employer Identifier', 'rename_prefix': 'Rename',
        'file_type': 'File Type'
    }.items()}
    return ws, row, mapping
 
 
def read_rules(brain: Path, sheet_hint: str = '') -> tuple[list[Rule], str]:
    """Read ONLY the named SorterTbl, independent of Excel column positions."""
    if not Path(brain).is_file():
        raise ValueError(f'Brain workbook does not exist: {brain}')
    wb = load_workbook(brain, read_only=False, data_only=True, keep_links=False)
    try:
        source = read_named_source(wb)
        records = rows_from_workbook(wb, 'SorterTbl')
        rules = []
        for row in records:
            if not row['Client'] or not row['Document Type']:
                raise ValueError(f'SorterTbl row {row["_excel_row"]}: Client and Document Type required')
            # Blank Rename is permitted only for a date-free direct-drop route.
            rules.append(Rule(
                client=row['Client'], document_type=row['Document Type'], file_type=row.get('File Type', ''),
                provider=row['Institution/provider'], name_on_document=row['Name on document'],
                identifier=row['Account/Employer Identifier'], rename_prefix=row['Rename'],
                pathway='', rule_row=f'Sorter Brain!{row["_excel_row"]}',
                additional_identifiers=row.get('Additional Identifiers', ''),
                file_name_identifier=row.get('File Name Identifier', '')))
        if not rules:
            raise ValueError('SorterTbl has no usable identification rules')
        return rules, source
    finally:
        wb.close()
 
 
def client_fiscal_starts(rules: list[Rule]) -> dict[str, int]:
    """Fiscal settings are exclusively managed by PathTbl in v0.8."""
    return {}
 
 
# Titles, client codes, and billing dates frequently occupy merged or
# irregular rows above the transaction table. Inspect the beginning of EVERY
# sheet independently before the capped deep scan; otherwise the first large
# worksheet can starve the other sheet headers.
SHEET_LABEL = re.compile(r'(?i)\b(?:company\s+(?:code|number|name)|'
                         r'employer\s+(?:code|number|name)|invoice\s+date|'
                         r'billing\s+date|pay\s+date|p\s*/\s*e\s+date|'
                         r'period\s+(?:ending|end)|statement\s+date)\b')
 
 
def _spreadsheet_header_context(sheet_title: str, rows: list[list[str]]) -> list[str]:
    out = ['SHEET HEADER: ' + sheet_title]
    for row_number, values in enumerate(rows, start=1):
        active = [(i, str(v).strip()) for i, v in enumerate(values) if v is not None and str(v).strip()]
        if not active:
            continue
        # Preserve cell boundaries (including the top left company code) as
        # independent strings for identifier matching and date diagnostics.
        out.append('  '.join(text for _, text in active))
        for pos,(index,value) in enumerate(active):
            if SHEET_LABEL.search(value):
                if (pos + 1 < len(active) and active[pos+1][0] <= index + 2
                        and not SHEET_LABEL.search(active[pos+1][1])):
                    out.append(value + ': ' + active[pos+1][1])
                elif row_number < len(rows):
                    next_row = rows[row_number]
                    if index < len(next_row) and str(next_row[index]).strip():
                        out.append(value + ': ' + str(next_row[index]).strip())
    return out
 
 
def extract_document(path: Path, max_pdf_pages: int = 12,
                     max_sheet_cells: int = 6000, enable_ocr: bool = False) -> str:
    """Local-only staged extraction; focus first page and avoid slow full-workbook scans.
 
    pypdf native extraction -> PyMuPDF alternative -> optional *local* OCR.
    Encrypted PDFs that cannot open with an empty password are held for review.
    OCR requires an approved Tesseract/tessdata setup; never sends data to cloud.
    """
    ext = path.suffix.lower()
    texts: list[str] = []
    if ext == '.pdf':
        # Suppress repetitive low-level warnings while retaining meaningful
        # extraction failures in the REVIEW record.
        import logging
        pdf_logger = logging.getLogger('pypdf')
        previous_level = pdf_logger.level
        pdf_logger.setLevel(logging.ERROR)
        pypdf_problem = None
        try:
            reader = PdfReader(str(path), strict=False)
            if reader.is_encrypted:
                try:
                    unlocked = reader.decrypt('')
                except Exception as error:
                    raise ReviewNeeded('PDF requires a password or unsupported encryption') from error
                if not unlocked:
                    raise ReviewNeeded('PDF requires a password; leave unsorted for review')
            for page in reader.pages[:max_pdf_pages]:
                try:
                    texts.append(page.extract_text(extraction_mode='plain') or '')
                except Exception:
                    texts.append('')
        except ReviewNeeded:
            raise
        except Exception as exc:
            pypdf_problem = exc
        finally:
            pdf_logger.setLevel(previous_level)
        native = '\n'.join(texts)
        # Compare usable date context, not only extracted character count.
        # Some PDFs have a long text layer whose dates are separated from
        # their labels by a bad reading order.
        def date_quality(value: str) -> int:
            from sorter_periods import _dates, NEGATIVE_DATE_CONTEXT
            patterns = re.compile(
                r'(?i)\b(?:statement\s+period|billing\s+period|opening/closing\s+date|'
                r'period\s+(?:start|end|ending)|statement\s+date|closing\s+date|'
                r'pay\s+date|check\s+date|invoice\s+date|as\s+of\s+date)\b')
            lines=[line.strip() for line in value.splitlines()[:260] if line.strip()]
            score=0
            for i,line in enumerate(lines):
                if len(line)>300 or NEGATIVE_DATE_CONTEXT.search(line):
                    continue  # merged columns are not reliable evidence
                dates=_dates(line)
                if dates:
                    score+=min(2,len(dates))
                if patterns.search(line):
                    nearby=dates or (_dates(lines[i+1]) if i+1<len(lines) and len(lines[i+1])<200 else [])
                    if nearby:
                        score+=12
            # A text layout with huge merged lines is usually visually sorted
            # but unsuitable for interpreting dates or their labels.
            if lines and sum(len(line)>300 for line in lines)/len(lines)>0.2:
                score-=15
            return score
        if len(normalize(native)) < 30 or date_quality(native) < 9:
            try:
                import pymupdf
                with pymupdf.open(str(path)) as pdf:
                    if pdf.needs_pass and not pdf.authenticate(''):
                        raise ReviewNeeded('PDF requires a password; leave unsorted for review')
                    page_list=list(pdf)[:max_pdf_pages]
                    options=[native]
                    for sorted_layout in (False,True):
                        options.append('\n'.join(page.get_text('text',sort=sorted_layout) or ''
                                                 for page in page_list))
                    # Use highest usable-date quality. On ties, retain the
                    # original reader, unless it has practically no text.
                    native=max(options,key=lambda value:(date_quality(value),len(normalize(value)) >= 30))
                    if enable_ocr and len(normalize(native)) < 30:
                        ocr_parts = []
                        for page in page_list[:min(2,max_pdf_pages)]:
                            try:
                                ocr_page = page.get_textpage_ocr(language='eng', dpi=200, full=True)
                                ocr_parts.append(page.get_text('text', textpage=ocr_page))
                            except Exception as exc:
                                raise ReviewNeeded('Local OCR unavailable or failed; install approved Tesseract and language data, '
                                                   'or open the PDF in Acrobat, run Recognize Text, and save it') from exc
                        ocr='\n'.join(ocr_parts)
                        if len(normalize(ocr)) > len(normalize(native)):
                            native=ocr
            except ReviewNeeded:
                raise
            except ImportError:
                pass
            except Exception as exc:
                if pypdf_problem is not None and not native:
                    raise ReviewNeeded(f'PDF text reader could not open document ({type(exc).__name__}); inspect locally') from exc
        return native
    if ext in ('.xlsx', '.xlsm'):
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                top_rows = []
                # Some exporters (payroll systems) omit the sheet size, so read-only mode reports None.
                for row in ws.iter_rows(min_row=1,max_row=min(80,ws.max_row or 80),max_col=min(70,ws.max_column or 70),values_only=True):
                    top_rows.append([v.isoformat() if hasattr(v, 'isoformat') else
                                     (str(int(v)) if isinstance(v,float) and v.is_integer() else
                                      str(v) if v is not None else '') for v in row])
                texts.extend(_spreadsheet_header_context(ws.title,top_rows))
            remaining = max_sheet_cells
            for ws in wb.worksheets:
                texts.append(ws.title)
                headers = []
                for row_index, row in enumerate(ws.iter_rows(values_only=True)):
                    rendered = []
                    cells = []
                    for column_index, v in enumerate(row):
                        if remaining <= 0:
                            break
                        if v is not None:
                            from datetime import date as _date, datetime as _datetime
                            value = v.isoformat() if isinstance(v, (_datetime, _date)) else str(v)
                            rendered.append(value)
                            cells.append((column_index, value))
                        remaining -= 1
                    if row_index == 0:
                        headers = [str(v).strip() if v is not None else '' for v in row]
                    if rendered:
                        texts.append('  '.join(rendered))
                        # Keep individual cell values and their column headers
                        # intact for "Company Code" and "Selection Criteria".
                        if row_index > 0:
                            for column_index, value in cells[:24]:
                                if column_index < len(headers) and headers[column_index]:
                                    texts.append(headers[column_index] + ': ' + value)
                    if remaining <= 0:
                        break
                if remaining <= 0:
                    break
        finally:
            wb.close()
    elif ext == '.xls':
        try:
            import xlrd
        except ImportError as exc:
            raise ReviewNeeded('Legacy XLS reader not installed (run pip install -r requirements.txt)') from exc
        book = xlrd.open_workbook(str(path), on_demand=True)
        try:
            # Preflight the first 80 rows of each sheet before scanning body
            # values. For .xls convert Excel date cells using the workbook epoch.
            for ws in book.sheets():
                top_rows=[]
                for i in range(min(80,ws.nrows)):
                    vals=[]
                    for c in range(min(70,ws.ncols)):
                        cell=ws.cell(i,c) if hasattr(ws,'cell') else None
                        if cell is None:
                            val=ws.cell_value(i,c)
                            if isinstance(val,float) and val.is_integer():
                                val=str(int(val))
                            vals.append(str(val) if val is not None else '')
                            continue
                        if cell.ctype==getattr(xlrd,'XL_CELL_DATE',3):
                            try:
                                val=xlrd.xldate_as_datetime(cell.value,book.datemode).date().isoformat()
                            except ValueError:
                                val=str(cell.value)
                        elif cell.ctype==getattr(xlrd,'XL_CELL_NUMBER',2) and cell.value==int(cell.value):
                            val=str(int(cell.value))
                        else:
                            val=str(cell.value) if cell.value is not None else ''
                        vals.append(val)
                    top_rows.append(vals)
                texts.extend(_spreadsheet_header_context(ws.name,top_rows))
            remaining = max_sheet_cells
            for ws in book.sheets():
                texts.append(ws.name)
                headers=[]
                for row_num in range(ws.nrows):
                    if remaining <= 0:
                        break
                    stop = min(ws.ncols, remaining)
                    cells=[]
                    for c in range(stop):
                        cell=ws.cell(row_num,c) if hasattr(ws,'cell') else None
                        if cell is None:
                            v=ws.cell_value(row_num,c)
                            if v in ('',None):
                                continue
                            cells.append((c,str(int(v)) if isinstance(v,float) and v.is_integer() else str(v)))
                            continue
                        if cell.ctype in (getattr(xlrd,'XL_CELL_EMPTY',0), getattr(xlrd,'XL_CELL_BLANK',6)):
                            continue
                        if cell.ctype==getattr(xlrd,'XL_CELL_DATE',3):
                            try:
                                value=xlrd.xldate_as_datetime(cell.value,book.datemode).date().isoformat()
                            except ValueError:
                                value=str(cell.value)
                        elif cell.ctype==getattr(xlrd,'XL_CELL_NUMBER',2) and cell.value==int(cell.value):
                            value=str(int(cell.value))  # Company code 12345, not 12345.0
                        else:
                            value=str(cell.value)
                        if value.strip():
                            cells.append((c,value))
                    if row_num==0:
                        headers=[str(ws.cell_value(0,c)).strip() for c in range(stop)]
                    if cells:
                        texts.append('  '.join(v for _,v in cells))
                        if row_num>0:
                            for c,value in cells[:24]:
                                if c<len(headers) and headers[c]:
                                    texts.append(headers[c]+': '+value)
                    remaining -= stop
                if remaining <= 0:
                    break
        finally:
            book.release_resources()
    elif ext in ('.txt', '.csv'):
        with path.open('r', encoding='utf-8-sig', errors='replace') as file:
            texts.append(file.read(200_000))
    else:
        raise ReviewNeeded(f'Unsupported file type: {ext}')
    return '\n'.join(texts)
 
 
def trust_rule_fingerprint(rule: Rule) -> str:
    """Fingerprint an exact Brain rule, not its movable Excel row number.
 
    Any material change to these fields requires fresh explicit approval.
    """
    fields = (rule.client, rule.document_type, rule.file_type, rule.provider,
              rule.name_on_document, rule.identifier, rule.additional_identifiers)
    values = [normalize(value) for value in fields]
    if rule.file_name_identifier:   # appended only when used, so existing approvals stay valid
        values.append('file name identifier: ' + normalize(rule.file_name_identifier))
    payload = json.dumps(values, ensure_ascii=True)
    return hashlib.sha256(payload.encode('utf-8')).hexdigest()
 
 
def is_statement_type(document_type: str) -> bool:
    key = normalize(document_type)
    return 'statement' in key and 'reconcil' not in key
 
 
def approved_trust_inference(rule: Rule, settings: dict, trust_mode: bool) -> bool:
    approvals = settings.get('trust_previous_month_approved_rule_ids', [])
    return (trust_mode and is_statement_type(rule.document_type) and
            isinstance(approvals, list) and trust_rule_fingerprint(rule) in approvals)
 
 
def choose_strongest_auto(candidates: list[RuleAssessment]) -> RuleAssessment | None:
    """Strict evidence superset wins only within one client/doc type.
 
    A missing name on one otherwise identical rule must not block the
    uniquely more specific rule; conflicting identities remain REVIEW.
    """
    if not candidates:
        return None
    if len(candidates) == 1:
        return candidates[0]
    keys = {(normalize(a.rule.client), normalize(a.rule.document_type)) for a in candidates}
    if len(keys) != 1:
        return None
    winners = []
    for a in candidates:
        attrs = set(a.matched)
        if all(a is other or attrs > set(other.matched) for other in candidates):
            winners.append(a)
    return winners[0] if len(winners) == 1 else None
 
 
def primary_identifier_in_header(raw_text: str, identifier: str,
                                 all_identifiers: list[str]) -> bool:
    """Only resolve multiple IDs when an explicitly labeled account in report
    header identifies the qualifying rule uniquely. Never assume leftmost ID.
    """
    if not identifier or not contains_identifier(raw_text, identifier):
        return False
    header_lines = [line.strip() for line in raw_text.splitlines() if line.strip()][:14]
    labeled = [line for line in header_lines if re.search(
        r'(?i)\b(?:primary\s+)?(?:account\s*(?:no\.?|number|#)|account:|acct\s*(?:no\.?|#|:))', line)]
    if not labeled:
        return False
    present = {compact(value) for value in all_identifiers
               if any(contains_identifier(line, value) for line in labeled)}
    return present == {compact(identifier)}
 
 
def contains_phrase(haystack_norm: str, needle: str) -> bool:
    v = normalize(needle)
    return bool(v) and f' {v} ' in f' {haystack_norm} '
 
 
def literal_identifier_match(raw: str, identifier: str) -> bool:
    if len(compact(identifier)) < 4:
        return False
    return bool(re.search(r'(?<![A-Za-z0-9])'+re.escape(identifier.strip())+r'(?![A-Za-z0-9])',raw,re.I))
 
 
def csv_primary_account_match(path: Path, assessments):
    """Disambiguate ONLY with a unique column-1 account plus column-2 name pair."""
    try:
        with path.open(encoding='utf-8-sig',errors='replace',newline='') as f:
            rows=list(csv.reader(f))[:30]
    except (OSError,csv.Error):
        return None
    winners=set()
    for row in rows:
        if len(row)<2:
            continue
        for a in assessments:
            if (a.identifier_matched and a.rule.name_on_document and
                contains_identifier(row[0],a.rule.identifier) and
                contains_phrase(normalize(row[1]),a.rule.name_on_document)):
                winners.add(a.rule.rule_row)
    return next((a for a in assessments if a.rule.rule_row in winners),None) if len(winners)==1 else None
 
 
def pdf_page_header_account(path: Path, candidates, header_lines: int = 3):
    """Pick the statement's OWN account when several known IDs are printed.
 
    Bank statements (Chase relationship accounts, etc.) repeat the primary
    account number in every page header, while sibling accounts appear only in
    fee/relationship tables. Exactly one candidate must appear in the first
    few lines of at least two pages (or the only page) and no other candidate
    may appear in any page header. Anything else stays in REVIEW.
    """
    try:
        reader = PdfReader(str(path), strict=False)
        if reader.is_encrypted and not reader.decrypt(''):
            return None
        heads = []
        for page in reader.pages[:12]:
            text = page.extract_text(extraction_mode='plain') or ''
            heads.append('\n'.join([l for l in text.splitlines() if l.strip()][:header_lines]))
    except Exception:
        return None
    if not heads:
        return None
    need = min(2, len(heads))
    hits = {}
    for a in candidates:
        n = sum(contains_identifier(h, a.rule.identifier) for h in heads)
        if n:
            hits[a.rule.rule_row] = n
    qualified = [row for row, n in hits.items() if n >= need]
    if len(hits) == 1 and len(qualified) == 1:
        return next((a for a in candidates if a.rule.rule_row == qualified[0]), None)
    return None
 
 
def contains_identifier(raw_text: str, identifier: str) -> bool:
    """Match an ID as complete contiguous tokens, never inside a longer number.
 
    Example: 1234 does NOT match 123456. ACC-123456 also matches ACC 123456.
    """
    expected = compact(identifier)
    if len(expected) < 4:
        return False
    for line in raw_text.splitlines():
        tokens = re.findall(r'[a-z0-9]+', unicodedata.normalize('NFKC', line).casefold())
        for i in range(len(tokens)):
            combined = ''
            for token in tokens[i:i+7]:
                combined += token
                if combined == expected:
                    return True
                if len(combined) >= len(expected):
                    break
    return False
 
 
# --------------------------------------------------------------------------
# v1.4.1: when several Brain account numbers appear, which is the statement's OWN?
# A sibling account is typically printed only in transfer lines such as
# "XFER TO : <other account>", which name the counterparty, not the statement.
# --------------------------------------------------------------------------
XFER_WORDS = {'xfer', 'x-fer', 'xfr', 'transfer', 'tfr', 'trf', 'trnsfr'}
XFER_FILLER = {'to', 'from', 'fr', 'chk', 'checking', 'sav', 'savings', 'acct', 'account',
               'a/c', 'no', 'number', 'ending', 'end', 'in', 'of'}


def _ends_with_transfer_phrase(text: str) -> bool:
    """True if text ends like 'XFER TO :' or 'Transfer from savings acct'.

    Deliberately narrow: only transfer words plus a few filler words may sit
    between the transfer word and the end, so 'TRANSFER FEE FOR ACCOUNT' is not
    mistaken for a counterparty reference.
    """
    words = re.findall(r'[a-z0-9/]+(?:-[a-z0-9/]+)*', unicodedata.normalize('NFKC', text).casefold())
    i, steps = len(words) - 1, 0
    while i >= 0 and words[i] in XFER_FILLER and steps < 4:
        i, steps = i - 1, steps + 1
    return i >= 0 and words[i] in XFER_WORDS


def identifier_contexts(raw_text: str, identifier: str) -> list[tuple[str, str]]:
    """Every place the ID appears as complete tokens: (text before it on its line, previous non-blank line)."""
    expected = compact(identifier)
    if len(expected) < 4:
        return []
    found, previous = [], ''
    for line in raw_text.splitlines():
        text = unicodedata.normalize('NFKC', line).casefold()
        spans = [(m.group(), m.start()) for m in re.finditer(r'[a-z0-9]+', text)]
        for i in range(len(spans)):
            combined = ''
            for token, _start in spans[i:i + 7]:
                combined += token
                if combined == expected:
                    found.append((text[:spans[i][1]], previous))
                    break
                if len(combined) >= len(expected):
                    break
        if text.strip():
            previous = text
    return found


def account_roles(raw_text: str, assessments) -> dict[str, tuple[int, int]]:
    """Per distinct identifier: (appearances as the account itself, appearances in transfer lines)."""
    roles: dict[str, tuple[int, int]] = {}
    for a in assessments:
        key = compact(a.rule.identifier)
        if not key or key in roles:
            continue
        own = transfer = 0
        for before, previous in identifier_contexts(raw_text, a.rule.identifier):
            dangling = not re.search(r'[a-z0-9]', before) and _ends_with_transfer_phrase(previous)
            if _ends_with_transfer_phrase(before) or dangling:
                transfer += 1
            else:
                own += 1
        roles[key] = (own, transfer)
    return roles


def primary_account_by_context(raw_text: str, matched, eligible):
    """The one eligible rule whose account number is the statement's own, else None.

    Requires EXACTLY one identifier that appears outside transfer lines, and every
    other matched identifier to appear only inside transfer lines. Anything less
    clear (two accounts both printed as accounts, or no clear owner) stays in REVIEW.
    """
    if any(not a.rule.identifier for a in matched):
        return None   # a file-name-only match is not decided by transfer lines
    roles = account_roles(raw_text, matched)
    owners = [key for key, (own, _transfer) in roles.items() if own > 0]
    if len(owners) != 1:
        return None
    if any(transfer == 0 for key, (own, transfer) in roles.items() if key != owners[0]):
        return None
    picked = [a for a in eligible if compact(a.rule.identifier) == owners[0]]
    return picked[0] if len(picked) == 1 else None


# --------------------------------------------------------------------------
# v1.5: optional "File Name Identifier" Brain column.
# Some systems (payroll exports) put the only definite client code in the FILE NAME,
# not in the cells. A row opts in by filling that column; blank means the file name
# is ignored for that row, exactly as before.
# --------------------------------------------------------------------------
FILE_NAME_ID_MIN = 6   # file names are full of dates and counters, so require a distinctive code


def file_name_identifier_matches(filename: str, identifier: str) -> bool:
    """True when the code appears in the file name as complete tokens (ignores case, hyphens, spaces)."""
    if len(compact(identifier)) < FILE_NAME_ID_MIN:
        return False
    return contains_identifier(filename or '', identifier)


def rule_identity(rule: Rule) -> str:
    """Key for 'which account/employer is this rule': document ID plus file-name ID."""
    key = compact(rule.identifier)
    if rule.file_name_identifier:
        key += '|file:' + compact(rule.file_name_identifier)
    return key


ACCOUNT_LABEL = re.compile(r'(?i)^\s*(?:primary\s+)?(?:account\s*(?:number|no\.?|#)|acct\.?\s*(?:no\.?|#))\s*[:#]')
PAGE_HEADER_BASIS = 'page header'


def labeled_header_pages(path: Path, matched, window: int = 30):
    """({identifier: pages whose top lines carry an 'Account Number:' label with it}, page count), or None."""
    try:
        reader = PdfReader(str(path), strict=False)
        if reader.is_encrypted and not reader.decrypt(''):
            return None
        tops = []
        for page in reader.pages[:12]:
            text = page.extract_text(extraction_mode='plain') or ''
            tops.append([l for l in text.splitlines() if l.strip()][:window])
    except Exception:
        return None
    counts: dict[str, int] = {}
    for a in matched:
        key = compact(a.rule.identifier)
        if key and key not in counts:
            counts[key] = sum(any(ACCOUNT_LABEL.match(l) and contains_identifier(l, a.rule.identifier) for l in top)
                              for top in tops)
    return counts, len(tops)


def pdf_labeled_header_account(path: Path, matched, eligible, window: int = 30):
    """The one eligible rule whose number carries the page's 'Account Number:' label on most pages, else None.

    Chase-style statements repeat 'Account Number: <this account>' near the top of every page, but junk lines
    (barcode ids, page tags) can push it past the first few lines. A sibling account is printed only as a
    section heading (for example 'ACCOUNT <other>' in service-charge detail), never as the page label.
    Requires: the label on at least half the pages (minimum two); no other matched account on any page label.
    """
    if any(not a.rule.identifier for a in matched):
        return None
    result = labeled_header_pages(path, matched, window)
    if result is None:
        return None
    counts, total = result
    if total < 2:
        return None
    need = max(2, math.ceil(total / 2))
    owners = [key for key, n in counts.items() if n >= need]
    if len(owners) != 1 or any(n > 0 for key, n in counts.items() if key != owners[0]):
        return None
    picked = [a for a in eligible if compact(a.rule.identifier) == owners[0]]
    return picked[0] if len(picked) == 1 else None


def resolve_primary_pdf_account(path: Path, raw_text: str, matched, eligible):
    """Which of several known account numbers is this PDF's own? Returns (assessment or None, basis text).

    Evidence is tried from strongest to weakest and the first that is decisive wins:
      1. a page header that names it (first lines of the pages);
      2. the 'Account Number:' label near the top of most pages;
      3. the other account numbers appear only inside transfer lines.
    """
    selected = pdf_page_header_account(path, eligible)
    if selected:
        return selected, PAGE_HEADER_BASIS
    selected = pdf_labeled_header_account(path, matched, eligible)
    if selected:
        return selected, 'only this account number carries the "Account Number:" label on the page headers'
    selected = primary_account_by_context(raw_text, matched, eligible)
    if selected:
        return selected, 'the other Brain account number(s) appear only in transfer lines'
    return None, ''


def document_type_matches(text_norm: str, doc_type: str, aliases: dict[str, list[str]]) -> bool:
    if not doc_type:
        return False  # categories required for safe auto-sort
    alternatives = [doc_type] + aliases.get(normalize(doc_type), [])
    return any(contains_phrase(text_norm, term) for term in alternatives)
 
 
@dataclass(frozen=True)
class RuleAssessment:
    """Evidence evaluation: file type is a prerequisite, not identity evidence."""
    rule: Rule
    matched: tuple[str, ...]
    missing: tuple[str, ...]
    identifier_matched: bool
    auto_eligible: bool
    suggestable: bool
    id_label: str = 'identifier'
 
    @property
    def evidence(self) -> str:
        return 'Matched: ' + (', '.join(((self.id_label,) if self.identifier_matched else ()) + self.matched) or 'none') + '; missing: ' + (', '.join(self.missing) or 'none')
 
    @property
    def priority(self) -> tuple[int, int]:
        return (int(self.identifier_matched), len(self.matched))
 
 
def assess_rule(rule: Rule, extension: str, raw_text: str,
                aliases: dict[str, list[str]], filename: str = '') -> RuleAssessment | None:
    """Account/employee ID + one INDEPENDENT attribute allows automatic sorting.
 
    File type merely narrows the search; it cannot serve as the second field.
    A blank or missing ID ALWAYS prevents automatic movement, even if every
    other attribute matches. Other configured attributes are corroborating,
    not individually mandatory. We do not fuzzy-match account identifiers.
    """
    if not file_type_compatible(rule.file_type, extension):
        return None
    # Account names such as "American Express" are valid reconciliation
    # identifiers but appear in unrelated statements. A reconciliation must
    # first carry independent evidence of its DOCUMENT TYPE near the top.
    if 'reconcil' in normalize(rule.document_type) and not reconciliation_heading_present(raw_text):
        return None
    normalized = normalize(raw_text)
    matched, missing = [], []
    # Do not count the same literal phrase twice under different Brain columns.
    seen = {compact(v) for v in (rule.identifier, rule.file_name_identifier) if v}
    # Document Type is a classification OUTPUT, not text evidence required
    # to appear verbatim in statements or transaction reports.
    for field, value in (('name_on_document', rule.name_on_document),
                         ('provider', rule.provider), ('client', rule.client)):
        if not value:
            continue
        normalized_value = compact(value)
        if normalized_value in seen:
            continue
        seen.add(normalized_value)
        ok = (document_type_matches(normalized, value, aliases) if field == 'document_type'
              else contains_phrase(normalized, value))
        (matched if ok else missing).append(field)
    extras=[t.strip() for t in re.split(r'[|;]',rule.additional_identifiers) if t.strip()]
    if extras and any(contains_phrase(normalized,term) for term in extras):
        matched.append('additional_identifiers')
    # A blank File Name Identifier means the file name is ignored for this rule.
    document_ok = (not rule.identifier) or contains_identifier(raw_text, rule.identifier)
    name_ok = (not rule.file_name_identifier) or file_name_identifier_matches(filename, rule.file_name_identifier)
    id_configured = bool(rule.identifier or rule.file_name_identifier)
    id_matched = id_configured and document_ok and name_ok
    if rule.file_name_identifier and not name_ok:
        missing.insert(0, 'file name identifier')
    if rule.identifier and not document_ok:
        missing.insert(0, 'identifier')
    elif not id_configured:
        missing.insert(0, 'identifier (not configured in Brain)')
    id_label = ('identifier + file name identifier' if rule.identifier and rule.file_name_identifier
                else 'file name identifier' if rule.file_name_identifier else 'identifier')
    # An ID by itself is useful as a suggestion, but insufficient for AUTO.
    auto_eligible = id_matched and len(matched) >= 1
    suggestable = id_matched or len(matched) >= 2
    return RuleAssessment(rule, tuple(matched), tuple(missing), id_matched,
                          auto_eligible, suggestable, id_label)
 
 
def identification_diagnostics(rules: list[Rule], extension: str, raw_text: str,
                               aliases: dict[str, list[str]], filename: str = '',
                               path: Path | None = None) -> list[str]:
    """Local read-only reasoning, including early rejections invisible in previews.
 
    This is informational only and NEVER affects matching or moves. Preserve
    the 4-character minimum for identifiers; users can configure an explicit
    longer phrase such as 'Company Code 019' rather than weakening the matcher.
    """
    assessments = [a for rule in rules if (a := assess_rule(rule, extension, raw_text, aliases, filename))
                   and a.suggestable]
    assessments.sort(key=lambda a: a.priority, reverse=True)
    lines = ['Evidence for matching Brain rules (local inspection; no external upload):', '']
    if filename and any(r.file_name_identifier for r in rules):
        lines += [f'File name (compared only by rows that fill in File Name Identifier): {filename}', '']
    for rule in rules:
        if rule.file_name_identifier and len(compact(rule.file_name_identifier)) < FILE_NAME_ID_MIN:
            lines += [f'{rule.rule_row}: FILE NAME IDENTIFIER TOO SHORT (minimum {FILE_NAME_ID_MIN} characters); '
                      'that row cannot match until it uses a longer code from the file name.', '']
    for a in assessments[:35]:
        lines.extend([f'{a.rule.rule_row} | {a.rule.client} | {a.rule.document_type}',
                      f'  {a.evidence}',
                      f'  Eligible for automatic identification: {"yes" if a.auto_eligible else "no"}', ''])
    if len(assessments) > 35:
        lines.append(f'{len(assessments)-35} more candidate rules omitted')
    if not assessments:
        lines.append('No matching or suggestable Brain rules passed eligibility checks.')
    every_match = [a for rule in rules if (a := assess_rule(rule, extension, raw_text, aliases, filename))
                   and a.identifier_matched]
    roles = account_roles(raw_text, every_match)
    if len(roles) > 1:
        by_key = {compact(a.rule.identifier): a for a in every_match}
        lines.extend(['Several Brain account numbers appear in this document:'])
        for key, (own, transfer) in roles.items():
            a = by_key[key]
            lines.append(f'  {a.rule.rule_row} (account ending {key[-4:]}): {own} as the account itself, '
                         f'{transfer} inside transfer lines')
        eligible = [a for a in every_match if a.auto_eligible]
        if path is not None and str(extension).lower() == '.pdf':
            pages = labeled_header_pages(Path(path), every_match)
            if pages and any(pages[0].values()):
                for key, n in pages[0].items():
                    lines.append(f'  {by_key[key].rule.rule_row} (account ending {key[-4:]}): carried by the '
                                 f'"Account Number:" page label on {n} of {pages[1]} pages')
            winner, how = resolve_primary_pdf_account(Path(path), raw_text, every_match, eligible)
        else:
            winner = primary_account_by_context(raw_text, every_match, eligible)
            how = 'the other Brain account number(s) appear only in transfer lines'
        lines.append('  Result: ' + (f"{winner.rule.rule_row} is the statement's own account ({how})." if winner else
                                     "could not tell which is the statement's own account; "
                                     "a PDF stays in REVIEW unless its page headers name it."))
        lines.append('')
    exclusions = []
    for rule in rules:
        if not file_type_compatible(rule.file_type, extension):
            # Check relevance without letting a file-type-mismatched rule sort.
            simulated = assess_rule(replace(rule, file_type=''), extension, raw_text, aliases, filename)
            if simulated and (simulated.suggestable or len(simulated.matched) >= 2):
                exclusions.append(f'{rule.rule_row} | {rule.client} | {rule.document_type}: '
                                  f'EXCLUDED: Brain File Type {rule.file_type!r} does not accept {extension}. '
                                  +simulated.evidence)
            continue
        if 'reconcil' in normalize(rule.document_type) and not reconciliation_heading_present(raw_text):
            simulated = assess_rule(replace(rule, document_type='Other document'), extension, raw_text, aliases, filename)
            if simulated and simulated.suggestable:
                exclusions.append(f'{rule.rule_row} | {rule.client} | {rule.document_type}: '
                                  'EXCLUDED: reconciliation heading absent')
            continue
        if rule.identifier and len(compact(rule.identifier)) < 4:
            # Show only potentially relevant cases, not every short number in Brain.
            simulated = assess_rule(rule, extension, raw_text, aliases, filename)
            if simulated and simulated.matched:
                exclusions.append(f'{rule.rule_row} | {rule.client} | {rule.document_type}: '
                                  'IDENTIFIER TOO SHORT (minimum 4 characters). '
                                  'Enter a longer exact phrase from the document, '
                                  'such as Company Code 019; digits and letters must match.')
    if exclusions:
        lines.extend(['', 'Early exclusions / configuration clues:', *exclusions[:25]])
        if len(exclusions) > 25:
            lines.append(f'{len(exclusions)-25} additional exclusions omitted')
    return lines
 
 
def evaluate_rule(rule: Rule, extension: str, raw_text: str,
                  aliases: dict[str, list[str]], filename: str = '') -> tuple[bool, str]:
    """Backward-compatible helper: only identify automatic matches."""
    assessment = assess_rule(rule, extension, raw_text, aliases, filename)
    return ((True, assessment.evidence) if assessment and assessment.auto_eligible else (False, ''))
 
 
def approve_review_item(item: Item) -> None:
    """User must confirm manually in GUI; never infer this decision automatically."""
    if item.status != 'REVIEW':
        raise ValueError('Only REVIEW files can be manually approved')
    if not item.rule_row or not item.target_path or (not item.document_date and item.path_sequence != 'none'):
        raise ValueError('No complete, dated destination suggestion. Cannot approve until resolved.')
    if Path(item.target_path).exists():
        raise ValueError('Suggested destination already exists. Resolve filename conflict before approval.')
    item.original_review_reason = item.reason
    item.review_decision = 'APPROVED'
    item.reviewed_by = getpass.getuser()
    item.reviewed_at = datetime.now().astimezone().isoformat(timespec='seconds')
    item.status = 'APPROVED'
    item.reason = 'Manually approved suggested destination; ' + item.original_review_reason
 
 
def reject_review_item(item: Item) -> None:
    """Rejecting retains the original source, including when no destination exists."""
    if item.status != 'REVIEW':
        raise ValueError('Only REVIEW files can be manually rejected')
    item.original_review_reason = item.reason
    item.review_decision = 'REJECTED'
    item.reviewed_by = getpass.getuser()
    item.reviewed_at = datetime.now().astimezone().isoformat(timespec='seconds')
    item.status = 'REJECTED'
    item.reason = 'Manually rejected; ' + item.original_review_reason
 
 
def safe_filename(name: str) -> str:
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', name).strip(' .')
    if not name or name.casefold().split('.')[0] in {'con','prn','aux','nul','com1','lpt1'}:
        raise ValueError('Unsafe target filename')
    return name[:190].rstrip(' .')
 
 
def _number_payroll_collisions(group: list[Item], all_items: list[Item]) -> None:
    """Resolve distinct payroll artifacts only; hold identical duplicates.
 
    Name allocation is based on immutable source hashes, not file listing order.
    We also hash existing name variants to avoid refiling the same download.
    No preexisting destination is overwritten, including under parallel runs.
    """
    if not group:
        return
    base = Path(group[0].target_path)
    siblings = sorted([it for it in all_items if it not in group and it.target_path],
                      key=lambda it: it.source_filename.casefold())
    reserved = {os.path.normcase(it.target_path).casefold() for it in siblings}
    existing = {p for p in base.parent.glob(base.stem + '*' + base.suffix) if p.is_file()} if base.parent.is_dir() else set()
    candidate_existing = [p for p in existing if p == base or
                          re.fullmatch(re.escape(base.stem)+r' \(\d+\)'+re.escape(base.suffix),p.name,re.I)]
    prior_hashes = set()
    for other in candidate_existing:
        try:
            prior_hashes.add(file_hash(other))
        except OSError:
            pass
    groups: dict[str,list[Item]] = {}
    for it in group:
        groups.setdefault(it.sha256,[]).append(it)
    for digest, same_files in groups.items():
        if len(same_files)>1 or digest in prior_hashes:
            for it in same_files:
                it.status='REVIEW'
                it.reason='Identical payroll content detected in batch or destination; duplicate held'
                it.target_path=''
                it.target_filename=''
    distinct=[it for it in group if it.target_path]
    for it in sorted(distinct,key=lambda v:(v.sha256,v.source_filename.casefold())):
        for number in range(1,10001):
            named = base.with_name(f'{base.stem} ({number}){base.suffix}')
            key=os.path.normcase(str(named)).casefold()
            if named.exists() or key in reserved:
                continue
            reserved.add(key)
            it.target_path=str(named)
            it.target_filename=named.name
            if it.auto_identified:
                it.status='READY'
                it.reason='Distinct payroll report; numbered destination avoids collision'
            else:
                it.status='REVIEW'
                it.reason='Payroll filename numbered; manual identity confirmation still required'
            break
        else:
            it.status='REVIEW'
            it.reason='Too many payroll destination collisions; review required'
            it.target_path=''
            it.target_filename=''
 
 
def inside(path: Path, root: Path) -> bool:
    try:
        path.resolve().relative_to(root.resolve())
        return True
    except ValueError:
        return False
 
 
def destination(rule: Rule, original: Path, dest_root: Path, allow_absolute: bool,
                period: PeriodChoice | None = None, fiscal_start_month: int = 1,
                month_style: str = '##-MMM', post_month_folder: str = '',
                path_sequence: str = 'subfolder/year/month') -> tuple[Path, Path, str, str]:
    """Compute a path without creating folders. Refuse unknown sequences."""
    folder_text = os.path.expandvars(rule.pathway.strip())
    if re.match(r'^[a-zA-Z]:[\\/]', folder_text) or folder_text.startswith('\\\\'):
        if os.name != 'nt':
            raise ValueError('Windows pathways can only execute on Windows')
    folder = Path(folder_text)
    if folder.is_absolute():
        if not allow_absolute:
            raise ValueError('Absolute destination Pathway blocked by settings')
        base = folder.resolve()
    else:
        base = (dest_root / folder).resolve()
    if not inside(base, dest_root):
        raise ValueError(f'PathTbl Pathway is outside approved destination root. Pathway: {base}; approved root: {dest_root}. Update Settings > Approved client storage base, not the month folder.')
    if path_sequence == 'none':
        target=base / original.name
        if not inside(target,dest_root):
            raise ValueError('Direct destination outside approved storage base')
        return target,base,'',''
    if period is None:
        raise ReviewNeeded('Statement/reporting date not verified')
    year_name = year_folder(period, fiscal_start_month)
    if path_sequence == 'subfolder/year/month':
        month_name = select_month_folder(base, year_name, period.month, month_style)
        target_folder = base / year_name / month_name
    elif path_sequence == 'year/subfolder/month':
        sub = post_month_folder or rule.document_type
        _check_folder_component(sub, 'Document Type subfolder')
        month_name = select_month_folder(base / year_name, sub, period.month, month_style)
        target_folder = base / year_name / sub / month_name
    else:
        raise ReviewNeeded('Path Sequence is unrecognized; choose a supported sequence in PathTbl')
    if not inside(target_folder, dest_root):
        raise ValueError(f'Computed destination outside approved root: {target_folder} (root: {dest_root})')
    if not rule.rename_prefix.strip():
        raise ReviewNeeded('Rename field not configured in SorterTbl')
    prefix = safe_filename(rule.rename_prefix)
    # Only the explicitly approved Trust policy may have a month but no
    # document day. Its filename must plainly say INFERRED, not invent 10/31.
    if period._document_date is None and period.evidence.startswith(TRUST_INFERRED_PREFIX):
        date_suffix = f'-Period-{period.year:04d}-{period.month:02d}-INFERRED'
    else:
        date_suffix = '-' + period.naming_date
    prefix = prefix[:190 - len(date_suffix)].rstrip(' .-')
    if not prefix:
        raise ReviewNeeded('Rename prefix too long or not usable')
    new_name = safe_filename(prefix + date_suffix) + original.suffix.lower()
    return target_folder / new_name, base, year_name, month_name
 
 
def ensure_separate_destination(target: Path, base: Path, source: Path,
                                brain: Path, reports: Path) -> None:
    # The broad approved storage root may contain the Stomach and Brain, but
    # no PathTbl destination may contain or overlap any operating folder.
    brain_folder = brain.parent
    for label, restricted in (('Stomach', source), ('Reports', reports)):
        if inside(base, restricted) or inside(restricted, base):
            raise ValueError(f'PathTbl destination overlaps {label} folder; choose a client-specific Pathway')
        if inside(target, restricted):
            raise ValueError(f'Proposed destination is inside {label} folder')
    # Brain may be in the same OneDrive parent as all client folders, but do
    # not route into the Brain folder itself or use its parent as the pathway.
    if base.resolve() == brain_folder.resolve() or inside(brain_folder, base):
        raise ValueError('PathTbl destination points at or contains the Brain folder; choose a client-specific Pathway')
    if target.resolve() == brain.resolve():
        raise ValueError('PathTbl destination would overwrite the Brain workbook')
 
 
def _check_folder_component(value: str, label: str) -> None:
    if (not value or value in ('.', '..') or '/' in value or '\\' in value
            or value != value.strip(' .') or re.search(r'[<>:"|?*\x00-\x1f]', value)
            or value.casefold().split('.')[0] in {'con','prn','aux','nul','com1','lpt1'}):
        raise ValueError(f'{label} is not a safe single Windows folder name')
 
 
def file_hash(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open('rb') as f:
        for part in iter(lambda: f.read(1024 * 1024), b''):
            digest.update(part)
    return digest.hexdigest()
 
 
def resolve_path(base: Path, p: str) -> Path:
    """Relative paths in settings resolve from app folder, absolute work paths remain unchanged."""
    return (Path(os.path.expandvars(p)) if Path(os.path.expandvars(p)).is_absolute()
            else base / os.path.expandvars(p)).resolve()
 
 
# --------------------------------------------------------------------------
# v1.4: scan only recent files (back to a date, or since the last finalized sort)
# --------------------------------------------------------------------------
STATE_FILE = APP_ROOT / 'sorter_state.json'
DATE_FILTER_MODES = ('all', 'since_date', 'since_last_run')


def downloads_folder() -> Path:
    """The user's real Downloads folder.

    Asks Windows for the Downloads known-folder so OneDrive/IT folder
    redirection is respected; falls back to ~/Downloads anywhere else.
    """
    if os.name == 'nt':
        try:
            import ctypes
            from ctypes import wintypes

            class GUID(ctypes.Structure):
                _fields_ = [('Data1', wintypes.DWORD), ('Data2', wintypes.WORD),
                            ('Data3', wintypes.WORD), ('Data4', ctypes.c_ubyte * 8)]
            # FOLDERID_Downloads = {374DE290-123F-4565-9164-39C4925E467B}
            guid = GUID(0x374DE290, 0x123F, 0x4565,
                        (ctypes.c_ubyte * 8)(0x91, 0x64, 0x39, 0xC4, 0x92, 0x5E, 0x46, 0x7B))
            fn = ctypes.windll.shell32.SHGetKnownFolderPath
            fn.argtypes = [ctypes.POINTER(GUID), wintypes.DWORD, wintypes.HANDLE,
                           ctypes.POINTER(ctypes.c_wchar_p)]
            out = ctypes.c_wchar_p()
            if fn(ctypes.byref(guid), 0, None, ctypes.byref(out)) == 0 and out.value:
                found = Path(out.value)
                ctypes.windll.ole32.CoTaskMemFree(out)
                if found.is_dir():
                    return found
        except Exception:
            pass
    return Path.home() / 'Downloads'


def file_stamp(st: os.stat_result) -> float:
    """When a file 'arrived': the newer of its created and modified times.

    Created time only exists on Windows/macOS (st_ctime on Linux is a metadata
    change time), so elsewhere only the modified time is used. Taking the newer
    of the two catches both a fresh download and an old file that was re-saved,
    for example after running Recognize Text in Acrobat.
    """
    created = getattr(st, 'st_birthtime', None)
    if created is None and os.name == 'nt':
        created = st.st_ctime
    return max(st.st_mtime, created or 0.0)


def parse_since_date(text: str) -> datetime:
    value = (text or '').strip()
    for fmt in ('%Y-%m-%d', '%m/%d/%Y', '%m/%d/%y', '%m-%d-%Y'):
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            continue
    raise ValueError('Date filter: enter the "newer than" date as YYYY-MM-DD or MM/DD/YYYY.')


def _state_key(source: Path) -> str:
    return os.path.normcase(str(Path(source).resolve())).casefold()


def _load_state() -> dict:
    try:
        data = json.loads(STATE_FILE.read_text(encoding='utf-8'))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def last_run_for(source: Path) -> Optional[datetime]:
    """When the last *finalized* sort of this folder began (None if never)."""
    runs = _load_state().get('last_run', {})
    raw = runs.get(_state_key(source)) if isinstance(runs, dict) else None
    try:
        return datetime.fromisoformat(raw).astimezone() if raw else None
    except (TypeError, ValueError):
        return None


def record_run(source: Path, when_iso: str) -> None:
    state = _load_state()
    runs = state.get('last_run')
    if not isinstance(runs, dict):
        runs = state['last_run'] = {}
    runs[_state_key(source)] = when_iso
    temp = STATE_FILE.with_suffix('.json.tmp')
    temp.write_text(json.dumps(state, indent=2), encoding='utf-8')
    temp.replace(STATE_FILE)  # atomic: never leaves a half-written state file


def compute_cutoff(settings: dict, source: Path,
                   now: Optional[datetime] = None) -> tuple[Optional[float], str]:
    """Return (cutoff as epoch seconds or None, plain-English note)."""
    mode = str(settings.get('date_filter_mode') or 'all').strip().lower()
    now = now or datetime.now().astimezone()
    if mode == 'all':
        return None, ''
    if mode == 'since_date':
        start = parse_since_date(settings.get('date_filter_since', ''))
        return start.timestamp(), f'Only files saved or created on/after {start:%Y-%m-%d}.'
    if mode == 'since_last_run':
        last = last_run_for(source)
        if last is not None:
            return last.timestamp(), f'Only files new since the last finalized sort ({last:%Y-%m-%d %H:%M}).'
        try:
            days = int(settings.get('first_run_lookback_days', 30))
        except (TypeError, ValueError):
            days = 30
        days = min(max(days, 1), 3650)
        start = now - timedelta(days=days)
        return start.timestamp(), (f'No earlier sort recorded for this folder, so looking back {days} days '
                                   f'(since {start:%Y-%m-%d}).')
    raise ValueError(f'Unknown date_filter_mode {mode!r}; use one of {", ".join(DATE_FILTER_MODES)}')


def source_folder_for(settings: dict) -> Path:
    """The folder preview() will scan: Settings override, else the Brain's Source_Folder cell."""
    override = settings.get('source_override', '').strip()
    named = ''
    if not override:
        brain = resolve_path(APP_ROOT, settings['brain_path'])
        wb = load_workbook(brain, read_only=False, data_only=True, keep_links=False)
        try:
            named = read_named_source(wb)
        finally:
            wb.close()
    chosen = override or named or settings.get('source_folder', '').strip()
    if not chosen:
        raise ValueError('No source folder is configured')
    return resolve_path(APP_ROOT, chosen)


def preview(settings: dict, trust_mode: bool = False, today: date | None = None) -> Plan:
    brain = resolve_path(APP_ROOT, settings['brain_path'])
    rules, named_source = read_rules(brain, settings.get('rules_sheet', ''))
    fiscal_by_client = {}
    routes = read_routes(brain)
    route_map = {r.key: r for r in routes}
    route_brain = None
    route_hash = ''
    chosen_source = settings.get('source_override', '').strip() or named_source or settings.get('source_folder', '').strip()
    if not chosen_source:
        raise ValueError('No Stomach path: set Excel named cell "Source Folder" (or source_file) or choose source override.')
    source = resolve_path(APP_ROOT, chosen_source)
    dest_root = resolve_path(APP_ROOT, settings['destination_root'])
    reports = resolve_path(APP_ROOT, settings['reports_folder'])
    if not source.is_dir():
        raise ValueError(f'Stomach folder does not exist: {source}')
    if not dest_root.is_dir():
        raise ValueError(f'Approved destination root does not exist: {dest_root}')
    # The approved storage base can be a broad OneDrive/SharePoint sync root.
    # Brain and Stomach may live under it, but must never be actual destinations.
    if inside(brain, source) or inside(reports, source) or inside(source, reports):
        raise ValueError('Brain, Stomach and reports must occupy separate folders.')
    if inside(source, reports) or source == reports:
        raise ValueError('Stomach and Reports folders must be separate.')
    aliases = {normalize(k): v for k, v in settings.get('document_type_aliases', {}).items()}
    # The scan start time (not the finish time) becomes the next "last run", so a
    # file that lands while you are reviewing is never skipped next time.
    scan_started = datetime.now().astimezone()
    cutoff, filter_note = compute_cutoff(settings, source, scan_started)
    ignore_unsupported = bool(settings.get('ignore_unsupported_types', False))
    skipped_by_date = skipped_unsupported = 0
    items: list[Item] = []
    for path in sorted(source.iterdir(), key=lambda p: p.name.casefold()):
        if not path.is_file() or path.name.startswith('~$'):
            continue
        if ignore_unsupported and path.suffix.lower() not in SUPPORTED_TYPES:
            skipped_unsupported += 1
            continue
        if cutoff is not None:
            try:
                if file_stamp(path.stat()) < cutoff:
                    skipped_by_date += 1
                    continue
            except OSError:
                pass  # cannot read its timestamp: keep it so the normal path reports the problem
        item = Item(source_filename=path.name, source_path=str(path), status='REVIEW')
        try:
            st = path.stat()
            item.size, item.mtime_ns = st.st_size, st.st_mtime_ns
            if path.suffix.lower() not in SUPPORTED_TYPES:
                item.reason = 'Unsupported file type (PDF/XLS/XLSX/XLSM/CSV/TXT only)'
            else:
                raw = extract_document(path, enable_ocr=bool(settings.get('enable_ocr', False)))
                if len(normalize(raw)) < 10:
                    item.reason = ('Document has too little readable text. PDF may need local OCR or a readable export '
                                   '(in Acrobat: Recognize Text, then save).')
                else:
                    assessments = [a for r in rules if (a := assess_rule(r, path.suffix.lower(), raw, aliases, path.name))]
                    auto = [a for a in assessments if a.auto_eligible]
                    # A document containing *multiple different known IDs* is
                    # dangerous even when only one rule otherwise qualifies.
                    found_identifiers = {rule_identity(a.rule) for a in assessments
                                         if a.identifier_matched}
                    chosen = None
                    is_auto = False
                    disambiguation_note = ''
                    # If compact identifiers collide, exact formatting or a
                    # distinctive configured phrase can break the tie.
                    if len(auto)>1:
                        exact=[a for a in auto if literal_identifier_match(raw,a.rule.identifier)]
                        extras=[a for a in auto if 'additional_identifiers' in a.matched]
                        if len(exact)==1:
                            auto=exact
                        elif len(extras)==1:
                            auto=extras
                    if len(found_identifiers)>1:
                        ext_l=path.suffix.lower()
                        # A row that matched through its File Name Identifier cannot be separated from a
                        # competing row by page headers or transfer lines, so never auto-pick between them.
                        uses_file_name=any(a.rule.file_name_identifier for a in assessments if a.identifier_matched)
                        selected=(None if uses_file_name else
                                  csv_primary_account_match(path,auto) if ext_l=='.csv' else None)
                        if ext_l=='.pdf' and not uses_file_name:
                            # Page header, then the 'Account Number:' page label, then transfer lines.
                            selected,how=resolve_primary_pdf_account(
                                path,raw,[a for a in assessments if a.identifier_matched],auto)
                            if selected and how!=PAGE_HEADER_BASIS:
                                disambiguation_note='Primary account chosen by context: '+how
                        if selected:
                            auto=[selected]
                        elif uses_file_name:
                            auto=[]
                            item.reason='Multiple Brain identifiers found; verify primary account/client'
                        else:
                            keys={(route_norm(a.rule.client),route_norm(a.rule.document_type)) for a in auto}
                            matched_clients={route_norm(a.rule.client) for a in assessments if a.identifier_matched}
                            same_client_direct=(len(keys)==1 and len(auto)>0 and
                                matched_clients=={next(iter(keys))[0]} and
                                all(route_map.get(k) and route_map[k].path_sequence=='none' for k in keys))
                            dominant=choose_strongest_auto(auto)
                            # For normal routes, the more distinctive match
                            # must specifically include the name-on-document.
                            same_client_named=(dominant is not None and
                                len({route_norm(a.rule.client) for a in assessments if a.identifier_matched})==1 and
                                'name_on_document' in dominant.matched)
                            if same_client_direct:
                                dominant = dominant or max(auto,key=lambda a:(len(a.matched),a.rule.rule_row))
                                auto=[dominant]
                            elif same_client_named:
                                auto=[dominant]
                            else:
                                auto=[]
                                item.reason='Multiple Brain identifiers found; verify primary account/client'
                    if len(auto)>1:
                        dominant=choose_strongest_auto(auto)
                        if dominant:
                            auto=[dominant]
                        else:
                            item.reason='Ambiguous: multiple qualifying Brain rules: '+', '.join(a.rule.rule_row for a in auto)
                    # The disambiguation above may reduce several qualifying
                    # rules to ONE. Selection must happen *after* that step:
                    # an elif here previously skipped the winning rule entirely.
                    if len(auto)==1:
                        chosen,is_auto=auto[0],True
                    elif not item.reason:
                        possible=[a for a in assessments if a.suggestable]
                        if possible:
                            best=max(a.priority for a in possible)
                            winners=[a for a in possible if a.priority==best]
                            if len(winners)==1:
                                chosen=winners[0]
                            else:
                                item.reason='Ambiguous review suggestions: '+', '.join(a.rule.rule_row for a in winners)
                        else:
                            item.reason='No unique Brain rule with sufficient evidence'
                    if chosen:
                        rule = chosen.rule
                        item.client, item.document_type, item.rule_row = rule.client, rule.document_type, rule.rule_row
                        item.match_evidence = chosen.evidence + (('; ' + disambiguation_note) if disambiguation_note else '')
                        item.auto_identified = is_auto
                        why_review = (('Identifier missing or not found in document or file name; accountant verification required'
                                       if rule.file_name_identifier else
                                       'Identifier missing or not found in document; accountant verification required')
                                      if not chosen.identifier_matched else
                                      'Identifier found, but no independent second matching field')
                        try:
                            route = route_map.get((route_norm(rule.client), route_norm(rule.document_type)))
                            if route is None:
                                raise ReviewNeeded('No PathTbl entry for client/document type; correct PathTbl')
                            if route.path_sequence=='none':
                                period=None
                                item.document_period=''
                                item.document_date=''
                                item.period_evidence='Direct intake; date not required'
                            else:
                                from sorter_periods import extract_document_period
                                try:
                                    period=extract_document_period(raw,rule.document_type,rule.date_label)
                                except ReviewNeeded as date_issue:
                                    msg=str(date_issue).lower()
                                    missing_only = ('not found' in msg or 'no unambiguous' in msg or
                                                    'needs one unambiguous' in msg)
                                    if not (is_auto and missing_only and approved_trust_inference(rule,settings,trust_mode)):
                                        raise
                                    period=safe_previous_month_inference(raw, today or date.today())
                                item.document_period,item.period_evidence=period.iso,period.evidence
                                item.document_date=period.actual_date_iso
                            month_num = fiscal_start(route.fiscal_start_month)
                            dest_rule = replace(rule, pathway=route.pathway)
                            item.identification_prefix = rule.rename_prefix
                            target, base, year_name, month_name = destination(
                                dest_rule, path, dest_root, True,
                                period, month_num, settings.get('default_month_style', '##-MMM'),
                                route.document_type if route.path_sequence == 'year/subfolder/month' else '',
                                route.path_sequence)
                            ensure_separate_destination(target, base, source, brain, reports)
                            item.year_folder, item.month_folder = year_name, month_name
                            item.folder_base, item.fiscal_month_number = str(base), month_num
                            item.post_month_folder = (route.document_type if route.path_sequence == 'year/subfolder/month' else '')
                            item.path_sequence = route.path_sequence
                            item.routing_source = route.route_row
                            item.default_month_style = settings.get('default_month_style', '##-MMM')
                            item.target_path, item.target_filename = str(target), target.name
                            if target.exists():
                                item.reason = 'Destination filename already exists; no overwrite'
                            elif is_auto:
                                item.status = 'READY'
                                item.reason = ('Verified direct intake ready for approval' if route.path_sequence=='none' else 'Identifier and independent attribute matched; dated target awaiting approval')
                            else:
                                item.reason = 'SUGGESTION ONLY: ' + why_review + '. ' + chosen.evidence
                        except ReviewNeeded as issue:
                            item.reason = ('' if is_auto else why_review + '; ') + str(issue)
            item.sha256 = file_hash(path)
        except ReviewNeeded as e:
            item.status, item.reason = 'REVIEW', str(e)
        except Exception as e:
            item.status, item.reason = 'ERROR', f'{type(e).__name__}: {e}'
        items.append(item)
    # All proposed destinations participate in collision checks, including
    # suggestions. Never allow an auto-sort to collide with a review candidate.
    by_target: dict[str, list[Item]] = {}
    for it in items:
        if it.target_path:
            key = os.path.normcase(it.target_path).casefold()
            by_target.setdefault(key, []).append(it)
    for collision in by_target.values():
        if len(collision) > 1:
            if (settings.get('payroll_numbered_suffixes_enabled', True) and
                    all('payroll' in normalize(it.document_type) for it in collision) and
                    all(it.target_path and it.sha256 for it in collision)):
                _number_payroll_collisions(collision, items)
                continue
            for it in collision:
                it.status, it.reason = 'REVIEW', 'Two incoming files would have same proposed target; resolve conflict before approval'
                it.target_path = ''  # no actionable suggestion with a collision
                it.target_filename = ''
    # Payroll files can also collide with a file already at the destination,
    # even if only one incoming item targets it.
    if settings.get('payroll_numbered_suffixes_enabled', True):
        for it in items:
            if (it.target_path and 'payroll' in normalize(it.document_type) and
                    it.reason == 'Destination filename already exists; no overwrite'):
                _number_payroll_collisions([it], items)
    return Plan(str(brain), file_hash(brain), str(source), str(dest_root), str(reports),
                len(rules), items, routes, '', '', fiscal_by_client, True,
                settings.get('default_month_style', '##-MMM'), rules,
                scan_started=scan_started.isoformat(timespec='seconds'), filter_note=filter_note,
                skipped_by_date=skipped_by_date, skipped_unsupported=skipped_unsupported)
 
 
 
def propose_correction(plan: Plan, item: Item, client: str, document_type: str,
                       year: int, month: int, notes: str, day: int | None = None) -> Item:
    """Prepare, without committing, a verified-human correction to be reviewed in GUI.
 
    The human selects named categories; the bot computes the actual pathname.
    Unmatched identity is permitted only as an explicit manual override.
    """
    if item.status not in ('REVIEW', 'READY'):
        raise ValueError('Only REVIEW or READY documents can have their routing corrected')
    if not notes.strip() or len(notes.strip()) < 5:
        raise ValueError('Enter a short reason for the correction (at least 5 characters)')
    route = choose_route(plan.routes,client,document_type)
    direct=route.path_sequence=='none'
    exact=None
    if not direct:
        if not (1900<=int(year)<=2100 and 1<=int(month)<=12):
            raise ValueError('Select a valid reporting year/month')
        if day is None and item.document_date and item.document_date[:7]==f'{int(year):04d}-{int(month):02d}':
            day=int(item.document_date[-2:])
        if day is None:
            raise ValueError('Enter exact verified date day (not assumed month end)')
        from datetime import date
        exact=date(int(year),int(month),int(day))
    fiscal = (fiscal_start(route.fiscal_start_month) if route.fiscal_start_month else
              plan.fiscal_by_client.get(compact(route.client), 1))
    source = Path(item.source_path)
    same_type = (route_norm(item.client) == route_norm(route.client) and
                 route_norm(item.document_type) == route_norm(route.document_type))
    matching_prefixes = {r.rename_prefix for r in plan.identification_rules
                         if route_norm(r.client) == route_norm(client)
                         and route_norm(r.document_type) == route_norm(document_type)}
    prefix = (item.identification_prefix if same_type and item.identification_prefix else
              next(iter(matching_prefixes)) if len(matching_prefixes) == 1 else '')
    if not prefix and not direct:
        raise ValueError('Missing or ambiguous Rename value for this client/type')
    rule = Rule(route.client, route.document_type, source.suffix.lstrip('.'), '', '', '',
                prefix, route.pathway, route.route_row)
    target, base, yy, mm = destination(rule, source, Path(plan.destination_root),
                                       plan.allow_absolute_paths, None if direct else PeriodChoice(int(year), int(month), 'MANUAL DATE', exact.day),
                                       fiscal, plan.month_style,
                                       route.document_type if route.path_sequence == 'year/subfolder/month' else '',
                                       route.path_sequence)
    ensure_separate_destination(target, base, Path(plan.source), Path(plan.brain_path), Path(plan.reports_folder))
    if target.exists():
        raise ValueError('Corrected destination file already exists; cannot overwrite it')
    # Disallow two proposed targets in the same batch even if other file is REVIEW.
    for other in plan.items:
        if other is not item and other.target_path and os.path.normcase(other.target_path).casefold() == os.path.normcase(str(target)).casefold():
            raise ValueError(f'Another incoming file already proposes this destination: {other.source_filename}')
    adjusted = replace(item)
    adjusted.original_client = item.original_client or item.client
    adjusted.original_document_type = item.original_document_type or item.document_type
    adjusted.original_period = item.original_period or item.document_period
    adjusted.original_target_path = item.original_target_path or item.target_path
    adjusted.original_review_reason = item.original_review_reason or item.reason
    adjusted.client, adjusted.document_type = route.client, route.document_type
    adjusted.document_period = '' if direct else f'{int(year):04d}-{int(month):02d}'
    adjusted.document_date = '' if direct else exact.isoformat()
    adjusted.period_evidence = 'MANUAL DIRECT INTAKE (no date required)' if direct else 'MANUAL PERIOD OVERRIDE: independently verified by accountant'
    adjusted.target_path, adjusted.target_filename = str(target), target.name
    adjusted.folder_base, adjusted.fiscal_month_number = str(base), fiscal
    adjusted.year_folder, adjusted.month_folder = yy, mm
    adjusted.post_month_folder = route.document_type if route.path_sequence == 'year/subfolder/month' else ''
    adjusted.path_sequence, adjusted.routing_source = route.path_sequence, route.route_row
    adjusted.default_month_style = plan.month_style
    adjusted.review_notes = notes.strip()
    adjusted.manual_correction = f'{route.client} | {route.document_type} | {adjusted.document_date or "direct intake"}'
    adjusted.rule_row = route.route_row  # explicit route, not asserted identity recognition
    adjusted.status = 'APPROVED'
    adjusted.review_decision = 'APPROVED_CORRECTED'
    adjusted.reviewed_by = getpass.getuser()
    adjusted.reviewed_at = datetime.now().astimezone().isoformat(timespec='seconds')
    adjusted.reason = f'MANUAL ROUTE CORRECTION ({adjusted.review_notes}); original: {adjusted.original_review_reason}'
    return adjusted
 
 
def protect_csv(value) -> str:
    """Prevent formula interpretation when audit CSVs are opened in Excel."""
    v = str(value if value is not None else '')
    if v and (v[0] in '=+@' or (v[0] == '-' and not v.startswith('->')) or v[0] in '\t\r\n'):
        return "'" + v
    return v
 
 
def write_report(folder: Path, rows: list[dict], run_id: str, label: str) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    file = folder / f'{run_id}_{label}.csv'
    with file.open('w', encoding='utf-8-sig', newline='') as fp:
        writer = csv.DictWriter(fp, fieldnames=CSV_COLUMNS, extrasaction='ignore')
        writer.writeheader()
        for row in rows:
            writer.writerow({k: protect_csv(row.get(k, '')) for k in CSV_COLUMNS})
    return file
 
 
def save_preview(plan: Plan) -> Path:
    run_id = datetime.now().strftime('%Y%m%d_%H%M%S_%f')
    rows = [{**asdict(item), 'timestamp': datetime.now().isoformat(timespec='seconds'), 'run_id': run_id}
            for item in plan.items]
    return write_report(Path(plan.reports_folder), rows, run_id, 'PREVIEW')
 
 
def execute(plan: Plan) -> tuple[Path, Path, dict]:
    """Move READY and manually APPROVED items; log REJECTED decisions without moving."""
    if file_hash(Path(plan.brain_path)) != plan.brain_hash:
        raise ValueError('Brain changed since preview. Preview again before sorting.')
    if plan.route_brain_path and file_hash(Path(plan.route_brain_path)) != plan.route_brain_hash:
        raise ValueError('Routing Brain changed since preview. Preview again before sorting.')
    if not Path(plan.source).is_dir():
        raise ValueError('Stomach folder disappeared since preview.')
    if not Path(plan.destination_root).exists():
        raise ValueError('Destination root not present. No files moved.')
    report_folder = Path(plan.reports_folder)
    report_folder.mkdir(parents=True, exist_ok=True)
    run_id = datetime.now().strftime('%Y%m%d_%H%M%S_%f')
    report_path = report_folder / f'{run_id}_SORT_REPORT.csv'
    history_path = report_folder / 'SORT_HISTORY.csv'
    moving_targets = [os.path.normcase(it.target_path).casefold() for it in plan.items
                      if it.status in ('READY', 'APPROVED')]
    if len(moving_targets) != len(set(moving_targets)):
        raise ValueError('Two selected documents share the same destination; correct before finalizing.')
    counts = {'SORTED': 0, 'REVIEW': 0, 'REJECTED': 0, 'ERROR': 0}
    completed_rows: list[dict] = []
    # v0.1 history used a different column layout. Archive it intact rather
    # than silently appending v0.2 rows beneath incompatible old headings.
    if history_path.exists() and history_path.stat().st_size:
        with history_path.open(newline='', encoding='utf-8-sig') as old_history:
            old_columns = next(csv.reader(old_history), [])
        if old_columns != CSV_COLUMNS:
            legacy = report_folder / f'SORT_HISTORY_legacy_{run_id}.csv'
            history_path.rename(legacy)
    with report_path.open('w', newline='', encoding='utf-8-sig') as rpt, \
         history_path.open('a', newline='', encoding='utf-8-sig') as hist:
        report_writer = csv.DictWriter(rpt, fieldnames=CSV_COLUMNS, extrasaction='ignore')
        hist_writer = csv.DictWriter(hist, fieldnames=CSV_COLUMNS, extrasaction='ignore')
        report_writer.writeheader()
        if history_path.stat().st_size == 0:
            hist_writer.writeheader()
        for item in plan.items:
            actual = Item(**asdict(item))
            if item.status in ('READY', 'APPROVED'):
                src, dst = Path(item.source_path), Path(item.target_path)
                try:
                    if not inside(src, Path(plan.source)) or not inside(dst, Path(plan.destination_root)):
                        raise ValueError('Source/destination outside authorized folders')
                    ensure_separate_destination(dst, Path(item.folder_base), Path(plan.source),
                                                Path(plan.brain_path), report_folder)
                    if not src.is_file():
                        raise ValueError('Original source file disappeared')
                    st = src.stat()
                    if (st.st_size, st.st_mtime_ns) != (item.size, item.mtime_ns) or file_hash(src) != item.sha256:
                        raise ValueError('Source changed since preview; no move')
                    if item.document_period and item.folder_base:
                        yy, mm = map(int, item.document_period.split('-'))
                        current_year = year_folder(PeriodChoice(yy, mm, ''), item.fiscal_month_number)
                        if item.path_sequence == 'subfolder/year/month':
                            current_month = select_month_folder(Path(item.folder_base), current_year, mm,
                                                                item.default_month_style)
                            expected_parent = Path(item.folder_base) / current_year / current_month
                        elif item.path_sequence == 'year/subfolder/month':
                            _check_folder_component(item.post_month_folder, 'Document Type subfolder')
                            current_month = select_month_folder(
                                Path(item.folder_base) / current_year, item.post_month_folder,
                                mm, item.default_month_style)
                            expected_parent = (Path(item.folder_base) / current_year /
                                               item.post_month_folder / current_month)
                        else:
                            raise ValueError('Unsupported path sequence; preview again')
                        if (current_year, current_month) != (item.year_folder, item.month_folder):
                            raise ValueError('Month/year naming changed; preview again')
                        if dst.parent.resolve() != expected_parent.resolve():
                            raise ValueError('Target folder no longer matches approved route; preview again')
                    if item.path_sequence=='none' and (dst.parent.resolve()!=Path(item.folder_base).resolve() or dst.name!=src.name):
                        raise ValueError('Direct intake target changed; preview again')
                    if dst.exists():
                        raise ValueError('Destination exists; refusing to overwrite')
                    dst.parent.mkdir(parents=True, exist_ok=True)
                    # Use exclusive creation (xb): a second process cannot overwrite the target.
                    # Copy, verify, then remove the original. This works across separate drives.
                    created_target = False
                    verified_copy = False
                    try:
                        with src.open('rb') as from_file, dst.open('xb') as to_file:
                            created_target = True
                            shutil.copyfileobj(from_file, to_file, length=1024 * 1024)
                            to_file.flush()
                            os.fsync(to_file.fileno())
                        if file_hash(dst) != item.sha256 or file_hash(src) != item.sha256:
                            raise IOError('Source or copied destination checksum mismatch')
                        verified_copy = True
                        src.unlink()
                    except Exception:
                        # If copying failed, leave the original untouched and remove partial copy.
                        # If deletion failed AFTER verification, leave both files for manual review.
                        if created_target and not verified_copy and dst.exists():
                            dst.unlink()
                        raise
                    actual.status, actual.reason = ('SORTED',
                        ('MANUAL APPROVAL: ' + (item.manual_correction + '; ' if item.manual_correction else '') + item.original_review_reason + '; ' if item.review_decision == 'APPROVED' else '')
                        + 'Copied, SHA-256 verified, then original removed')
                except Exception as exc:
                    actual.status, actual.reason = 'ERROR', f'{type(exc).__name__}: {exc}'
            if actual.status not in counts:
                counts[actual.status] = 0
            counts[actual.status] += 1
            row = {**asdict(actual), 'timestamp': datetime.now().isoformat(timespec='seconds'), 'run_id': run_id}
            completed_rows.append(row)
            safe = {key: protect_csv(row.get(key, '')) for key in CSV_COLUMNS}
            report_writer.writerow(safe)
            hist_writer.writerow(safe)
            rpt.flush()
            hist.flush()
    # Human-friendly separate reports for both outcomes, plus a privacy-conscious attribute log.
    write_report(report_folder, [r for r in completed_rows if r['status'] == 'SORTED'], run_id, 'SORTED')
    write_report(report_folder, [r for r in completed_rows if r['status'] != 'SORTED'], run_id, 'UNSORTED')
    attributes_file = report_folder / f'{run_id}_DOCUMENT_ATTRIBUTES.csv'
    attr_columns = ['timestamp', 'run_id', 'source_filename', 'extension', 'bytes', 'status',
                    'document_period', 'document_date', 'period_evidence', 'year_folder', 'month_folder', 'rule_row', 'client', 'document_type', 'matched_attributes', 'sha256', 'reason']
    with attributes_file.open('w', newline='', encoding='utf-8-sig') as fp:
        writer = csv.DictWriter(fp, fieldnames=attr_columns)
        writer.writeheader()
        for r in completed_rows:
            row = {'timestamp': r['timestamp'], 'run_id': run_id, 'source_filename': r['source_filename'],
                   'extension': Path(r['source_filename']).suffix.lower(), 'bytes': r['size'],
                   'status': r['status'], 'document_period': r['document_period'],
                   'document_date': r['document_date'], 'period_evidence': r['period_evidence'], 'year_folder': r['year_folder'],
                   'month_folder': r['month_folder'], 'rule_row': r['rule_row'], 'client': r['client'],
                   'document_type': r['document_type'], 'matched_attributes': r['match_evidence'],
                   'sha256': r['sha256'], 'reason': r['reason']}
            writer.writerow({k: protect_csv(v) for k,v in row.items()})
    # Remember when this scan began so "since last run" picks up from here. If the
    # state file cannot be written, the next run just looks further back (the safe
    # direction), so this never blocks or undoes a completed sort.
    if plan.scan_started:
        try:
            record_run(Path(plan.source), plan.scan_started)
        except OSError:
            pass
    return report_path, history_path, counts
 
 
def load_settings(settings_file: Path = APP_ROOT / 'settings.json') -> dict:
    with settings_file.open(encoding='utf-8') as f:
        return json.load(f)
 
