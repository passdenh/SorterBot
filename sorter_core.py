"""Sorter Bot v0.8 — conservative, offline-first sorting engine.

All client documents remain on the computer running this code. No network calls.
"""
from __future__ import annotations

import csv
import getpass
import hashlib
import json
import os
import re
import shutil
import sys
import unicodedata
from dataclasses import asdict, dataclass, field, replace
from datetime import datetime
from pathlib import Path
from typing import Optional

from sorter_periods import ReviewNeeded, PeriodChoice, extract_period, fiscal_start, year_folder, select_month_folder
from sorter_routes import Route, read_routes, choose_route, norm as route_norm
from sorter_tables import rows_from_workbook, locate

from openpyxl import load_workbook
from pypdf import PdfReader

APP_ROOT = (Path(sys.executable).resolve().parent if getattr(sys, 'frozen', False)
            else Path(__file__).resolve().parent)
SUPPORTED_TYPES = {'.pdf', '.xlsx', '.xlsm', '.csv', '.txt'}
HEADERS = {
    'client': ('client',), 'document_type': ('document type',),
    'provider': ('institution/provider',), 'name_on_document': ('name on document',),
    'identifier': ('account/employer identifier',), 'rename_prefix': ('rename',),
}
REQUIRED_HEADERS = set(HEADERS)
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
    aliases = {'excel': 'xlsx', 'spreadsheet': 'xlsx', 'acrobat': 'pdf', 'adobe pdf': 'pdf',
               'pdf document': 'pdf', 'text': 'txt'}
    return aliases.get(value, value)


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
        'identifier': 'Account/Employer Identifier', 'rename_prefix': 'Rename'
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
            if not row['Rename']:
                raise ValueError(f'SorterTbl row {row["_excel_row"]}: Rename required')
            rules.append(Rule(
                client=row['Client'], document_type=row['Document Type'], file_type='',
                provider=row['Institution/provider'], name_on_document=row['Name on document'],
                identifier=row['Account/Employer Identifier'], rename_prefix=row['Rename'],
                pathway='', rule_row=f'Sorter Brain!{row["_excel_row"]}'))
        if not rules:
            raise ValueError('SorterTbl has no usable identification rules')
        return rules, source
    finally:
        wb.close()


def client_fiscal_starts(rules: list[Rule]) -> dict[str, int]:
    """Fiscal settings are exclusively managed by PathTbl in v0.8."""
    return {}


def extract_document(path: Path, max_pdf_pages: int = 12, max_sheet_cells: int = 6000) -> str:
    """Read local text. Scanned image PDFs deliberately return empty/unmatched."""
    ext = path.suffix.lower()
    # Evidence must come from document contents, never just a suggestive filename.
    texts: list[str] = []
    if ext == '.pdf':
        reader = PdfReader(str(path))
        if reader.is_encrypted:
            raise ValueError('Encrypted PDF; manual review required')
        for page in reader.pages[:max_pdf_pages]:
            texts.append(page.extract_text() or '')
    elif ext in ('.xlsx', '.xlsm'):
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            remaining = max_sheet_cells
            for ws in wb.worksheets:
                texts.append(ws.title)
                for row in ws.iter_rows(values_only=True):
                    for v in row:
                        if v is not None:
                            texts.append(str(v))
                        remaining -= 1
                        if remaining <= 0:
                            break
                    if remaining <= 0:
                        break
                if remaining <= 0:
                    break
        finally:
            wb.close()
    elif ext in ('.txt', '.csv'):
        with path.open('r', encoding='utf-8-sig', errors='replace') as f:
            texts.append(f.read(200_000))
    else:
        raise ValueError(f'Unsupported format {ext} (PDF, XLSX, XLSM, CSV, TXT only)')
    return '\n'.join(texts)


def contains_phrase(haystack_norm: str, needle: str) -> bool:
    v = normalize(needle)
    return bool(v) and f' {v} ' in f' {haystack_norm} '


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

    @property
    def evidence(self) -> str:
        return 'Matched: ' + (', '.join((('identifier',) if self.identifier_matched else ()) + self.matched) or 'none') + '; missing: ' + (', '.join(self.missing) or 'none')

    @property
    def priority(self) -> tuple[int, int]:
        return (int(self.identifier_matched), len(self.matched))


def assess_rule(rule: Rule, extension: str, raw_text: str,
                aliases: dict[str, list[str]]) -> RuleAssessment | None:
    """Account/employee ID + one INDEPENDENT attribute allows automatic sorting.

    File type merely narrows the search; it cannot serve as the second field.
    A blank or missing ID ALWAYS prevents automatic movement, even if every
    other attribute matches. Other configured attributes are corroborating,
    not individually mandatory. We do not fuzzy-match account identifiers.
    """
    ft = parse_file_type(rule.file_type)
    if ft and (ft != extension.lstrip('.') and not (ft == 'xlsx' and extension == '.xlsm')):
        return None
    normalized = normalize(raw_text)
    matched, missing = [], []
    # Do not count the same literal phrase twice under different Brain columns.
    seen = {compact(rule.identifier)} if rule.identifier else set()
    for field, value in (('document_type', rule.document_type),
                         ('name_on_document', rule.name_on_document),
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
    id_matched = bool(rule.identifier) and contains_identifier(raw_text, rule.identifier)
    if rule.identifier and not id_matched:
        missing.insert(0, 'identifier')
    elif not rule.identifier:
        missing.insert(0, 'identifier (not configured in Brain)')
    # An ID by itself is useful as a suggestion, but insufficient for AUTO.
    auto_eligible = id_matched and len(matched) >= 1
    suggestable = id_matched or len(matched) >= 2
    return RuleAssessment(rule, tuple(matched), tuple(missing), id_matched,
                          auto_eligible, suggestable)


def evaluate_rule(rule: Rule, extension: str, raw_text: str,
                  aliases: dict[str, list[str]]) -> tuple[bool, str]:
    """Backward-compatible helper: only identify automatic matches."""
    assessment = assess_rule(rule, extension, raw_text, aliases)
    return ((True, assessment.evidence) if assessment and assessment.auto_eligible else (False, ''))


def approve_review_item(item: Item) -> None:
    """User must confirm manually in GUI; never infer this decision automatically."""
    if item.status != 'REVIEW':
        raise ValueError('Only REVIEW files can be manually approved')
    if not item.rule_row or not item.target_path or not item.document_date:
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
        raise ValueError('Pathway outside approved destination root')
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
        raise ValueError('Computed target outside approved destination root')
    if not rule.rename_prefix.strip():
        raise ReviewNeeded('Rename field not configured in SorterTbl')
    prefix = safe_filename(rule.rename_prefix)
    date_suffix = '-' + period.naming_date
    prefix = prefix[:190 - len(date_suffix)].rstrip(' .-')
    if not prefix:
        raise ReviewNeeded('Rename prefix too long or not usable')
    new_name = safe_filename(prefix + date_suffix) + original.suffix.lower()
    return target_folder / new_name, base, year_name, month_name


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


def preview(settings: dict) -> Plan:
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
    if source == dest_root or inside(source, dest_root) or inside(dest_root, source):
        raise ValueError('Stomach and destination root must be separate, non-nested folders.')
    if inside(brain, source) or inside(brain, dest_root):
        raise ValueError('Brain workbook cannot be inside Stomach or destination tree.')
    if inside(reports, source):
        raise ValueError('Reports cannot be written inside the Stomach.')
    aliases = {normalize(k): v for k, v in settings.get('document_type_aliases', {}).items()}
    items: list[Item] = []
    for path in sorted(source.iterdir(), key=lambda p: p.name.casefold()):
        if not path.is_file() or path.name.startswith('~$'):
            continue
        item = Item(source_filename=path.name, source_path=str(path), status='REVIEW')
        try:
            st = path.stat()
            item.size, item.mtime_ns = st.st_size, st.st_mtime_ns
            if path.suffix.lower() not in SUPPORTED_TYPES:
                item.reason = 'Unsupported file type (not PDF/XLSX/XLSM/CSV/TXT)'
            else:
                raw = extract_document(path)
                if len(normalize(raw)) < 10:
                    item.reason = 'Document has too little readable text (scanned PDF or blank file)'
                else:
                    assessments = [a for r in rules if (a := assess_rule(r, path.suffix.lower(), raw, aliases))]
                    auto = [a for a in assessments if a.auto_eligible]
                    # A document containing *multiple different known IDs* is
                    # dangerous even when only one rule otherwise qualifies.
                    found_identifiers = {compact(a.rule.identifier) for a in assessments
                                         if a.identifier_matched}
                    chosen = None
                    is_auto = False
                    if len(found_identifiers) > 1:
                        item.reason = 'Multiple different Brain account/employee identifiers found; manual investigation required'
                    elif len(auto) > 1:
                        item.reason = ('Ambiguous: multiple qualifying Brain rules: '
                                       + ', '.join(a.rule.rule_row for a in auto))
                    elif len(auto) == 1:
                        chosen, is_auto = auto[0], True
                    else:
                        # Suggestions deliberately need stronger corroboration
                        # without an ID. Do not guess between tied candidates.
                        possible = [a for a in assessments if a.suggestable]
                        if possible:
                            best = max(a.priority for a in possible)
                            winners = [a for a in possible if a.priority == best]
                            if len(winners) == 1:
                                chosen = winners[0]
                            else:
                                item.reason = ('Ambiguous: multiple equally plausible review suggestions: '
                                               + ', '.join(a.rule.rule_row for a in winners))
                        else:
                            item.reason = 'No unique Brain rule with sufficient evidence for a destination suggestion'
                    if chosen:
                        rule = chosen.rule
                        item.client, item.document_type, item.rule_row = rule.client, rule.document_type, rule.rule_row
                        item.match_evidence = chosen.evidence
                        why_review = ('Identifier missing or not found in document; accountant verification required'
                                      if not chosen.identifier_matched else
                                      'Identifier found, but no independent second matching field')
                        try:
                            period = extract_period(raw, rule.date_label)
                            item.document_period, item.period_evidence = period.iso, period.evidence
                            item.document_date = (f'{period.year:04d}-{period.month:02d}-{period.day:02d}'
                                                  if period.day is not None else '')
                            route = route_map.get((route_norm(rule.client), route_norm(rule.document_type)))
                            if route is None:
                                raise ReviewNeeded('No PathTbl entry for client/document type; correct PathTbl')
                            month_num = fiscal_start(route.fiscal_start_month)
                            dest_rule = replace(rule, pathway=route.pathway)
                            item.identification_prefix = rule.rename_prefix
                            target, base, year_name, month_name = destination(
                                dest_rule, path, dest_root, True,
                                period, month_num, settings.get('default_month_style', '##-MMM'),
                                route.document_type if route.path_sequence == 'year/subfolder/month' else '',
                                route.path_sequence)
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
                                item.reason = 'Identifier and independent attribute matched; dated target awaiting approval'
                            else:
                                item.reason = 'SUGGESTION ONLY: ' + why_review + '. ' + chosen.evidence
                        except ReviewNeeded as issue:
                            item.reason = ('' if is_auto else why_review + '; ') + str(issue)
            item.sha256 = file_hash(path)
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
            for it in collision:
                it.status, it.reason = 'REVIEW', 'Two incoming files would have same proposed target; resolve conflict before approval'
                it.target_path = ''  # no actionable suggestion with a collision
                it.target_filename = ''
    return Plan(str(brain), file_hash(brain), str(source), str(dest_root), str(reports),
                len(rules), items, routes, '', '', fiscal_by_client, True,
                settings.get('default_month_style', '##-MMM'), rules)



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
    if not (1900 <= int(year) <= 2100 and 1 <= int(month) <= 12):
        raise ValueError('Select a valid reporting year (1900–2100) and month')
    # Full dates cannot be inferred from YYYY-MM alone. A human must verify
    # and explicitly supply a day unless it was extracted for the same month.
    if day is None and item.document_date and item.document_date[:7] == f'{int(year):04d}-{int(month):02d}':
        day = int(item.document_date[-2:])
    if day is None:
        raise ValueError('Enter the verified statement/report date day (1–31). Do not assume month end.')
    from datetime import date
    try:
        exact = date(int(year), int(month), int(day))
    except ValueError as exc:
        raise ValueError('Invalid date; check the verified day for this month') from exc
    route = choose_route(plan.routes, client, document_type)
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
    if not prefix:
        raise ValueError('Multiple Rename values for client/type. Select a specific identified rule before manual correction.')
    rule = Rule(route.client, route.document_type, source.suffix.lstrip('.'), '', '', '',
                prefix, route.pathway, route.route_row)
    target, base, yy, mm = destination(rule, source, Path(plan.destination_root),
                                       plan.allow_absolute_paths, PeriodChoice(int(year), int(month), 'MANUAL DATE', exact.day),
                                       fiscal, plan.month_style,
                                       route.document_type if route.path_sequence == 'year/subfolder/month' else '',
                                       route.path_sequence)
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
    adjusted.document_period = f'{int(year):04d}-{int(month):02d}'
    adjusted.document_date = exact.isoformat()
    adjusted.period_evidence = 'MANUAL PERIOD OVERRIDE: independently verified by accountant'
    adjusted.target_path, adjusted.target_filename = str(target), target.name
    adjusted.folder_base, adjusted.fiscal_month_number = str(base), fiscal
    adjusted.year_folder, adjusted.month_folder = yy, mm
    adjusted.post_month_folder = route.document_type if route.path_sequence == 'year/subfolder/month' else ''
    adjusted.path_sequence, adjusted.routing_source = route.path_sequence, route.route_row
    adjusted.default_month_style = plan.month_style
    adjusted.review_notes = notes.strip()
    adjusted.manual_correction = f'{route.client} | {route.document_type} | {adjusted.document_date}'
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
    return report_path, history_path, counts


def load_settings(settings_file: Path = APP_ROOT / 'settings.json') -> dict:
    with settings_file.open(encoding='utf-8') as f:
        return json.load(f)
