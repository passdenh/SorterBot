"""Offline reporting-period extraction and year/month folder conventions.

Conservative by design: a missing/ambiguous accounting period must be reviewed,
unless the Trust Mode caller supplies a separately approved inference policy.
A fiscal year is labelled by its start and end years (e.g. Apr 2025 -> 2025-2026
when fiscal_start_month is 4). All dates here are document-content dates, NEVER
filesystem creation/modification dates or file names.
"""
from __future__ import annotations

import calendar
import re
from dataclasses import dataclass
from datetime import date, timedelta
from pathlib import Path


class ReviewNeeded(ValueError):
    """Business-rule uncertainty; hold for human review, not a software error."""


MONTH_NAMES = {name.lower(): i for i, name in enumerate(calendar.month_name) if name}
MONTH_NAMES.update({name.lower(): i for i, name in enumerate(calendar.month_abbr) if name})
MONTH_LOOKUP = '|'.join(sorted((re.escape(name) for name in MONTH_NAMES), key=len, reverse=True))
DATE_PATTERN = re.compile(
    rf'(?<!\w)(?P<iso>(?:19|20)\d{{2}}[-/]\d{{1,2}}(?:[-/]\d{{1,2}})?)'
    rf'|(?<!\w)(?P<numeric>\d{{1,2}}[./-]\d{{1,2}}[./-](?:(?:19|20)\d{{2}}|\d{{2}}))(?!\d)'
    rf'|(?<!\w)(?P<monthname>(?:{MONTH_LOOKUP})\.?\s+(?:\d{{1,2}}(?:st|nd|rd|th)?[,]?\s+)?(?:19|20)\d{{2}})'
    rf'|(?<!\w)(?P<monthyear>\d{{1,2}}[/-](?:19|20)\d{{2}})(?!\d)',
    re.IGNORECASE,
)
# Higher priority is a period-ending / period label; dates of creation/payment
# cannot automatically override an explicit reporting period.
PERIOD_LABELS = [
    (4, re.compile(r'\b(?:statement\s+period|reporting\s+period|report\s+period|'
                   r'pay\s+period(?:\s+ending|\s+end)?|period\s+(?:ending|end|covered)|period\s+start\s*[-–/]?\s*end\s*date|'
                   r'for\s+the\s+month\s+of|month\s+ending|billing\s+period|'
                   r'statement\s+(?:ending|end)|closing\s+date|period\s+end\s+date)\b', re.I)),
    (3, re.compile(r'\b(?:period|report\s+month|statement\s+month|reporting\s+month|'
                   r'month\s+of|month:)\b', re.I)),
    (2, re.compile(r'\b(?:statement\s+date|as\s+of\s+date|as\s+of)\b', re.I)),
]


@dataclass(frozen=True)
class PeriodChoice:
    year: int
    month: int
    evidence: str
    day: int | None = None  # Actual day printed in document; never infer from month alone.
    date_for_filename: date | None = None  # May be in following month for credit cards.

    @property
    def iso(self) -> str:
        return f'{self.year:04d}-{self.month:02d}'

    @property
    def naming_date(self) -> str:
        value = self._document_date
        if value is None:
            raise ReviewNeeded('Exact statement/report date not found; verify full date in Correct Destination')
        return f'{value.month}.{value.day}.{value.year:04d}'

    @property
    def _document_date(self) -> date | None:
        return self.date_for_filename or (date(self.year, self.month, self.day) if self.day is not None else None)

    @property
    def actual_date_iso(self) -> str:
        return self._document_date.isoformat() if self._document_date else ''


def fiscal_start(value: object) -> int:
    if value is None or str(value).strip() == '':
        return 1
    text = str(value).strip()
    if text.endswith('.0') and text[:-2].isdigit():
        text = text[:-2]
    if text.isdigit() and 1 <= int(text) <= 12:
        return int(text)
    for name, number in MONTH_NAMES.items():
        if text.lower() == name:
            return number
    raise ValueError(f'Fiscal Start Month must be 1–12 or a month name, not {value!r}')


# Shared-month statement periods occur on brokerage statements, e.g.
# 'October 1-31, 2026' or 'Oct 1 through Oct 31, 2026'.  These are
# genuine two-date ranges, NOT single standalone dates.
_SHARED_MONTH_RANGE = re.compile(
    rf'(?<![A-Za-z])(?P<first>{MONTH_LOOKUP})\.?\s+'
    rf'(?P<start>\d{{1,2}})(?:st|nd|rd|th)?\s*(?:-|–|—|through|thru|to)\s*'
    rf'(?:(?P<second>{MONTH_LOOKUP})\.?\s+)?'
    rf'(?P<end>\d{{1,2}})(?:st|nd|rd|th)?\s*,?\s*'
    rf'(?P<year>(?:19|20)\d{{2}})\b', re.IGNORECASE)


def shared_month_range(fragment: str) -> tuple[date, date] | None:
    m = _SHARED_MONTH_RANGE.search(fragment)
    if not m:
        return None
    try:
        y = int(m.group('year'))
        a = MONTH_NAMES[m.group('first').lower()]
        b = MONTH_NAMES[(m.group('second') or m.group('first')).lower()]
        start, end = date(y, a, int(m.group('start'))), date(y, b, int(m.group('end')))
    except (ValueError, KeyError):
        return None
    if end < start or (end - start).days > 65:
        return None
    return start, end


def _dates(fragment: str) -> list[tuple[date, int, int, bool]]:
    matches = []
    for m in DATE_PATTERN.finditer(fragment):
        try:
            if m.group('iso'):
                chunks = [int(x) for x in re.split('[-/]', m.group('iso'))]
                y, mo = chunks[:2]
                explicit_day = len(chunks) == 3
                d = chunks[2] if explicit_day else 1
            elif m.group('numeric'):
                mo, d, y = [int(x) for x in re.split(r'[./-]', m.group('numeric'))]
                explicit_day = True
                if y < 100:
                    y += 2000  # modern statements: 10/31/26 -> 2026, not file metadata
            elif m.group('monthname'):
                words = m.group('monthname').replace(',', ' ').replace('.', ' ').split()
                mo = MONTH_NAMES[words[0].lower()]
                y = int(words[-1])
                explicit_day = len(words) == 3
                d = int(re.sub(r'(st|nd|rd|th)$', '', words[1])) if explicit_day else 1
            else:
                mo, y = [int(x) for x in re.split('[/-]', m.group('monthyear'))]
                explicit_day = False
                d = 1
            found = date(y, mo, d)
            matches.append((found, m.start(), m.end(), explicit_day))
        except (ValueError, KeyError):
            continue
    # Avoid double-counting a substring of a previously recognized date.
    out = []
    last_end = -1
    for item in matches:
        if item[1] >= last_end:
            out.append(item)
            last_end = item[2]
    return out


def _pick_from_line(fragment: str) -> tuple[date, bool] | None:
    shared = shared_month_range(fragment)
    if shared:
        return shared[1], True
    values = _dates(fragment)
    if not values:
        return None
    distinct = {(d.year, d.month) for d, _, _, _ in values}
    if len(distinct) == 1:
        return values[-1][0], values[-1][3]
    # An explicitly delimited period range sorts to the ending month.
    between = fragment[values[0][2]:values[-1][1]]
    if len(values) == 2 and re.search(r'\s(?:to|through|thru|until)\s|\s[-–—]\s', between, re.I):
        if values[0][0] > values[1][0]:
            raise ReviewNeeded('Period range dates are reversed; check document')
        return values[-1][0], values[-1][3]
    raise ReviewNeeded('Conflicting dates on the same period line; review required')


def extract_period(raw_text: str, custom_label: str = '') -> PeriodChoice:
    """Prefer labeled statement/payroll ranges; ignore interest/prior comparisons."""
    lines=[re.sub(r'\s+', ' ', x).strip() for x in raw_text.splitlines() if x.strip()]
    labels=[(6,re.compile(re.escape(custom_label), re.I))] if custom_label else PERIOD_LABELS
    choices=[]
    for i,line in enumerate(lines):
        if NEGATIVE_DATE_CONTEXT.search(line) or INTEREST_WINDOW.search(line):
            continue
        for priority,pat in labels:
            m=pat.search(line)
            if not m:
                continue
            fragment=line[m.end():].lstrip(' :–—-')
            if not _dates(fragment) and not shared_month_range(fragment) and i+1<len(lines):
                fragment=lines[i+1]
            chosen=_pick_from_line(fragment)
            if chosen:
                choices.append((priority, chosen[0], chosen[1], line[:140]))
            break
    if not choices and not custom_label:
        candidates=[(pair,i,line[:140]) for i,line in enumerate(lines)
                    if not NEGATIVE_DATE_CONTEXT.search(line)
                    if (pair:=explicit_date_range(line))]
        # Ignore interest windows whenever any other range exists; if one is the ONLY range, keep the
        # long-standing behaviour so statements that already dated correctly do not change.
        ranges=[c for c in candidates if not INTEREST_WINDOW.search(lines[c[1]])] or candidates
        unique={p for p,_,_ in ranges}
        top=any(i<18 for _,i,_ in ranges)
        context=bool(re.search(r'(?i)\b(?:statement|payroll\s+journal)\b', raw_text[:1600]))
        # HSBC-style bank exports can put the *only* unlabeled main period
        # at line 25, followed by an OPENING BALANCE row on line 40.
        # A unique header range near an opening balance is more reliable
        # than an arbitrary early range in the transaction section.
        account_context = bool(re.search(r'(?i)\b(?:bank|account|checking|savings|statement)\b',
                                         ' '.join(lines[:22])))
        header_balance_range = account_context and any(
            i < 55 and any(re.search(r'(?i)\b(?:opening|beginning)\s+(?:account\s+)?balance\b', line2)
                           for line2 in lines[i+1:i+24])
            for _,i,_ in ranges)
        if len(unique)==1 and (len(ranges)>=2 or top and context or header_balance_range):
            start,end=next(iter(unique))
            basis = 'STATEMENT HEADER RANGE' if header_balance_range else 'CONSISTENT DATE RANGE'
            return PeriodChoice(end.year,end.month,basis+': '+ranges[0][2],end.day)
    if not choices:
        raise ReviewNeeded('No unambiguous statement/reporting period date found inside document')
    max_rank=max(v[0] for v in choices)
    best=[v for v in choices if v[0]==max_rank]
    if len({(v[1].year,v[1].month) for v in best})!=1:
        raise ReviewNeeded('Conflicting primary reporting months')
    exact={v[1] for v in best if v[2]}
    if len(exact)>1:
        raise ReviewNeeded('Conflicting primary statement/report dates')
    _,dt,full,evidence=best[0]
    if exact:
        dt=next(iter(exact));full=True
    return PeriodChoice(dt.year,dt.month,evidence,dt.day if full else None)


def year_folder(period: PeriodChoice, start: int) -> str:
    if start == 1:
        return str(period.year)
    first = period.year if period.month >= start else period.year - 1
    return f'{first}-{first + 1}'


def _month_folder_info(name: str):
    m = re.fullmatch(r'(0?[1-9]|1[0-2])[-_ ]+([A-Za-z]+)', name.strip())
    if not m or MONTH_NAMES.get(m.group(2).lower()) != int(m.group(1)):
        return None
    return int(m.group(1))


def select_month_folder(base: Path, year_name: str, month: int, default_style: str = '##-MMM') -> str:
    """Ignore unrelated/misspelled folders; reuse a unique target month; otherwise use Settings."""
    if default_style not in ('##-MMM', '##-month'):
        raise ValueError('Default month style must be ##-MMM or ##-month')
    yearpath = base / year_name
    matches = [folder.name for folder in yearpath.iterdir()
               if folder.is_dir() and _month_folder_info(folder.name) == month] if yearpath.is_dir() else []
    if len(matches) > 1:
        raise ReviewNeeded(f'Multiple target-month folders for {month:02d}: {matches}')
    if matches:
        return matches[0]
    label = calendar.month_abbr[month] if default_style == '##-MMM' else calendar.month_name[month]
    return f'{month:02d}-{label}'


# Credit card pricing disclosures often contain an old date (e.g. 'accurate
# as of 12/31/2025'). That is not an accounting statement date. Keep this
# exclusion tightly tied to disclosure language so valid 'As Of' balances
# in ordinary statements still work.
CREDIT_DISCLOSURE_CONTEXT = re.compile(
    r'(?i)\b(?:information\s+about\s+the\s+cost\s+of\s+(?:the|your)\s+credit\s+card\s+account|'
    r'credit\s+card\s+(?:cost|pricing|rate)\s+disclosure)\b')

NEGATIVE_DATE_CONTEXT = re.compile(r'(?i)\b(?:interest\s+(?:earned|accrued|period)|'
                                   r'prior\s+period|previous\s+period|comparison|service\s+fee|fee\s+period|'
                                   r'payment\s+due|due\s+date|run\s+date|reconciled\s+on|'
                                   r'information\s+about\s+the\s+cost\s+of\s+(?:the|your)\s+credit\s+card\s+account|'
                                   r'credit\s+card\s+(?:cost|pricing|rate)\s+disclosure)\b')

# An interest window ('Interest paid from 10/30/26 thru 11/29/26') is not the statement period.
INTEREST_WINDOW = re.compile(r'(?i)\binterest\s+(?:paid|credited|posted)\s+(?:from|between|for\s+the\s+period)\b')

# Repeated, page-numbered statement dates are reliable fallback evidence
# when no primary statement period/closing date is available. A single
# dated page header is *not* enough for an automatic decision.
STATEMENT_PAGE_DATE = re.compile(
    rf'^\s*(?P<date>(?:{MONTH_LOOKUP})\.?\s+\d{{1,2}}(?:st|nd|rd|th)?\s*,?\s*(?:19|20)\d{{2}}|'
    rf'\d{{1,2}}[./-]\d{{1,2}}[./-](?:(?:19|20)\d{{2}}|\d{{2}}))'
    rf'\s+(?:Page|Pg\.?)\s*(?P<page>\d{{1,3}})\s*(?:of|/)\s*(?P<total>\d{{1,3}})\b',
    re.IGNORECASE)


def extract_repeated_statement_header_date(raw_text: str) -> PeriodChoice:
    """Require 2+ unique numbered pages displaying one identical full date.

    This is used only as a late fallback for bank/credit card statements, not
    generic documents. A second conflicting header date always requires review.
    """
    candidates: dict[date, set[int]] = {}
    for line in raw_text.splitlines():
        match = STATEMENT_PAGE_DATE.match(re.sub(r'\s+', ' ', line).strip())
        if not match:
            continue
        page_no, total = int(match.group('page')), int(match.group('total'))
        if not 1 <= page_no <= total or total < 2:
            continue
        dates = _dates(match.group('date'))
        if len(dates) != 1 or not dates[0][3]:
            continue
        candidates.setdefault(dates[0][0], set()).add(page_no)
    if len(candidates) > 1:
        raise ReviewNeeded('Conflicting statement dates in numbered page headers')
    if not candidates:
        raise ReviewNeeded('No repeated dated statement page headers found')
    dt, pages = next(iter(candidates.items()))
    if len(pages) < 2:
        raise ReviewNeeded('Statement page date appears on only one numbered page')
    return PeriodChoice(dt.year, dt.month,
                        f'REPEATED STATEMENT PAGE HEADER: {dt.isoformat()} on {len(pages)} pages',
                        dt.day, dt)



def explicit_date_range(text: str):
    shared = shared_month_range(text)
    if shared:
        return shared
    dates = [(d, start, end, full) for d, start, end, full in _dates(text)]
    if len(dates) != 2 or not all(x[3] for x in dates):
        return None
    middle = text[dates[0][2]:dates[1][1]]
    if not re.fullmatch(r'\s*(?:to|through|thru|until|[-–—])\s*', middle, re.I):
        return None
    left, right = dates[0][0], dates[1][0]
    if right < left or (right - left).days > 65:
        return None
    return left, right


def date_diagnostics(text: str, document_type: str = '') -> list[str]:
    """Show local date candidates AND the authoritative selection decision."""
    lines=[]
    if document_type:
        try:
            selected = extract_document_period(text, document_type)
            lines.append(f'SELECTED REPORTING PERIOD: {selected.iso}; '
                         f'exact report date: {selected.actual_date_iso or "not verified"}')
            lines.append('Selection evidence: ' + selected.evidence[:170])
        except ReviewNeeded as exc:
            lines.append('NOT SELECTED: ' + str(exc))
        lines.append('')
    for idx, raw in enumerate(text.splitlines()):
        line=re.sub(r'\s+', ' ', raw).strip()
        if _dates(line) or shared_month_range(line):
            tag = ('comparison/other' if NEGATIVE_DATE_CONTEXT.search(line) else
                   'interest window (not the statement period)' if INTEREST_WINDOW.search(line) else
                   'date range' if explicit_date_range(line) else 'date candidate')
            lines.append(f'Line {idx+1} [{tag}]: {line[:155]}')
        if len(lines)>=45:
            lines.append('(more dates omitted)')
            break
    return lines


# Document-type specific date policies. Document Type is assigned by SorterTbl.

LETTER_DATE_LABEL = re.compile(r'(?i)\b(?:letter\s+date|issue\s+date|date\s+issued|dated|date)\s*[:#-]?\s*')
CREDIT_RANGE_LABEL = re.compile(r'(?i)\b(?:statement\s+period|billing\s+period|billing\s+cycle|period\s+covered|billing\s+dates)\b\s*[:#-]?\s*')


def extract_letter_date(raw_text: str) -> PeriodChoice:
    lines=[re.sub(r'\s+', ' ', t).strip() for t in raw_text.splitlines() if t.strip()]
    labeled=[]
    for line in lines:
        match=LETTER_DATE_LABEL.search(line)
        if match:
            labeled.extend((v,line[:140]) for v,_,_,full in _dates(line[match.end():]) if full)
    uniq={x[0] for x in labeled}
    if len(uniq)>1:
        raise ReviewNeeded('Transfer letter has conflicting labeled issue dates')
    if len(uniq)==1:
        d=next(iter(uniq))
        return PeriodChoice(d.year,d.month,'LETTER DATE: '+labeled[0][1],d.day,d)
    top=[(d,line[:140]) for line in lines[:16] for d,_,_,full in _dates(line) if full]
    all_dates={d for line in lines for d,_,_,full in _dates(line) if full}
    if len({d for d,_ in top})==len(all_dates)==1:
        d=top[0][0]
        return PeriodChoice(d.year,d.month,'SINGLE TOP-OF-LETTER DATE: '+top[0][1],d.day,d)
    raise ReviewNeeded('Transfer letter needs one unambiguous issue date near its top')


def extract_cc_period(raw_text: str) -> PeriodChoice:
    lines=[re.sub(r'\s+', ' ', v).strip() for v in raw_text.splitlines() if v.strip()]
    label=re.compile(r'(?i)\b(?:opening\s*[/&-]\s*closing\s+date|'
                     r'billing\s+(?:period|cycle|dates)|statement\s+period|'
                     r'period\s+covered)\b\s*[:#-]?\s*')
    found=set()
    for i,line in enumerate(lines):
        m=label.search(line)
        if not m:
            continue
        frag=line[m.end():].lstrip(' :–—-')
        pair=explicit_date_range(frag)
        if pair is None and i+1<len(lines):
            pair=explicit_date_range(lines[i+1])
        if pair is not None:
            found.add(pair)
    if len(found)!=1:
        if not found:
            try:
                return extract_labeled_date(raw_text,
                    (r'statement\s+closing\s+date',r'closing\s+date',r'statement\s+date'),
                    'Credit card closing')
            except ReviewNeeded as exc:
                if 'Conflicting' in str(exc):
                    raise
            # Secondary evidence: identical statement dates printed next to
            # page numbers on 2+ distinct pages. Disclosures do not qualify.
            return extract_repeated_statement_header_date(raw_text)
        raise ReviewNeeded('CC Statement has multiple conflicting billing periods')
    start,end=next(iter(found));counts={}
    day=start
    while day<=end:
        key=(day.year,day.month)
        counts[key]=counts.get(key,0)+1
        day+=timedelta(days=1)
    most=max(counts.values());winners=[k for k,n in counts.items() if n==most]
    if len(winners)!=1:
        raise ReviewNeeded('CC Statement billing period splits evenly between months')
    y,m=winners[0]
    return PeriodChoice(y,m,f'CC BILLING PERIOD: {start} through {end}',end.day,end)



# A reconciliation may contain both the intended period-end and an unrelated
# later date on which the bookkeeper completed reconciliation. Only the
# accounting period determines routing and filename.
RECON_HEADING = re.compile(r'(?i)\b(?:reconciliation\s+report|account\s+reconciliation|bank\s+reconciliation|reconciliation\s+summary)\b')
RECON_PERIOD_LABEL = re.compile(r'(?i)\b(?:period\s+(?:ending|ended|end)|statement\s+(?:ending|end)|as\s+of)\b\s*(?:date\s*)?[:#-]?')
RECON_COMPLETION_LABEL = re.compile(r'(?i)\b(?:reconciled\s+on|reconciliation\s+(?:completed|performed|run)\s+(?:on|date)|date\s+reconciled)\b')


def reconciliation_heading_present(raw_text: str) -> bool:
    # Only headings in the first portion count: an unrelated note in the body
    # of an account statement must not establish its document type.
    first = '\n'.join(x for x in raw_text.splitlines() if x.strip())[:2200]
    return bool(RECON_HEADING.search(first))


def extract_reconciliation_period(raw_text: str) -> PeriodChoice:
    """Account / period-ending evidence only; never the 'reconciled on' date."""
    if not reconciliation_heading_present(raw_text):
        raise ReviewNeeded('Reconciliation heading absent; verify document type')
    lines=[re.sub(r'\s+',' ',x).strip() for x in raw_text.splitlines() if x.strip()]
    candidates=[]
    # Document headers can put account name on one line, period ending on
    # the next. Search a generous initial section, but reject conflicts.
    for i,line in enumerate(lines[:70]):
        if RECON_COMPLETION_LABEL.search(line) or NEGATIVE_DATE_CONTEXT.search(line):
            continue
        m=RECON_PERIOD_LABEL.search(line)
        if not m:
            continue
        # "Period Ending / Statement Ending" is the reconciliation's own label; "as of" is weaker evidence.
        explicit=not re.match(r'(?i)as\s+of\b', m.group(0))
        fragment=line[m.end():]
        if not _dates(fragment) and i+1<len(lines) and not RECON_COMPLETION_LABEL.search(lines[i+1]):
            fragment=lines[i+1]
        vals=_dates(fragment)
        if len(vals)==1 and vals[0][3]:
            candidates.append((vals[0][0],line[:160],explicit))
        elif len(vals)==2 and explicit_date_range(fragment):
            candidates.append((vals[-1][0],line[:160],explicit))
    # Register balances "as of" a later run date must not compete with an explicit Period Ending.
    # They are used only when the document has no Period Ending label at all.
    chosen=[c for c in candidates if c[2]] or candidates
    unique={d for d,_,_ in chosen}
    if len(unique)>1:
        raise ReviewNeeded('Conflicting reconciliation period-ending dates; review required')
    if not unique:
        raise ReviewNeeded('Reconciliation period ending date not found near account heading')
    dt=next(iter(unique))
    return PeriodChoice(dt.year,dt.month,'RECONCILIATION PERIOD END: '+chosen[0][1],dt.day,dt)


def extract_labeled_date(raw_text: str, labels: tuple[str,...], description: str) -> PeriodChoice:
    """Single explicit document-date label; never pick an unlabeled due date."""
    lines=[re.sub(r'\s+',' ',x).strip() for x in raw_text.splitlines() if x.strip()]
    pattern=re.compile(r'(?i)\b(?:'+ '|'.join(labels) +r')\b\s*[:#-]?')
    found=[]
    for i,line in enumerate(lines):
        m=pattern.search(line)
        if not m:
            continue
        # Some data sources put Billing Date and Due Date in ONE cell.
        # A negative label after the positive one must not disqualify it.
        if NEGATIVE_DATE_CONTEXT.search(line[:m.start()]):
            continue
        fragment=line[m.end():]
        # One spreadsheet cell can contain many labeled dates (e.g. Pay Date,
        # P/E Date, Run Date). Only the date immediately following THIS label
        # belongs to it; do not count other labels as ambiguity.
        immediate = _dates(fragment)
        if immediate and immediate[0][1] <= 8 and immediate[0][3]:
            found.append((immediate[0][0],line[:140]))
            continue
        if not immediate and i+1<len(lines) and not NEGATIVE_DATE_CONTEXT.search(lines[i+1]):
            following=_dates(lines[i+1])
            if following and following[0][1] <= 8 and following[0][3]:
                found.append((following[0][0],line[:140]))
    if len({v for v,_ in found})>1:
        raise ReviewNeeded('Conflicting '+description.lower()+' dates; review required')
    if not found:
        raise ReviewNeeded(description+' date not found in document')
    dt=found[0][0]
    return PeriodChoice(dt.year,dt.month,description.upper()+': '+found[0][1],dt.day,dt)


def extract_invoice_period(raw_text: str, *, prefer_billing: bool = False) -> PeriodChoice:
    """For payroll invoices, Billing Date is authoritative over Due Date.

    Ordinary invoices retain the v1.3 Invoice-Date-first policy. A due date
    is never a fallback for filing.
    """
    invoice_labels = (r'invoice\s+date', r'date\s+of\s+invoice')
    billing_labels = (r'billing\s+date', r'bill\s+date')
    primary, secondary = ((billing_labels, 'Billing'), (invoice_labels, 'Invoice')) if prefer_billing else (
                          (invoice_labels, 'Invoice'), (billing_labels, 'Billing'))
    try:
        return extract_labeled_date(raw_text, primary[0], primary[1])
    except ReviewNeeded as error:
        if 'Conflicting' in str(error):
            raise
    return extract_labeled_date(raw_text, secondary[0], secondary[1])


def is_payroll_invoice_layout(raw_text: str) -> bool:
    """Identify payroll invoice *content* even if the Brain says Payroll report.

    The header must contain both an invoice indicator and a Billing Date;
    an ordinary payroll report mentioning an invoice deep in its details
    must not switch away from its Pay Date policy.
    """
    header = '\n'.join(line for line in raw_text.splitlines() if line.strip())[:2400]
    return bool(re.search(r'(?i)(?:\b(?:benefit[_\s-]*invoice|invoice\s*(?:number|no\.?|#))\b|\binvoice\b)',
                          header) and
                re.search(r'(?i)\bbilling\s+date\b', header))


def extract_payroll_allocation_period(raw_text: str) -> PeriodChoice:
    try:
        return extract_labeled_date(raw_text,(r'pay\s+date',r'check\s+date',r'payment\s+date'),'Payroll pay')
    except ReviewNeeded as error:
        if 'Conflicting' in str(error):
            raise
    return extract_labeled_date(raw_text,(r'p\s*/\s*e\s+date',r'period\s+end(?:ing)?\s+date'),'Payroll period ending')


# v1.5.1: some bank statements (e.g. Pinnacle) print no period label at all. Their only period
# clue is the opening and closing balance dates in the summary box:  "Balance 11/02/26" ... "Balance 11/30/26".
BALANCE_DATE_LINE = re.compile(r'(?i)^balance\s+(?:as\s+of\s+)?(?P<date>\d{1,2}/\d{1,2}/(?:\d{4}|\d{2}))'
                               r'\s*(?P<amount>\$?-?[\d,]+\.\d{2})?$')
AMOUNT_ONLY = re.compile(r'^\$?-?[\d,]+\.\d{2}$')
DAYS_IN_PERIOD = re.compile(r'(?i)\bdays\s+in\s+(?:statement\s+)?(?:period|cycle)\b\D{0,6}(\d{1,3})\b')


def extract_balance_date_pair(raw_text: str) -> PeriodChoice:
    """Opening/closing balance dates as the statement period, only when the document corroborates them.

    Requires exactly two 'Balance <date>' lines, both in the summary at the top, in chronological order
    and within 45 days, AND one independent confirmation: a 'Days in Period' figure that matches the span,
    or the closing balance repeated beside the end date elsewhere (a daily-balance table). The later
    date is the period end. Anything murkier is left for review.
    """
    lines = [re.sub(r'\s+', ' ', x).strip() for x in raw_text.splitlines() if x.strip()]
    found = []
    for i, line in enumerate(lines):
        match = BALANCE_DATE_LINE.match(line)
        if not match:
            continue
        parsed = _dates(match.group('date'))
        if len(parsed) != 1 or not parsed[0][3]:
            continue
        amount = match.group('amount') or (lines[i + 1] if i + 1 < len(lines) and AMOUNT_ONLY.match(lines[i + 1]) else '')
        found.append((i, parsed[0][0], amount))
    if len(found) != 2:
        raise ReviewNeeded('No paired opening/closing balance dates found')
    (first_i, start, _), (second_i, end, amount) = found
    if max(first_i, second_i) >= 20:
        raise ReviewNeeded('Balance dates are not in the statement summary')
    span = (end - start).days
    if not 0 < span <= 45:
        raise ReviewNeeded('Balance dates do not form a single statement period')
    days_ok = any(int(m.group(1)) in (span, span + 1) for line in lines if (m := DAYS_IN_PERIOD.search(line)))
    end_mmdd, closing = f'{end.month:02d}/{end.day:02d}', amount.lstrip('$').strip()
    closing_ok = bool(closing) and any(end_mmdd in line and closing in line
                                       for j, line in enumerate(lines) if j not in (second_i, second_i + 1))
    if not (days_ok or closing_ok):
        raise ReviewNeeded('Paired balance dates found but not corroborated by the statement')
    basis = 'Days in Period' if days_ok else 'closing balance repeated beside the end date'
    return PeriodChoice(end.year, end.month,
                        f'BALANCE DATE PAIR: Balance {start:%m/%d/%y} to Balance {end:%m/%d/%y} (confirmed by {basis})',
                        end.day, end)


def extract_bank_period(raw_text: str, custom_label: str = '') -> PeriodChoice:
    """Keep existing period rules, then narrowly permit a labeled closing date.

    Do not guess from downloaded filenames or an isolated payment due date.
    """
    try:
        return extract_period(raw_text,custom_label)
    except ReviewNeeded as error:
        # Python clears 'except as error' after the handler exits. Preserve
        # the message as ordinary data before trying the next reader.
        original_message = str(error)
        if custom_label or 'No unambiguous' not in original_message:
            raise
    try:
        return extract_labeled_date(raw_text,
            (r'statement\s+date',r'statement\s+closing\s+date',r'closing\s+date',
             r'as\s+of\s+date'), 'Statement closing')
    except ReviewNeeded as exc:
        if 'Conflicting' in str(exc):
            raise
    try:
        return extract_repeated_statement_header_date(raw_text)
    except ReviewNeeded as exc:
        if 'Conflicting' in str(exc):
            raise
    try:
        return extract_balance_date_pair(raw_text)
    except ReviewNeeded:
        raise ReviewNeeded(original_message) from None

def extract_document_period(raw_text: str, document_type: str,
                            custom_label: str = '') -> PeriodChoice:
    category = re.sub(r'\s+', ' ', document_type.strip().casefold())
    if 'reconcil' in category:
        return extract_reconciliation_period(raw_text)
    if category in {'cc statement', 'credit card statement', 'credit card statements', 'cc statements'}:
        return extract_cc_period(raw_text)
    if category in {'transfer letter', 'transfer letters', 'schwab letter'}:
        return extract_letter_date(raw_text)
    if 'invoice' in category:
        return extract_invoice_period(raw_text, prefer_billing=('payroll' in category))
    if 'payroll' in category and any(v in category for v in ('allocation', 'register', 'report')):
        # Some benefit/payroll invoice workbooks are classified as Payroll
        # report in SorterTbl. Prefer the labeled Billing Date *only* when
        # the header actually has the structure of an invoice.
        if is_payroll_invoice_layout(raw_text):
            return extract_invoice_period(raw_text, prefer_billing=True)
        try:
            return extract_payroll_allocation_period(raw_text)
        except ReviewNeeded as err:
            if 'Conflicting' in str(err):
                raise
            return extract_period(raw_text,custom_label)
    if category in {'cc statement', 'credit card statement', 'credit card statements', 'cc statements'}:
        return extract_cc_period(raw_text)
    if 'bank statement' in category or 'brokerage statement' in category:
        return extract_bank_period(raw_text,custom_label)
    return extract_period(raw_text, custom_label)


TRUST_INFERRED_PREFIX = 'TRUST_MODE_INFERRED_PREVIOUS_MONTH'


def safe_previous_month_inference(raw_text: str, today: date) -> PeriodChoice:
    """For explicitly approved Trust rules ONLY. Never infer an exact date.

    A missing-date failure may contain due dates, historic interest ranges,
    etc. Reject any recognizable primary statement/period date contradicting
    the previous month. Caller must separately validate the Rule approval.
    """
    month_end = today.replace(day=1) - timedelta(days=1)
    target = (month_end.year, month_end.month)
    lines = [re.sub(r'\s+', ' ', line).strip() for line in raw_text.splitlines() if line.strip()]
    important = re.compile(
        r'(?i)\b(?:statement\s+(?:date|period|ending|closing)|'
        r'reporting\s+period|period\s+(?:ending|end|covered)|'
        r'closing\s+date|opening\s*[/&-]\s*closing\s+date|'
        r'as\s+of\s+date|billing\s+period)\b')
    for i, line in enumerate(lines):
        if NEGATIVE_DATE_CONTEXT.search(line):
            continue
        match = important.search(line)
        if not match:
            continue
        tail = line[match.end():]
        found = [v[0] for v in _dates(tail) if v[3]]
        if not found and i+1 < len(lines) and not NEGATIVE_DATE_CONTEXT.search(lines[i+1]):
            found = [v[0] for v in _dates(lines[i+1]) if v[3]]
        # An explicit range can begin in the preceding month. Only its end
        # establishes a contradiction, not the opening day.
        pair = explicit_date_range(tail)
        if pair is None and i+1 < len(lines) and not NEGATIVE_DATE_CONTEXT.search(lines[i+1]):
            pair = explicit_date_range(lines[i+1])
        if pair:
            found = [pair[1]]
        if found and any((d.year, d.month) != target for d in found):
            raise ReviewNeeded('Conflicting primary statement date: previous-month Trust inference blocked')
    return PeriodChoice(target[0], target[1],
                        f'{TRUST_INFERRED_PREFIX}: {target[0]:04d}-{target[1]:02d}; exact date unknown')
