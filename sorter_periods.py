"""Offline reporting-period extraction and year/month folder conventions.

Conservative by design: a missing/ambiguous accounting period must be reviewed.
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
                   r'pay\s+period(?:\s+ending|\s+end)?|period\s+(?:ending|end|covered)|'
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
    """Extract a reporting period; deliberately refuse ambiguous/non-period dates.

    A custom Date Label (optional Brain column) restricts matches to precisely
    that label. This allows document-specific dates without a broad guess.
    """
    lines = [re.sub(r'\s+', ' ', x).strip() for x in raw_text.splitlines()]
    lines = [line for line in lines if line]
    if custom_label.strip():
        pattern = re.compile(r'(?<!\w)' + re.escape(custom_label.strip()) + r'(?!\w)', re.I)
        labels = [(5, pattern)]
    else:
        labels = PERIOD_LABELS
    candidates: list[tuple[int, date, bool, str]] = []
    for idx, line in enumerate(lines):
        for priority, pattern in labels:
            match = pattern.search(line)
            if not match:
                continue
            # Keep only the value following the label, not unrelated leading dates.
            fragment = line[match.end():].lstrip(' :–—-')
            if not _dates(fragment) and idx + 1 < len(lines):
                fragment = lines[idx + 1]  # common Excel: header and date in next cell
            try:
                chosen = _pick_from_line(fragment)
            except ReviewNeeded:
                raise
            if chosen:
                candidates.append((priority, chosen[0], chosen[1], f'{line[:140]}'))
            break
    if not candidates:
        label = custom_label.strip() or 'statement/reporting period'
        raise ReviewNeeded(f'No unambiguous {label} date found inside document')
    highest = max(x[0] for x in candidates)
    best = [x for x in candidates if x[0] == highest]
    periods = {(x[1].year, x[1].month) for x in best}
    if len(periods) != 1:
        raise ReviewNeeded('Multiple conflicting reporting periods found; review required')
    # A dated line for the *same* reporting month can supplement a month-only
    # period label only if it is an explicit period-ending/statement-date label.
    # Do not use Generated, Payment Due, File Modified or transaction dates.
    dated = {(x[1].year, x[1].month, x[1].day) for x in best if x[2]}
    if len(dated) > 1:
        raise ReviewNeeded('Conflicting exact reporting dates found; review required')
    _, value, explicit_day, snippet = best[0]
    if dated:
        y, m, day = next(iter(dated))
        value, explicit_day = date(y, m, day), True
    elif not custom_label.strip():
        # Statement date may provide the closing day if a month-only period is
        # present, but only when the labeled day falls in that reporting month.
        alternatives = {(x[1].year, x[1].month, x[1].day) for x in candidates
                        if x[0] == 2 and x[2] and (x[1].year, x[1].month) == (value.year, value.month)}
        if len(alternatives) == 1:
            y, m, day = next(iter(alternatives))
            value, explicit_day = date(y, m, day), True
        elif len(alternatives) > 1:
            raise ReviewNeeded('Multiple different statement dates found; review exact date')
    return PeriodChoice(value.year, value.month, snippet, value.day if explicit_day else None)


def year_folder(period: PeriodChoice, start: int) -> str:
    if start == 1:
        return str(period.year)
    first = period.year if period.month >= start else period.year - 1
    return f'{first}-{first + 1}'


def _month_folder_info(name: str):
    m = re.fullmatch(r'(0[1-9]|1[0-2])[-](\w+)', name)
    if not m:
        return None
    month = int(m.group(1))
    part = m.group(2)
    if part.casefold() not in MONTH_NAMES or MONTH_NAMES[part.casefold()] != month:
        return None
    typ = 'long' if len(part) > 3 else 'short'
    case = 'upper' if part.isupper() else 'lower' if part.islower() else 'title'
    return month, typ, case


def _existing_styles(year_path: Path) -> tuple[set[tuple[str, str]], dict[int, list[str]]]:
    styles = set()
    by_month = {}
    if year_path.is_dir():
        for child in year_path.iterdir():
            if not child.is_dir():
                continue
            details = _month_folder_info(child.name)
            if details:
                month, typ, casing = details
                by_month.setdefault(month, []).append(child.name)
                styles.add((typ, casing))
    return styles, by_month


def select_month_folder(base: Path, year_name: str, month: int, default_style: str = '##-MMM') -> str:
    """Reuse exact existing month, else copy established casing/style.

    For an uncreated year, look at other year folders for the same client/path.
    Mixed conventions are REVIEW rather than arbitrarily choosing one.
    """
    if default_style not in {'##-MMM', '##-month'}:
        raise ValueError('Default month style must be ##-MMM or ##-month')
    current = base / year_name
    styles, found = _existing_styles(current)
    matching = found.get(month, [])
    if len(matching) > 1:
        raise ReviewNeeded(f'Multiple month folders exist for {month:02d} under {year_name}: {matching}')
    if matching:
        return matching[0]
    if not styles and base.is_dir():
        # Copy the style from existing calendar/fiscal years for the same pathway.
        for sibling in base.iterdir():
            if not sibling.is_dir() or sibling.name == year_name:
                continue
            if re.fullmatch(r'(?:19|20)\d{2}(?:-(?:19|20)\d{2})?', sibling.name):
                sibling_styles, _ = _existing_styles(sibling)
                styles.update(sibling_styles)
    if len(styles) > 1:
        raise ReviewNeeded(f'Inconsistent month folder conventions in {base}; review required')
    typ, casing = next(iter(styles)) if styles else ('short', 'title') if default_style == '##-MMM' else ('long', 'title')
    val = calendar.month_abbr[month] if typ == 'short' else calendar.month_name[month]
    val = val.upper() if casing == 'upper' else val.lower() if casing == 'lower' else val
    return f'{month:02d}-{val}'


# Document-type specific date policies. Document Type is assigned by SorterTbl.

LETTER_DATE_LABEL = re.compile(r'(?i)\b(?:letter\s+date|issue\s+date|date\s+issued|dated|date)\s*[:#-]?\s*')
CREDIT_RANGE_LABEL = re.compile(r'(?i)\b(?:statement\s+period|billing\s+period|billing\s+cycle|period\s+covered|billing\s+dates)\b\s*[:#-]?\s*')


def extract_letter_date(raw_text: str) -> PeriodChoice:
    """A transfer letter has a dated event, rather than a statement period.

    Only accept a full labeled date; generic dates elsewhere are not sufficient.
    """
    dates = set()
    evidences = []
    for line in raw_text.splitlines():
        m = LETTER_DATE_LABEL.search(line)
        if not m:
            continue
        values = [d for d, _, _, explicit in _dates(line[m.end():]) if explicit]
        # One date per labeled line, never multiple contradictory dates.
        if len({v.isoformat() for v in values}) > 1:
            raise ReviewNeeded('Transfer letter contains conflicting dates on a labeled line')
        if values:
            dates.add(values[0])
            evidences.append(line.strip()[:140])
    if len(dates) != 1:
        raise ReviewNeeded('Transfer letter needs one unambiguous labeled issue/letter date')
    value = next(iter(dates))
    return PeriodChoice(value.year, value.month, 'LETTER DATE: ' + evidences[0],
                        value.day, date_for_filename=value)


def extract_cc_period(raw_text: str) -> PeriodChoice:
    """Month containing most days of explicit full billing date range, inclusive.

    Keep billing closing date for renaming; hold ties/missing boundaries.
    """
    ranges = set()
    for line in raw_text.splitlines():
        m = CREDIT_RANGE_LABEL.search(line)
        if not m:
            continue
        found = [(d, explicit) for d, _, _, explicit in _dates(line[m.end():])]
        if len(found) != 2 or not all(explicit for _, explicit in found):
            continue
        start, finish = found[0][0], found[1][0]
        if finish < start or (finish - start).days > 65:
            raise ReviewNeeded('Credit card billing period range is reversed or unusually long')
        ranges.add((start, finish))
    if len(ranges) != 1:
        raise ReviewNeeded('CC Statement needs one explicit full billing period start/end range')
    start, finish = next(iter(ranges))
    count = {}
    d = start
    while d <= finish:
        key = (d.year, d.month)
        count[key] = count.get(key, 0) + 1
        d += timedelta(days=1)
    most = max(count.values())
    winners = [key for key, days in count.items() if days == most]
    if len(winners) != 1:
        raise ReviewNeeded('CC Statement billing period is split evenly between months')
    year, month = winners[0]
    return PeriodChoice(year, month, f'CC BILLING PERIOD: {start.isoformat()} through {finish.isoformat()}, '
                       f'{most} days in {year:04d}-{month:02d}', finish.day,
                       date_for_filename=finish)


def extract_document_period(raw_text: str, document_type: str,
                            custom_label: str = '') -> PeriodChoice:
    category = re.sub(r'\s+', ' ', document_type.strip().casefold())
    if category in {'cc statement', 'credit card statement', 'credit card statements', 'cc statements'}:
        return extract_cc_period(raw_text)
    if category in {'transfer letter', 'transfer letters', 'schwab letter'}:
        return extract_letter_date(raw_text)
    return extract_period(raw_text, custom_label)
