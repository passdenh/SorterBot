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
from datetime import date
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

    @property
    def iso(self) -> str:
        return f'{self.year:04d}-{self.month:02d}'

    @property
    def naming_date(self) -> str:
        if self.day is None:
            raise ReviewNeeded('Exact statement/period-ending day not found; verify full date in Correct Destination')
        return f'{self.month}.{self.day}.{self.year:04d}'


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
