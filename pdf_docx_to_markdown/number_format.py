"""Show spreadsheet values the way their number format does, with English names and separators."""

from __future__ import annotations

import operator
import re
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from decimal import ROUND_HALF_UP, Decimal
from fractions import Fraction
from functools import lru_cache
from typing import Any

_TOKENS = re.compile(
    r"""
    "(?P<quoted>[^"]*)"? | \\(?P<escaped>.) | _(?P<space>.) | \*(?P<fill>.)
    | \[(?P<bracket>[^\]]*)\]
    | (?P<general>General) | (?P<ampm>AM/PM|A/P) | (?P<exponent>E[+-])
    | (?P<date>y+|m+|d+|h+|s+) | (?P<digit>[0\#?]) | (?P<section>;) | (?P<other>.)
    """,
    re.VERBOSE | re.IGNORECASE | re.DOTALL,
)
_FRACTION = re.compile(r"([#0?]+\s+)?([#0?]+)\s*/\s*([#0?]+|[1-9]\d*)")
_CONDITION = re.compile(r"(<=|>=|<>|<|>|=)\s*(-?[\d.]+)$")
_COMPARE = {
    "<": operator.lt, "<=": operator.le, ">": operator.gt,
    ">=": operator.ge, "=": operator.eq, "<>": operator.ne,
}

# Excel shows these built-in formats in the date order of the computer, which the file does not say.
_SYSTEM_DATES = {"mm-dd-yy": "yyyy-mm-dd", "m/d/yy h:mm": "yyyy-mm-dd h:mm"}

_DAY_ZERO = datetime(1899, 12, 30)


@dataclass
class _Section:
    """One part of a number format, such as the one for negative numbers."""

    tokens: list[tuple[str, str]] = field(default_factory=list)
    condition: tuple[str, float] | None = None

    def has(self, kind: str) -> bool:
        return any(token[0] == kind for token in self.tokens)


@lru_cache(maxsize=1024)
def _parse_format(code: str) -> list[_Section]:
    sections = [_Section()]
    for match in _TOKENS.finditer(code):
        kind = str(match.lastgroup)
        text = match[kind]
        tokens = sections[-1].tokens
        if kind == "section":
            sections.append(_Section())
        elif kind in ("quoted", "escaped"):
            tokens.append(("literal", text))
        elif kind == "bracket":
            condition = _CONDITION.match(text)
            if condition:
                sections[-1].condition = (condition[1], float(condition[2]))
            elif text.startswith("$"):  # [$€-407] is a currency symbol and a language
                tokens.append(("literal", text[1:].split("-")[0]))
            elif re.fullmatch(r"h+|m+|s+", text, re.IGNORECASE):
                tokens.append(("elapsed", text.lower()))
        elif kind == "other":
            special = {".": "point", ",": "comma", "%": "percent", "@": "text"}
            tokens.append((special.get(text, "literal"), text))
        elif kind == "date":
            tokens.append((kind, text))
        elif kind not in ("space", "fill"):
            tokens.append((kind, text))
    return sections


def format_value(value: Any, code: str) -> str:
    """Return a cell value as text."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value).upper()
    sections = _parse_format(_SYSTEM_DATES.get(code, code))
    if isinstance(value, str):
        return _format_text(value, sections)
    if isinstance(value, (date, time, timedelta)):
        return _format_date(value, sections[0])
    if isinstance(value, (int, float)):
        # A format may hide a number; a converted document should not.
        return _format_number(value, sections).strip() or ("" if value == 0 else _general(value))
    return str(value)


def _format_text(value: str, sections: list[_Section]) -> str:
    section = sections[3] if len(sections) > 3 else sections[-1]
    if not section.has("text"):
        return value
    return "".join(value if kind == "text" else text for kind, text in section.tokens)


def _general(value: float) -> str:
    if isinstance(value, int) or (value.is_integer() and abs(value) < 1e15):
        return str(int(value))
    if 1e-4 <= abs(value) < 1e15:
        return f"{Decimal(f'{round(value, 9):.15g}'):f}"
    return f"{value:.6G}"


def _format_number(value: float, sections: list[_Section]) -> str:
    section, sign = _number_section(value, sections)
    if section is None:
        return _general(value)
    text = _format_section(abs(value), section)
    # A number that is shown as zero, or not at all, has no sign.
    return sign + text if re.search("[1-9]", text) else text


def _format_section(value: float, section: _Section) -> str:
    code = "".join(text if kind != "literal" or text in " /123456789" else "" for kind, text in section.tokens)
    fraction = _FRACTION.search(code)
    if fraction:
        return _format_fraction(value, fraction)
    if section.has("general") or section.has("text"):
        number = _general(value)
        return "".join(
            number if kind in ("general", "text") else text for kind, text in section.tokens
        )
    if section.has("exponent"):
        return _format_exponent(value, section.tokens)
    return _format_digits(value, section.tokens)


def _number_section(value: float, sections: list[_Section]) -> tuple[_Section | None, str]:
    """Choose the section for a number, and the sign that the section does not show itself."""
    minus = "-" if value < 0 else ""
    sections = sections[:3]
    if any(section.condition for section in sections):
        for section in sections:
            if section.condition is None:
                return section, minus
            compare, limit = section.condition
            if _COMPARE[compare](value, limit):
                return section, minus
        return None, ""
    if value < 0 and len(sections) > 1:
        return sections[1], ""
    if value == 0 and len(sections) > 2:
        return sections[2], ""
    return sections[0], minus


def _format_digits(value: float, tokens: list[tuple[str, str]]) -> str:
    kinds = [kind for kind, _ in tokens]
    point = kinds.index("point") if "point" in kinds else len(tokens)
    whole = [i for i, kind in enumerate(kinds[:point]) if kind == "digit"]
    decimals = [i for i, kind in enumerate(kinds) if kind == "digit" and i > point]
    if not whole and not decimals:
        return "".join(text for _, text in tokens)

    commas = [i for i, kind in enumerate(kinds) if kind == "comma"]
    grouped = any(whole and whole[0] < i < whole[-1] for i in commas)
    last = (decimals or whole)[-1]
    thousands = sum(1 for i in commas if i > last or (whole and whole[-1] < i < point))
    exact = Decimal(f"{value:.15g}" if isinstance(value, float) else value)
    exact = exact.scaleb(2 * kinds.count("percent") - 3 * thousands)
    number = f"{_round(exact, len(decimals)):f}"
    integer, _, rest = number.partition(".")

    placeholders = "".join(tokens[i][1] for i in whole)
    zeros = len(placeholders) - placeholders.index("0") if "0" in placeholders else 0
    integer = integer.lstrip("0").zfill(zeros)
    shown: dict[int, str] = {}
    if grouped:
        shown[whole[0]] = re.sub(r"(?<=\d)(?=(\d{3})+$)", ",", integer)
    elif whole:
        # Formats such as 000-00-0000 put text between the digits; the first place takes the rest.
        for i in reversed(whole[1:]):
            integer, shown[i] = integer[:-1], integer[-1:]
        shown[whole[0]] = integer
    while decimals and tokens[decimals[-1]][1] != "0" and rest.endswith("0"):
        decimals.pop()
        rest = rest[:-1]
    shown.update(zip(decimals, rest))
    if not whole:
        shown[point] = f"{integer}."
    elif rest:
        shown[point] = "."
    hidden = ("digit", "point", "comma")
    return "".join(shown.get(i, "" if kind in hidden else text) for i, (kind, text) in enumerate(tokens))


def _round(value: Decimal, places: int) -> Decimal:
    if value.adjusted() > 25 - places:
        return value
    return value.quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)


def _format_exponent(value: float, tokens: list[tuple[str, str]]) -> str:
    kinds = [kind for kind, _ in tokens]
    mark = kinds.index("exponent")
    places = kinds[kinds.index("point") : mark].count("digit") if "point" in kinds[:mark] else 0
    exact = Decimal(f"{value:.15g}")
    # With several digits before the point, the exponent is a multiple of their number.
    step = max(kinds[: kinds.index("point") if places else mark].count("digit"), 1)
    exponent = exact.adjusted() // step * step if exact else 0
    mantissa = _round(exact.scaleb(-exponent), places)
    if mantissa.adjusted() >= step:
        exponent += step
        mantissa = _round(mantissa.scaleb(-step), places)
    sign = "-" if exponent < 0 else "+" if tokens[mark][1].endswith("+") else ""
    return f"{mantissa:f}E{sign}{str(abs(exponent)).zfill(kinds[mark:].count('digit'))}"


def _format_fraction(value: float, match: re.Match[str]) -> str:
    whole = int(value) if match[1] else 0
    rest = value - whole
    if match[3].strip("0#?"):
        denominator = int(match[3])
        numerator = int(rest * denominator + 0.5)
    else:
        fraction = Fraction(rest).limit_denominator(10 ** len(match[3]) - 1)
        numerator, denominator = fraction.numerator, fraction.denominator
    if match[1] and numerator == denominator:
        whole, numerator = whole + 1, 0
    if not numerator:
        return str(whole)
    return f"{whole or ''} {numerator}/{denominator}".strip()


def _format_date(value: date | time | timedelta, section: _Section) -> str:
    elapsed = value if isinstance(value, timedelta) else None
    if isinstance(value, timedelta):
        moment = _DAY_ZERO + abs(value)
    elif isinstance(value, time):
        moment = datetime.combine(_DAY_ZERO, value)
    elif isinstance(value, datetime):
        moment = value
    else:
        moment = datetime.combine(value, time())
    if not section.has("date") and not section.has("elapsed"):
        if isinstance(value, datetime) and value.time() == time():
            return value.date().isoformat()
        return str(value)

    tokens = section.tokens
    units = [(i, text.lower()) for i, (kind, text) in enumerate(tokens) if kind in ("date", "elapsed")]
    minutes = {
        i for number, (i, text) in enumerate(units)
        if text in ("m", "mm") and (
            (number and units[number - 1][1][0] == "h")
            or (number + 1 < len(units) and units[number + 1][1][0] == "s")
        )
    }
    seconds = [i for i, text in units if text[0] == "s"]
    parts_of_second = {
        i for i, (kind, _) in enumerate(tokens) if kind == "digit" and seconds and i > seconds[0]
    }
    moment += timedelta(microseconds=5 * 10 ** max(5 - len(parts_of_second), 0))
    fraction = f"{moment.microsecond:06d}"
    total = int((moment - _DAY_ZERO).total_seconds())

    parts = ["-" if elapsed is not None and elapsed < timedelta() else ""]
    for i, (kind, text) in enumerate(tokens):
        if kind == "elapsed":
            size = {"h": 3600, "m": 60, "s": 1}[text[0]]
            parts.append(str(total // size).zfill(len(text)))
        elif kind == "date":
            parts.append(_date_part(moment, text.lower(), i in minutes, section.has("ampm")))
        elif kind == "ampm":
            half = "AM" if moment.hour < 12 else "PM"
            parts.append(half if len(text) > 3 else half[0])
        elif i in parts_of_second:
            parts.append(fraction[:1])
            fraction = fraction[1:]
        elif kind not in ("digit", "text"):
            parts.append(text)
    return "".join(parts).strip()


_MONTHS = (
    "January", "February", "March", "April", "May", "June", "July",
    "August", "September", "October", "November", "December",
)
_DAYS = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")


def _date_part(moment: datetime, text: str, minutes: bool, half_day: bool) -> str:
    unit, length = text[0], len(text)
    if unit == "y":
        return f"{moment.year:04d}" if length > 2 else f"{moment.year % 100:02d}"
    if unit == "m" and not minutes:
        name = _MONTHS[moment.month - 1]
        names = {3: name[:3], 5: name[0]}
        return str(moment.month).zfill(length) if length < 3 else names.get(length, name)
    if unit == "d" and length > 2:
        name = _DAYS[moment.weekday()]
        return name[:3] if length == 3 else name
    hour = (moment.hour % 12 or 12) if half_day else moment.hour
    number = {"m": moment.minute, "d": moment.day, "h": hour, "s": moment.second}[unit]
    return str(number).zfill(min(length, 2))
