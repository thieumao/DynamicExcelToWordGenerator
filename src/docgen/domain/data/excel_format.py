"""Numbers shown the way Excel shows them.

A cell's value is a plain number (``4.760000000000001``, ``2134.949``); what the user sees in
Excel comes from the cell's number format (``0.00`` -> ``4,76``; ``#,##0.000`` -> ``2.134,949``).
Documents must show the same text, so numbers read from formatted cells carry their format
(:class:`ExcelFloat` / :class:`ExcelInt`) and are written with :func:`format_excel_number`.

Supported: digit placeholders ``0 # ?``, decimals, thousands grouping (``#,##0``), scaling by
trailing commas, percent, literal text (``"m"``, ``\\-``), padding/fill (``_x``, ``*x``, ignored),
colours and locale tags, up to three sections (positive;negative;zero) and the text section.
Anything else (dates, fractions, scientific notation, conditions) returns ``None`` so callers
fall back to the default number text.
"""

from __future__ import annotations

import re
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from typing import Any

GENERAL = frozenset({"", "general", "@"})
_BRACKET = re.compile(r"\[[^\]]*\]")
_DATE_LETTERS = set("yYmMdDhHsS")


class ExcelFloat(float):
    """A float read from a cell with a number format (arithmetic returns plain floats)."""

    __slots__ = ("excel_format",)
    excel_format: str

    def __new__(cls, value: float, excel_format: str) -> ExcelFloat:
        obj = super().__new__(cls, value)
        obj.excel_format = excel_format
        return obj

    def __reduce__(self) -> tuple[Any, ...]:
        return (ExcelFloat, (float(self), self.excel_format))


class ExcelInt(int):
    """An integer read from a cell with a number format."""

    excel_format: str

    def __new__(cls, value: int, excel_format: str) -> ExcelInt:
        obj = super().__new__(cls, value)
        obj.excel_format = excel_format
        return obj

    def __reduce__(self) -> tuple[Any, ...]:
        return (ExcelInt, (int(self), self.excel_format))


def is_general(code: str | None) -> bool:
    return code is None or code.strip().lower() in GENERAL


def with_format(value: Any, code: str | None) -> Any:
    """Attach *code* to a number when it changes how the number is written."""
    if is_general(code) or isinstance(value, bool) or not isinstance(value, (int, float)):
        return value
    assert code is not None
    if isinstance(value, (ExcelFloat, ExcelInt)) and value.excel_format == code:
        return value
    if format_excel_number(value, code) is None:
        return value  # dates, fractions, …: keep the plain number
    if isinstance(value, int):
        return ExcelInt(value, code)
    return ExcelFloat(value, code)


def excel_format_of(value: Any) -> str | None:
    return getattr(value, "excel_format", None) if isinstance(value, (ExcelFloat, ExcelInt)) else None


def _split_sections(code: str) -> list[str]:
    sections: list[str] = []
    current: list[str] = []
    quoted = escaped = False
    for ch in code:
        if escaped:
            current.append(ch)
            escaped = False
        elif ch == "\\":
            current.append(ch)
            escaped = True
        elif ch == '"':
            current.append(ch)
            quoted = not quoted
        elif ch == ";" and not quoted:
            sections.append("".join(current))
            current = []
        else:
            current.append(ch)
    sections.append("".join(current))
    return sections


def _tokens(section: str) -> list[tuple[str, str]] | None:
    """('lit', text) and ('num', placeholder chars) tokens; None when unsupported."""
    out: list[tuple[str, str]] = []
    i, n = 0, len(section)
    while i < n:
        ch = section[i]
        if ch == '"':
            end = section.find('"', i + 1)
            if end < 0:
                return None
            out.append(("lit", section[i + 1 : end]))
            i = end + 1
        elif ch == "\\":
            if i + 1 < n:
                out.append(("lit", section[i + 1]))
            i += 2
        elif ch in "_*":
            i += 2  # padding to the width of a character / fill: not meaningful in Word
        elif ch == "[":
            end = section.find("]", i)
            if end < 0:
                return None
            tag = section[i + 1 : end]
            if tag[:1] in "<>=":
                return None  # conditional sections
            if tag.startswith("$") and "-" in tag:
                symbol = tag[1 : tag.index("-")]
                if symbol:
                    out.append(("lit", symbol))
            elif tag.startswith("$"):
                out.append(("lit", tag[1:]))
            i = end + 1
        elif ch in "0#?.,":
            j = i
            while j < n and section[j] in "0#?.,":
                j += 1
            out.append(("num", section[i:j]))
            i = j
        elif ch == "%":
            out.append(("pct", "%"))
            i += 1
        elif ch in "eE" and i + 1 < n and section[i + 1] in "+-":
            return None  # scientific notation
        elif ch == "/" or ch in _DATE_LETTERS:
            return None  # fractions, dates and times
        elif ch == "@":
            out.append(("text", "@"))
            i += 1
        else:
            out.append(("lit", ch))
            i += 1
    return out


def _group(digits: str, sep: str) -> str:
    parts = []
    while len(digits) > 3:
        parts.append(digits[-3:])
        digits = digits[:-3]
    parts.append(digits)
    return sep.join(reversed(parts))


def _format_section(
    value: Decimal, tokens: list[tuple[str, str]], decimal_sep: str, thousands_sep: str
) -> str | None:
    nums = [t for kind, t in tokens if kind == "num"]
    if not nums:
        # no digits at all ('"-"' for zero, plain text): the literal text only
        return "".join(t for kind, t in tokens if kind == "lit")
    placeholder = "".join(nums)
    if placeholder.count(".") > 1:
        return None
    int_part, _, dec_part = placeholder.partition(".")
    # trailing commas after the last integer digit scale by 1000 each
    scale = 0
    stripped = int_part.rstrip(",")
    if not dec_part:
        scale = len(int_part) - len(stripped)
    grouping = "," in stripped.strip(",")
    min_int = stripped.count("0")
    dec_digits = [ch for ch in dec_part if ch in "0#?"]
    max_dec = len(dec_digits)
    min_dec = max((i + 1 for i, ch in enumerate(dec_digits) if ch == "0"), default=0)
    if any(kind == "pct" for kind, _ in tokens):
        value = value * 100
    if scale:
        value = value / (Decimal(1000) ** scale)
    rounded = value.quantize(Decimal(1).scaleb(-max_dec), rounding=ROUND_HALF_UP)
    text = f"{abs(rounded):.{max_dec}f}"
    whole, _, frac = text.partition(".")
    if max_dec > min_dec:
        frac = frac.rstrip("0")
        frac = frac + "0" * max(0, min_dec - len(frac))
    if whole == "0" and min_int == 0:
        whole = ""
    whole = whole.rjust(min_int, "0")
    if grouping and whole:
        whole = _group(whole, thousands_sep)
    number = whole + (decimal_sep + frac if dec_part or frac else "")
    if dec_part and not frac and max_dec > 0 and min_dec == 0:
        number = whole + decimal_sep  # Excel shows '12.' for '#.##'
    # place the number at the first 'num' token, literals around it
    out: list[str] = []
    placed = False
    for kind, t in tokens:
        if kind == "num":
            if not placed:
                out.append(number)
                placed = True
        elif kind in ("lit", "pct"):
            out.append(t)
    return "".join(out)


def format_excel_number(
    value: Any, code: str | None, decimal_sep: str = ",", thousands_sep: str = "."
) -> str | None:
    """*value* written with the Excel number format *code*, or None when not supported."""
    if is_general(code) or isinstance(value, bool) or not isinstance(value, (int, float, Decimal)):
        return None
    assert code is not None
    try:
        number = value if isinstance(value, Decimal) else Decimal(repr(float(value)))
    except (InvalidOperation, ValueError):
        return None
    if not number.is_finite():
        return None
    sections = _split_sections(code)
    if len(sections) > 4:
        return None
    if number < 0 and len(sections) >= 2:
        section, explicit_sign = sections[1], True
    elif number == 0 and len(sections) >= 3:
        section, explicit_sign = sections[2], True
    else:
        section, explicit_sign = sections[0], False
    tokens = _tokens(section)
    if tokens is None:
        return None
    if any(kind == "text" for kind, _ in tokens):
        return None
    text = _format_section(number.copy_abs(), tokens, decimal_sep, thousands_sep)
    if text is None:
        return None
    if number < 0 and not explicit_sign:
        # one-section formats: Excel puts the minus sign in front (only if the result is not zero)
        if any(ch.isdigit() and ch != "0" for ch in text):
            text = "-" + text
    return text.strip() if text.strip() else text
