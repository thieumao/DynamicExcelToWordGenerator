"""Quick start for non-IT users: an Excel file and Word files become a ready profile.

The user never sees sheets ids, field paths or profile options. This module

1. reads the workbook and guesses each sheet's role: the *list* (one row = one set of documents),
   *general information* entered once (label | value, e.g. the project details), *lookup* tables
   whose codes appear in the list (e.g. 'Mã giám sát' -> sheet 'Nhân sự'), or unused;
2. offers every usable value in plain words ("Tên công việc", "Ngày nghiệm thu (ngày … tháng …
   năm …)", "Mã giám sát ▸ Họ và tên"), with an example from the first row;
3. finds what to fill in each Word file (``<<…>>`` markers, mail-merge fields, blanks after
   labels, content controls, form fields) and suggests a value for each by name;
4. builds the profile from the user's choices.

Suggestions are only suggestions: the user confirms them in the wizard, and anything left
unmatched stays as it is in the Word file.
"""

from __future__ import annotations

import datetime as dt
import difflib
import io
import re
import zipfile
from collections.abc import Iterable, Mapping, Sequence, Set
from dataclasses import dataclass, field
from decimal import Decimal
from itertools import islice
from pathlib import Path
from typing import Any

from lxml import etree

from docgen.application.workbook import suggest_identifier
from docgen.domain.data import values as V
from docgen.domain.data.excel_format import excel_format_of, format_excel_number, with_format
from docgen.domain.mapping.engine import aggregate_values
from docgen.domain.mapping.transforms import DEFAULT_REGISTRY, TransformContext, TransformError
from docgen.domain.profile.models import MarkerConfig, MarkerStyle, Profile
from docgen.infrastructure.excel.header_detect import detect_header_row
from docgen.infrastructure.excel.sources import XlsxSource, column_letter, open_workbook
from docgen.infrastructure.word.charts import find_charts
from docgen.infrastructure.word.inspector import compile_template
from docgen.infrastructure.word.repeat import strip_merge_suffix
from docgen.infrastructure.word.spots import SpotOptions, process_spots

ROLE_LIST = "list"
ROLE_INFO = "info"
ROLE_LOOKUP = "lookup"
ROLE_CHILD = "child"
ROLE_IGNORE = "ignore"

PRIMARY_ID = "ds"
MAX_ROWS = 5000
_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_TEXT_PART = re.compile(r"^word/(document|header\d*|footer\d*)\.xml$")
_MARKER = re.compile(r"<<\s*((?:[^<>\n]|>(?!>)){1,80}?)\s*>>")  # '<<Thép D>18 (kg)>>' too
_STOP = {"va", "cua", "la", "cac", "nhung"}
_GENERIC = {"ngay", "thang", "nam", "gio", "phut", "so", "tai", "ten", "ong", "ba", "ongba", "ky", "noi"}
_CTX = TransformContext()
_IMAGE_FILE = re.compile(r"\.(png|jpe?g|gif|bmp)$", re.IGNORECASE)
_CODE_LIKE = re.compile(r"^(?=.*\d)[A-Z0-9][A-Z0-9\-./_]*$")
_TIME_LIKE = re.compile(r"^\d{1,2}:\d{2}(:\d{2})?$")
_STRING = re.compile(r'"(?:[^"]|"")*"')
_REF = re.compile(
    r"(?<![\w.$'])(?:(?:'((?:[^']|'')+)'|([^\W\d][\w.]*))!)?\$?([A-Z]{1,3})\$?(\d{1,7})(?![\w(])"
)
_SEQUENCE_HEADERS = {"stt", "tt", "no", "so tt", "so thu tu"}
_HEADING = re.compile(r"^(\d+(\.\d+)*[.)]|[a-zđ][.)]|[IVX]+[.)]|[-–+•*])\s*", re.IGNORECASE)
PRINT_LAYOUT_MERGES = 10
"""Sheets with this many merged ranges besides their 'Label: value' lines are print pages."""
MIN_MIXED_INFO = 3
"""A sheet that also holds other things needs this many 'Label: value' lines to count as
general information."""
_TEXT_KINDS = ("text", "date", "time")


# --------------------------------------------------------------- workbook
@dataclass(slots=True)
class SheetPlan:
    """A sheet of the workbook and the role it plays."""

    name: str
    role: str
    header_row: int | None
    headers: list[str] = field(default_factory=list)
    rows: list[tuple[Any, ...]] = field(default_factory=list)
    """Data rows below the header (table sheets)."""
    info: dict[str, Any] = field(default_factory=dict)
    """label -> value (general information sheets)."""
    links: list[tuple[int, int]] = field(default_factory=list)
    """Lookup sheets: (column of the list, key column of this sheet)."""
    hidden: bool = False
    raw_headers: list[str] = field(default_factory=list)
    """Header text as in Excel; ``headers`` are the names shown to the user, which add the
    group of two-level headers ('Xe 1 ▸ BIỂN SỐ') and keep repeated headers apart."""
    info_cells: dict[str, tuple[int, int]] = field(default_factory=dict)
    """label -> (excel row, 0-based column) of its value."""
    per_row: list[str] = field(default_factory=list)
    """Labels left out: formulas computed for the row currently selected in Excel only."""
    all_info: dict[str, tuple[Any, tuple[int, int]]] = field(default_factory=dict)
    """Every 'label | value' line found (before leaving out per-row values)."""
    info_specs: dict[str, dict[str, Any]] = field(default_factory=dict)
    """label -> how the engine finds it when it is not a plain 'label | value' line (signers listed
    as 'name | role' below a title: header = the role, section = the title, value_side = left)."""
    mixed: bool = False
    """The 'label | value' lines are only part of the sheet (other tables around them)."""
    quality: float = 1.0
    """How much the header row looks like real column titles (0..1)."""
    cross_ratio: float = 0.0
    """Share of filled cells that are formulas reading other sheets (print layouts)."""
    merged: int = 0
    """Number of merged cell ranges (pages laid out for printing have many)."""

    @property
    def row_count(self) -> int:
        return len(self.rows)


@dataclass(slots=True)
class QuickAnalysis:
    path: Path
    sheets: list[SheetPlan]
    formulas: dict[str, dict[tuple[int, int], str]] = field(default_factory=dict)
    """sheet -> {(excel row, 0-based column): formula} (xlsx only)."""

    @property
    def primary(self) -> SheetPlan | None:
        return next((s for s in self.sheets if s.role == ROLE_LIST), None)

    def set_role(self, sheet_name: str, role: str) -> None:
        """Change a sheet's role (there is only one list sheet); lookups are re-detected."""
        for sheet in self.sheets:
            if sheet.name == sheet_name:
                sheet.role = role
            elif role == ROLE_LIST and sheet.role == ROLE_LIST:
                sheet.role = ROLE_IGNORE
        _drop_per_row_values(self)
        _detect_links(self)


def _filled(row: Sequence[Any]) -> list[tuple[int, Any]]:
    return [(i, v) for i, v in enumerate(row) if not V.is_empty(v)]


def _key_value_pairs(
    rows: Sequence[Sequence[Any]], *, mixed: bool = True, table_row: int | None = None
) -> tuple[dict[str, Any], dict[str, tuple[int, int]]] | None:
    """label -> value (and the value's cell) when the sheet has 'label | value' lines, else None.

    Either the whole sheet is made of such lines, or – in sheets that also hold other tables –
    at least three lines have a label ending with ':' ('Dự án:', 'Gói thầu:').
    """
    lines = [(r, f) for r, f in ((i + 1, _filled(row)) for i, row in enumerate(rows)) if f]
    pairs: dict[str, Any] = {}
    cells: dict[str, tuple[int, int]] = {}
    shaped = 0
    for excel_row, filled in lines:
        if isinstance(filled[0][1], str) and 2 <= len(filled) <= 3:
            shaped += 1
            label = filled[0][1].strip().rstrip(":：").strip()
            if label and label not in pairs:
                pairs[label] = filled[1][1]
                cells[label] = (excel_row, filled[1][0])
    if shaped >= 2 and shaped >= 0.6 * len(lines) and max(len(f) for _, f in lines) <= 4:
        return pairs, cells
    if not mixed:
        return None
    pairs, cells = {}, {}
    for excel_row, filled in lines:
        if table_row is not None and excel_row >= table_row:
            break  # 'Cát vàng: | kg | 803' inside a table is a table line, not general information
        first = filled[0][1]
        if (
            isinstance(first, str)
            and first.strip().endswith((":", "："))
            and len(filled) >= 2
            and not _HEADING.match(first.strip())
        ):
            label = first.strip().rstrip(":：").strip()
            if label and label not in pairs:
                pairs[label] = filled[1][1]
                cells[label] = (excel_row, filled[1][0])
    return (pairs, cells) if len(pairs) >= MIN_MIXED_INFO else None


def _is_title(text: Any) -> bool:
    """'ĐẠI DIỆN TƯ VẤN GIÁM SÁT': a block title in capitals."""
    if not isinstance(text, str):
        return False
    stripped = text.strip()
    letters = [ch for ch in stripped if ch.isalpha()]
    return (
        len(stripped.split()) >= 2
        and len(stripped) <= 80
        and not stripped.endswith((":", "："))
        and bool(letters)
        and all(ch.isupper() for ch in letters)
    )


def _signer_blocks(
    rows: Sequence[Sequence[Any]], table_row: int | None = None
) -> list[tuple[str, Any, tuple[int, int], dict[str, Any]]]:
    """People listed below a title, one 'name | role' line each::

        ĐẠI DIỆN TƯ VẤN GIÁM SÁT   | Công ty … (the company, right of the title)
          Trần Đức Thuận           | Tư vấn giám sát viên
        ĐẠI DIỆN NHÀ THẦU THI CÔNG | Liên danh …
          Bùi Ngọc Hoàn            | Cán bộ kỹ thuật

    Returns (label, value, value cell, how to find it) for the company of each title, the name of
    each role ('ĐẠI DIỆN TƯ VẤN GIÁM SÁT ▸ Tư vấn giám sát viên') and the role itself. The role
    and the title – texts that stay the same from one project to another – are what the engine
    looks for, so names can change and lines can be inserted.
    """
    out: list[tuple[str, Any, tuple[int, int], dict[str, Any]]] = []
    section: str | None = None
    title_entry: tuple[str, Any, tuple[int, int], dict[str, Any]] | None = None
    members = 0
    counts: dict[str, int] = {}
    for index, row in enumerate(rows):
        excel_row = index + 1
        if table_row is not None and excel_row >= table_row:
            break
        filled = _filled(row)
        if not filled:
            section = None
            continue
        first = filled[0][1]
        if _is_title(first) and len(filled) <= 3:
            section, members, counts = str(first).strip(), 0, {}
            title_entry = (section, filled[1][1], (excel_row, filled[1][0]), {}) if len(filled) >= 2 else None
            continue
        if section is None:
            continue
        if (
            len(filled) == 2
            and all(isinstance(v, str) for _, v in filled)
            and not str(first).strip().endswith((":", "："))
            and not _is_title(filled[1][1])
        ):
            (name_col, name), (role_col, role) = filled
            role = str(role).strip()
            key = V.normalize_label(role)
            counts[key] = counts.get(key, 0) + 1
            n = counts[key]
            label = f"{section} ▸ {role}" + (f" ({n})" if n > 1 else "")
            spec: dict[str, Any] = {"header": role, "section": section}
            if n > 1:
                spec["occurrence"] = n
            if members == 0 and title_entry is not None:
                out.append(title_entry)
            members += 1
            out.append((label, name, (excel_row, name_col), {**spec, "value_side": "left"}))
            out.append((f"{label} – chức vụ", role, (excel_row, role_col), {**spec, "value_side": "label"}))
            continue
        section = None  # anything else ends the block
    return out


def _numbers(values: Sequence[Any]) -> list[float]:
    return [float(v) for v in values if isinstance(v, (int, float, Decimal)) and not isinstance(v, bool)]


def _is_sequence(values: list[Any]) -> bool:
    """1, 2, 3 … (an 'STT' column, maybe with a 'Tổng' line) – never a code to look up."""
    numbers = _numbers(values)
    if len(numbers) < 2 or len(numbers) < 0.8 * len(values):
        return False
    return [int(n) for n in numbers if n.is_integer()] == list(range(1, len(numbers) + 1))


def _data_like(cell: Any) -> bool:
    """A header cell that is really a value: a number, a date, a time or a code ('C10-T8T')."""
    if isinstance(cell, bool):
        return False
    if isinstance(cell, (int, float, Decimal, dt.date, dt.time)):
        return True
    text = str(cell).strip()
    return bool(_CODE_LIKE.match(text) or _TIME_LIKE.match(text))


def _header_quality(raw_header: Sequence[Any], labels: list[str], rows: Sequence[Sequence[Any]]) -> float:
    """1.0 for a row of real column titles; low when the 'header' is a row of data."""
    named = [i for i, label in enumerate(labels) if label]
    if len(named) < 2:
        return 0.0
    bad = 0
    for i in named:
        cell = raw_header[i] if i < len(raw_header) else None
        if _data_like(cell):
            bad += 1
        elif str(cell).strip() in {str(v).strip() for v in _column(rows[:50], i)}:
            bad += 1  # the same text again below: a value, not a title
    duplicates = len(named) - len({V.normalize_label(labels[i]) for i in named})
    return max(0.0, (len(named) - bad - duplicates) / len(named))


def name_headers(raw: Sequence[Sequence[Any]], header_row: int) -> tuple[list[str], list[str]]:
    """(Excel header texts, names shown to the user) for the header row *header_row* (1-based).

    * '- độ nhớt (s)' after 'Bentonite trước hạ lồng - tỷ trọng' becomes
      'Bentonite trước hạ lồng - độ nhớt (s)';
    * groups written in the row above ('Xe 1', 'Xe 2', …) prefix their columns:
      'Xe 1 ▸ BIỂN SỐ', 'Xe 2 ▸ BIỂN SỐ';
    * headers still repeated get ' (2)', ' (3)'.
    """
    raw_headers = ["" if V.is_empty(v) else str(v).strip() for v in raw[header_row - 1]]
    while raw_headers and not raw_headers[-1]:
        raw_headers.pop()
    labels = list(raw_headers)
    base: str | None = None
    for c, header in enumerate(labels):
        if not header:
            continue
        if header[0] in "-–" and base:
            labels[c] = f"{base} - {header.lstrip('-– ').strip()}"
        else:
            base = header.rsplit(" - ", 1)[0].strip() if " - " in header else header
    if header_row >= 2:
        above = raw[header_row - 2]
        marks = [(i, str(v).strip()) for i, v in enumerate(above) if i < len(labels) and not V.is_empty(v)]
        named = sum(1 for h in labels if h)
        if 2 <= len(marks) <= 0.6 * named and all(labels[i] for i, _ in marks):
            width: int | None = None
            for k, (start, group) in enumerate(marks):
                last = start + width if width else len(labels)
                end = marks[k + 1][0] if k + 1 < len(marks) else last
                for c in range(start, min(end, len(labels))):
                    if labels[c]:
                        labels[c] = f"{group} ▸ {labels[c]}"
                width = end - start
    seen: dict[str, int] = {}
    for c, label in enumerate(labels):
        if not label:
            continue
        key = V.normalize_label(label)
        seen[key] = seen.get(key, 0) + 1
        if seen[key] > 1:
            labels[c] = f"{label} ({seen[key]})"
    return raw_headers, labels


def _references(formula: str) -> list[tuple[str | None, int, int]]:
    """Cells a formula reads: (sheet name or None for its own sheet, excel row, 0-based column)."""
    text = _STRING.sub('""', formula)
    found = []
    for quoted, plain, col, row in _REF.findall(text):
        sheet = quoted.replace("''", "'") if quoted else (plain or None)
        index = 0
        for ch in col:
            index = index * 26 + ord(ch) - 64
        found.append((sheet, int(row), index - 1))
    return found


def _column(rows: Sequence[Sequence[Any]], index: int) -> list[Any]:
    return [r[index] for r in rows if index < len(r) and not V.is_empty(r[index])]


def _child_link(
    child: SheetPlan, parent: SheetPlan, *, skip: Set[int] = frozenset()
) -> tuple[int, int] | None:
    """(column of *parent*, column of *child*) when *child* holds several rows per row of the
    list: a column with the same title whose values are found in the list and repeat
    ('Tên cọc' in 'Nhật ký khoan'; 'Chiều dài cọc L (m)' in 'Bảng thép')."""
    for ci, header in enumerate(child.headers):
        if not header:
            continue
        values = _column(child.rows, ci)
        keys = [V.canonical_key(v, casefold=True) for v in values]
        if len(keys) < 2 or len(set(keys)) == len(keys):
            continue
        for pi, parent_header in enumerate(parent.headers):
            if pi in skip or not parent_header:
                continue
            if V.normalize_label(parent_header) != V.normalize_label(header):
                continue
            parent_keys = {V.canonical_key(v, casefold=True) for v in _column(parent.rows, pi)}
            shared = set(keys) & parent_keys
            # values found in the list (a rebar table may also hold pile types not used here),
            # covering most of the list's values (a status column such as 'Kết quả: Đạt' in two
            # lists is not a link)
            if (
                len(parent_keys) >= 2
                and len(shared) >= 0.6 * len(set(keys))
                and len(shared) >= 0.5 * len(parent_keys)
            ):
                return pi, ci
    return None


def _usable(sheet: SheetPlan, primary: SheetPlan) -> bool:
    """A table with real column titles that is not a print page."""
    return (
        sheet is not primary
        and not sheet.hidden
        and bool(sheet.rows)
        and sheet.quality >= 0.5
        and sheet.cross_ratio <= 0.3
    )


def _detect_links(analysis: QuickAnalysis) -> None:
    """Lookup tables found by a code of the list, then detail sheets (several rows per row)."""
    primary = analysis.primary
    for sheet in analysis.sheets:
        sheet.links = []
    if primary is None:
        return
    for sheet in analysis.sheets:
        if sheet.role == ROLE_CHILD:
            sheet.role = ROLE_IGNORE  # found again below
    taken: set[int] = set()
    codes: set[int] = set()
    candidates = [
        s for s in analysis.sheets if s.role in (ROLE_LOOKUP, ROLE_IGNORE, ROLE_INFO) and _usable(s, primary)
    ]
    for ci, header in enumerate(primary.headers):
        values = _column(primary.rows, ci)
        if not header or len(values) < min(2, len(primary.rows)) or _is_sequence(values):
            continue
        # numbers (lengths), dates and times only link through a column of the same name
        numeric = all(not isinstance(v, str) for v in values)
        wanted = {V.canonical_key(v, casefold=True) for v in values}
        best: tuple[float, SheetPlan, int] | None = None
        for sheet in candidates:
            for ki, key_header in enumerate(sheet.headers):
                keys = _column(sheet.rows, ki)
                if not key_header or not keys or _is_sequence(keys):
                    continue
                if V.normalize_label(key_header, accents=True) in _SEQUENCE_HEADERS:
                    continue
                if numeric and similarity(header, key_header) < 0.8:
                    continue
                key_set = {V.canonical_key(k, casefold=True) for k in keys}
                if len(key_set) < 0.9 * len(keys):
                    continue  # not unique: not a code column
                coverage = len(wanted & key_set) / len(wanted)
                if coverage >= 0.8 and (best is None or coverage > best[0]):
                    best = (coverage, sheet, ki)
        if best is not None and ci not in taken:
            taken.add(ci)
            if V.normalize_label(best[1].headers[best[2]]) != V.normalize_label(header):
                codes.add(ci)  # a code of something else ('Mã giám sát' -> 'Nhân sự'.'Mã')
            best[1].links.append((ci, best[2]))
            if best[1].role != ROLE_LOOKUP:
                best[1].role = ROLE_LOOKUP
    for sheet in analysis.sheets:
        if sheet.role == ROLE_LOOKUP and not sheet.links:
            sheet.role = ROLE_INFO if sheet.info else ROLE_IGNORE
    # detail sheets: through a column of the list that is not a code looked up elsewhere
    # ('Mã giám sát' in two lists is not a reason to make one the details of the other)
    for sheet in analysis.sheets:
        if sheet.role == ROLE_IGNORE and _usable(sheet, primary):
            link = _child_link(sheet, primary, skip=codes)
            if link is not None:
                sheet.role = ROLE_CHILD
                sheet.links = [link]


def analyze_workbook(path: Path, *, max_rows: int = MAX_ROWS) -> QuickAnalysis:
    source = open_workbook(path)
    sheets: list[SheetPlan] = []
    formulas: dict[str, dict[tuple[int, int], str]] = {}
    try:
        for info in source.sheets():
            raw = [tuple(r) for r in islice(source.iter_rows(info.name, 1, max_rows), max_rows)]
            width = max((len(r) for r in raw), default=0)
            if source.supports_formulas and width:
                formulas[info.name] = source.formula_cells(info.name, set(range(width)), 1, len(raw))
            detection = detect_header_row([list(r) for r in raw[:30]])
            headers: list[str] = []
            raw_headers: list[str] = []
            rows: list[tuple[Any, ...]] = []
            quality = 0.0
            if detection.row is not None:
                raw_headers, headers = name_headers(raw, detection.row)
                rows = [r for r in raw[detection.row :] if _filled(r)]
                quality = _header_quality(raw[detection.row - 1], headers, rows)
                columns = {i for i, h in enumerate(headers) if h}
                if rows and columns:
                    formats = source.number_formats(info.name, columns, detection.row + 1, len(raw))
                    if formats:
                        rows = [tuple(with_format(v, formats.get(i)) for i, v in enumerate(r)) for r in rows]
            table_row = detection.row if quality >= 0.5 else None
            found = _key_value_pairs(raw, table_row=table_row)
            pairs, cells = found or ({}, {})
            mixed = bool(pairs) and _key_value_pairs(raw, mixed=False) is None
            specs: dict[str, dict[str, Any]] = {}
            blocks = _signer_blocks(raw, table_row) if pairs else []
            if blocks:
                block_rows = {cell[0] for _, _, cell, _ in blocks}
                pairs = {k: v for k, v in pairs.items() if cells[k][0] not in block_rows}
                cells = {k: c for k, c in cells.items() if k in pairs}
                for label, value, cell, spec in blocks:
                    if label not in pairs:
                        pairs[label], cells[label] = value, cell
                        if spec:
                            specs[label] = spec
            if pairs:
                formats_kv = source.cell_formats(info.name, set(cells.values()))
                for label, cell in cells.items():
                    if cell in formats_kv:
                        pairs[label] = with_format(pairs[label], formats_kv[cell])
            filled_cells = sum(len(_filled(r)) for r in raw) or 1
            sheet_formulas = formulas.get(info.name, {})
            cross = sum(
                1
                for text in sheet_formulas.values()
                if any(ref[0] not in (None, info.name) for ref in _references(text))
            )
            merged = source.merged_count(info.name) if isinstance(source, XlsxSource) else 0
            if mixed and merged >= PRINT_LAYOUT_MERGES:
                pairs, cells, specs = {}, {}, {}  # 'Label: value' lines of a page laid out for printing
            sheet = SheetPlan(
                info.name,
                ROLE_IGNORE,
                detection.row,
                headers,
                rows,
                pairs,
                hidden=info.hidden,
                raw_headers=raw_headers,
                info_cells=dict(cells),
                all_info={label: (value, cells[label]) for label, value in pairs.items()},
                info_specs=specs,
                mixed=mixed,
                quality=quality,
                cross_ratio=cross / filled_cells,
                merged=merged,
            )
            sheets.append(sheet)
    finally:
        source.close()
    analysis = QuickAnalysis(path, sheets)
    tables = [s for s in sheets if not s.hidden and len([h for h in s.headers if h]) >= 2 and s.rows]
    # the list: the biggest table with real column titles and a column naming each row, that is
    # neither a print layout computed from other sheets, nor a 'label | value' sheet, nor the
    # details of another table (several rows per pile in 'Nhật ký khoan')
    details = {a.name for a in tables for b in tables if a is not b and _detail_link(a, b) is not None}
    scored = [
        (_list_score(s), s)
        for s in tables
        if not s.info and s.name not in details and _identifier_column(s) is not None
    ]
    scored = [item for item in scored if item[0] > 0]
    if scored:
        max(scored, key=lambda item: (item[0], len(item[1].headers)))[1].role = ROLE_LIST
    elif tables:
        pool = [s for s in tables if not s.info] or tables
        max(pool, key=lambda s: (s.row_count, len(s.headers))).role = ROLE_LIST
    for sheet in sheets:
        if sheet.role != ROLE_LIST and sheet.info and not sheet.hidden:
            sheet.role = ROLE_INFO
    analysis.formulas = formulas
    _drop_per_row_values(analysis)
    _detect_links(analysis)
    return analysis


def _identifier_column(sheet: SheetPlan) -> int | None:
    """A column naming each row: filled on (nearly) every row, all different, not 1, 2, 3 …"""
    for i, header in enumerate(sheet.headers):
        if not header:
            continue
        values = _column(sheet.rows, i)
        if len(values) < max(1, 0.9 * sheet.row_count) or _is_sequence(values):
            continue
        if len(_numbers(values)) == len(values):
            continue
        if len({V.canonical_key(v, casefold=True) for v in values}) == len(values):
            return i
    return None


def _detail_link(child: SheetPlan, parent: SheetPlan) -> tuple[int, int] | None:
    """(column of *child*, column of *parent*) when *child* holds several rows per row of
    *parent*: same column title, every value found in the parent, where it names one row."""
    for ci, header in enumerate(child.headers):
        if not header:
            continue
        values = _column(child.rows, ci)
        keys = [V.canonical_key(v, casefold=True) for v in values]
        if len(keys) < 2 or len(set(keys)) == len(keys):
            continue  # no repeats: not several rows per parent row
        for pi, parent_header in enumerate(parent.headers):
            if not parent_header or V.normalize_label(parent_header) != V.normalize_label(header):
                continue
            parent_values = _column(parent.rows, pi)
            parent_keys = {V.canonical_key(v, casefold=True) for v in parent_values}
            if len(parent_keys) != len(parent_values):
                continue  # the parent column does not name one row each
            if len(set(keys) & parent_keys) >= 0.9 * len(set(keys)):
                return ci, pi
    return None


def _list_score(sheet: SheetPlan) -> float:
    if sheet.quality < 0.5:
        return 0.0
    score = sheet.row_count * sheet.quality
    if sheet.cross_ratio > 0.3:
        score *= 0.1  # mostly formulas reading other sheets: a page laid out for printing
    return score


def _drop_per_row_values(analysis: QuickAnalysis) -> None:
    """Leave out 'general' values computed by formulas for one row of the list only.

    Workbooks made for printing one row at a time pick that row with a formula
    (``INDEX('DS COC'!…, DATA!H2)``); such a value is right for the selected row only.
    A value is left out when its formula reads the list sheet, or reads a cell (of any sheet)
    whose formula does, directly or not.
    """
    primary = analysis.primary
    for sheet in analysis.sheets:
        sheet.per_row = []
        sheet.info = {label: value for label, (value, _) in sheet.all_info.items()}
        sheet.info_cells = {label: cell for label, (_, cell) in sheet.all_info.items()}
    if primary is None or not analysis.formulas:
        return
    # cells computed from the list sheet, directly or through other formula cells
    refs = {
        (name, *cell): [(ref[0] or name, ref[1], ref[2]) for ref in _references(text)]
        for name, cells in analysis.formulas.items()
        for cell, text in cells.items()
    }
    tainted = {cell for cell, found in refs.items() if any(ref[0] == primary.name for ref in found)}
    changed = True
    while changed:
        changed = False
        for cell, found in refs.items():
            if cell not in tainted and any(ref in tainted for ref in found):
                tainted.add(cell)
                changed = True
    for sheet in analysis.sheets:
        if not sheet.info:
            continue
        for label, (row, col) in list(sheet.info_cells.items()):
            if (sheet.name, row, col) in tainted:
                sheet.per_row.append(label)
                del sheet.info[label]
                del sheet.info_cells[label]
        if sheet.mixed and len(sheet.info) < max(MIN_MIXED_INFO, len(sheet.per_row)):
            # a page laid out for printing one row: its 'Label: value' lines are not general
            sheet.info, sheet.info_cells, sheet.per_row = {}, {}, []
        if not sheet.info and sheet.role == ROLE_INFO:
            sheet.role = ROLE_IGNORE


# ----------------------------------------------------------------- values
@dataclass(slots=True)
class ValueOption:
    """One value the user can put into a Word input."""

    path: str
    label: str
    group: str
    sample: str
    rule: dict[str, Any]
    names: tuple[str, ...] = ()
    """Other ways the value may be called in a Word file (for suggestions)."""
    base: bool = True
    """False for derived variants (date parts, numbers in words): created only when used."""
    kind: str = "text"
    """text | date | time | integer | number | image (what the value is written as)."""


@dataclass(slots=True)
class ProfileParts:
    """Ids chosen for the analysis (kept stable between option listing and profile building)."""

    sheet_ids: dict[str, str]
    column_ids: dict[tuple[str, int], str]
    """(sheet name, column index or info label index) -> column id."""
    lists: dict[str, str] = field(default_factory=dict)
    """detail sheet name -> its name in the documents ('nhat_ky_khoan' for 'Nhật ký khoan')."""


def _kind(values: Iterable[Any]) -> str:
    seen = [v for v in values if not V.is_empty(v)][:200]
    if not seen:
        return "text"
    if all(isinstance(v, dt.time) for v in seen):
        return "time"
    if all(isinstance(v, (dt.date, dt.datetime)) for v in seen):
        return "date"
    if all(isinstance(v, (int, float, Decimal)) and not isinstance(v, bool) for v in seen):
        return "integer" if all(float(v).is_integer() for v in seen) else "number"
    if all(isinstance(v, str) and _IMAGE_FILE.search(v.strip()) for v in seen):
        return "image"  # 'anh/NV01.png': pictures, e.g. for a 3x4 photo frame
    return "text"


def _sample(value: Any, transforms: Sequence[Any]) -> str:
    if V.is_empty(value):
        return ""
    try:
        for call in transforms:
            name, params = (call, {}) if isinstance(call, str) else next(iter(call.items()))
            value = DEFAULT_REGISTRY.apply(name, value, _CTX, params)
    except TransformError:
        return V.to_text(value)
    if isinstance(value, dt.datetime):
        return value.strftime("%d/%m/%Y") if value.time() == dt.time() else value.strftime("%d/%m/%Y %H:%M")
    if isinstance(value, dt.date):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, dt.time):
        return value.strftime("%H:%M")
    code = excel_format_of(value)
    if code is not None:
        text = format_excel_number(value, code, _CTX.decimal_separator, _CTX.thousands_separator)
        if text is not None:
            return text
    if isinstance(value, float):
        return V.number_to_text(value).replace(".", _CTX.decimal_separator)
    return V.to_text(value)[:80]


def _variants(
    path: str, label: str, group: str, rule: dict[str, Any], values: list[Any], names: tuple[str, ...]
) -> list[ValueOption]:
    """The value itself and, for dates/times/numbers, the usual ways to write it."""
    first = values[0] if values else None
    kind = _kind(values)
    words = "ngày %d tháng %m năm %Y"
    out: list[ValueOption] = []

    def variant(suffix: str, text: str, transforms: list[Any], extra: tuple[str, ...], kind_: str) -> None:
        out.append(
            ValueOption(
                f"{path}_{suffix}",
                f"{label} {text}",
                group,
                _sample(first, transforms),
                {**rule, "transforms": transforms},
                tuple(f"{n} {e}" for n in (label, *names) for e in extra),
                base=False,
                kind=kind_,
            )
        )

    if kind == "image":
        out.append(
            ValueOption(
                path,
                f"{label} (ảnh)",
                group,
                _sample(first, []),
                {**rule, "type": "image"},
                names,
                kind="image",
            )
        )
    elif kind == "date":
        out.append(
            ValueOption(
                path,
                label,
                group,
                _sample(first, ["format_date"]),
                {**rule, "transforms": ["format_date"]},
                names,
                kind="date",
            )
        )
        for suffix, text, fmt, extra in (
            ("bang_chu", "(ngày … tháng … năm …)", words, ("bằng chữ", "đầy đủ")),
            ("ngay", "– ngày", "%d", ("ngày",)),
            ("thang", "– tháng", "%m", ("tháng",)),
            ("nam", "– năm", "%Y", ("năm",)),
        ):
            variant(suffix, text, [{"format_date": {"format": fmt}}], extra, "date")
        before = {"add_days": {"days": -1}}
        variant("hom_truoc", "– ngày hôm trước", [before, "format_date"], ("hôm trước",), "date")
        variant(
            "hom_truoc_bang_chu",
            "– ngày hôm trước (ngày … tháng … năm …)",
            [before, {"format_date": {"format": words}}],
            ("hôm trước bằng chữ",),
            "date",
        )
    elif kind == "time":
        out.append(
            ValueOption(
                path,
                label,
                group,
                _sample(first, ["format_time"]),
                {**rule, "transforms": ["format_time"]},
                names,
                kind="time",
            )
        )
        time_styles: list[tuple[str, str, str, tuple[str, ...]]] = [
            ("gio", "(08 giờ 30)", "%H giờ %M", ("giờ",)),
            ("gio_phut", "(08 giờ 30 phút)", "%H giờ %M phút", ("giờ phút",)),
            ("h", "(08h 30')", "%Hh %M'", ("h",)),
            ("h_lien", "(08h30')", "%Hh%M'", ()),
        ]
        for suffix, text, fmt, also in time_styles:
            variant(suffix, text, [{"format_time": {"format": fmt}}], also, "time")
    else:
        out.append(ValueOption(path, label, group, _sample(first, []), dict(rule), names, kind=kind))
        if kind in ("integer", "number") and any(
            abs(float(v)) >= 1000 for v in values[:200] if not V.is_empty(v)
        ):
            variant(
                "bang_chu",
                "(bằng chữ)",
                [{"number_to_words_vi": {"capitalize": True}}],
                ("bằng chữ",),
                "text",
            )
            if kind == "integer":
                variant("phan_cach", "(1.234.567)", [{"format_number": {"decimals": 0}}], (), "text")
    return out


def _strip_code_word(header: str) -> str:
    """'Mã giám sát' -> 'giám sát' (what a code column refers to)."""
    return (
        re.sub(r"^\s*(mã|ma|id|code|số hiệu|so hieu)\s+", "", header, flags=re.IGNORECASE).strip() or header
    )


def plan_ids(analysis: QuickAnalysis) -> ProfileParts:
    sheet_ids: dict[str, str] = {}
    column_ids: dict[tuple[str, int], str] = {}
    lists: dict[str, str] = {}
    n_info = n_lookup = n_child = 0
    for sheet in analysis.sheets:
        taken: set[str] = set()
        if sheet.role == ROLE_LIST:
            sheet_ids[sheet.name] = PRIMARY_ID
            headers = sheet.headers
        elif sheet.role == ROLE_INFO:
            n_info += 1
            sheet_ids[sheet.name] = f"tt{n_info}"
            headers = list(sheet.info)
        elif sheet.role == ROLE_LOOKUP:
            n_lookup += 1
            sheet_ids[sheet.name] = f"tc{n_lookup}"
            headers = sheet.headers
        elif sheet.role == ROLE_CHILD and sheet.links:
            n_child += 1
            sheet_ids[sheet.name] = f"ct{n_child}"
            lists[sheet.name] = suggest_identifier(sheet.name, set(lists.values()))
            headers = sheet.headers
        else:
            continue
        for i, header in enumerate(headers):
            if header:
                column_ids[(sheet.name, i)] = suggest_identifier(header, taken)
    return ProfileParts(sheet_ids, column_ids, lists)


def value_options(analysis: QuickAnalysis) -> list[ValueOption]:
    """Everything the user can put into the Word files, grouped and with examples."""
    parts = plan_ids(analysis)
    primary = analysis.primary
    options: list[ValueOption] = []
    if primary is not None:
        for i, header in enumerate(primary.headers):
            cid = parts.column_ids.get((primary.name, i))
            if cid:
                values = _column(primary.rows, i)
                options += _variants(f"dong.{cid}", header, "Danh sách", {"source": cid}, values, ())
    used_info: set[str] = set()
    info_sheets = [s for s in analysis.sheets if s.role == ROLE_INFO]
    for sheet in info_sheets:
        group = "Thông tin chung" if len(info_sheets) == 1 else f"Thông tin chung – {sheet.name}"
        sid = parts.sheet_ids[sheet.name]
        for i, (label, value) in enumerate(sheet.info.items()):
            cid = parts.column_ids[(sheet.name, i)]
            path = f"chung.{cid}" if cid not in used_info else f"chung.{sid}_{cid}"
            used_info.add(cid)
            # a signer ('ĐẠI DIỆN … ▸ Tư vấn giám sát viên') is also known by the role alone
            role = (label.split(" ▸ ", 1)[1],) if label in sheet.info_specs else ()
            options += _variants(path, label, group, {"path": f"r_{sid}.{cid}"}, [value], role)
    if primary is not None:
        for sheet in analysis.sheets:
            if sheet.role != ROLE_LOOKUP:
                continue
            for ci, ki in sheet.links:
                pcid = parts.column_ids[(primary.name, ci)]
                code_header = primary.headers[ci]
                about = _strip_code_word(code_header)
                same_key = V.normalize_label(code_header) == V.normalize_label(sheet.headers[ki])
                index = {
                    V.canonical_key(r[ki], casefold=True): r
                    for r in sheet.rows
                    if ki < len(r) and not V.is_empty(r[ki])
                }
                firsts = _column(primary.rows, ci)
                match = index.get(V.canonical_key(firsts[0], casefold=True)) if firsts else None
                for xi, header in enumerate(sheet.headers):
                    xid = parts.column_ids.get((sheet.name, xi))
                    if xi == ki or not xid:
                        continue
                    sample_values = [match[xi]] if match is not None and xi < len(match) else []
                    sample_values += _column(sheet.rows, xi)
                    options += _variants(
                        f"tra.{pcid}.{xid}",
                        # one more row per pile in another sheet ('Lịch nghiệm thu'): name it by
                        # the sheet; a code looked up elsewhere ('Mã giám sát'): by the code
                        f"{sheet.name} ▸ {header}" if same_key else f"{code_header} ▸ {header}",
                        sheet.name if same_key else f"Tra cứu theo {code_header}",
                        {"path": f"r_{pcid}.{xid}"},
                        sample_values,
                        (header,) if same_key else (f"{header} {about}", f"{header} của {about}"),
                    )
    if primary is not None:
        for sheet in analysis.sheets:
            if sheet.role == ROLE_CHILD and sheet.name in parts.lists:
                options += _detail_options(sheet, primary, parts)
    return options


def _detail_options(sheet: SheetPlan, primary: SheetPlan, parts: ProfileParts) -> list[ValueOption]:
    """Values of a detail sheet: each column (for table rows repeated once per line of the
    pile), the line number, totals of number columns and the number of lines."""
    pi, ki = sheet.links[0]
    name = parts.lists[sheet.name]
    coll = f"bang.{name}"
    group = f"Bảng chi tiết: {sheet.name}"
    first = _column(primary.rows, pi)
    first_key = V.canonical_key(first[0], casefold=True) if first else None
    mine = [r for r in sheet.rows if ki < len(r) and V.canonical_key(r[ki], casefold=True) == first_key]
    own_number = any(V.normalize_label(h, accents=True) in _SEQUENCE_HEADERS for h in sheet.headers if h)
    out = (
        []
        if own_number
        else [
            ValueOption(
                f"{coll}[]#",
                f"{sheet.name} ▸ STT (1, 2, 3 …)",
                group,
                "1",
                {},
                (f"{sheet.name} STT", "STT", "TT", "Số TT"),
                kind="integer",
            )
        ]
    )
    for ci, header in enumerate(sheet.headers):
        cid = parts.column_ids.get((sheet.name, ci))
        if not cid or ci == ki:
            continue  # the pile's name is the list's own value
        values = _column(mine, ci) + _column(sheet.rows, ci)
        out += _variants(
            f"{coll}[].{cid}", f"{sheet.name} ▸ {header}", group, {"source": cid}, values, (header,)
        )
        numbers = _numbers(values)
        if numbers and len(numbers) == len(values) and not _is_sequence(_column(sheet.rows, ci)):
            total = aggregate_values("sum", _column(mine, ci))
            out.append(
                ValueOption(
                    f"tong.{name}.{cid}",
                    f"{sheet.name} ▸ Tổng {header}",
                    group,
                    _sample(total, []),
                    {"op": "sum", "of": cid},
                    (f"Tổng {header}", f"Tổng cộng {header}"),
                    kind="number",
                )
            )
    out.append(
        ValueOption(
            coll,
            f"{sheet.name} ▸ cả bảng (cho biểu đồ)",
            group,
            f"{len(mine)} dòng",
            {},
            tuple(h for h in sheet.headers if h),
            base=False,
            kind="table",
        )
    )
    out.append(
        ValueOption(
            f"dem.{name}",
            f"{sheet.name} ▸ Số dòng",
            group,
            str(len(mine)),
            {"op": "count"},
            (f"Số dòng {sheet.name}", f"Số {sheet.name}"),
            kind="integer",
        )
    )
    return out


# ------------------------------------------------------------------ Word
@dataclass(slots=True)
class WordInput:
    name: str
    kind: str
    """marker | blank | content_control | form_field"""
    subtype: str
    context: str


@dataclass(slots=True)
class WordScan:
    path: Path
    style: MarkerStyle
    open: str = "<<"
    close: str = ">>"
    inputs: list[WordInput] = field(default_factory=list)
    uses_jinja: bool = False


def _paragraph_texts(data: bytes) -> list[str]:
    texts: list[str] = []
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        for name in zf.namelist():
            if _TEXT_PART.match(name):
                root = etree.fromstring(
                    zf.read(name), etree.XMLParser(resolve_entities=False, no_network=True)
                )
                texts += ["".join(t.text or "" for t in p.iter(_W + "t")) for p in root.iter(_W + "p")]
    return texts


def _has_mergefields(data: bytes) -> bool:
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        return any(b"MERGEFIELD" in zf.read(name) for name in zf.namelist() if _TEXT_PART.match(name))


def scan_word(path: Path) -> WordScan:
    """What can be filled in this Word file, in document order."""
    data = path.read_bytes()
    texts = _paragraph_texts(data)
    joined = "\n".join(texts)
    if _has_mergefields(data):
        style = MarkerStyle.MERGEFIELD
    elif _MARKER.search(joined):
        style = MarkerStyle.CUSTOM
    elif "{{" in joined or "{%" in joined:
        style = MarkerStyle.JINJA
    else:
        style = MarkerStyle.CUSTOM
    scan = WordScan(path, style, uses_jinja=style is MarkerStyle.JINJA)
    converted = compile_template(data, MarkerConfig(style=style))
    contexts: dict[str, str] = {}
    order: dict[str, int] = {}
    for text in texts:
        for m in _MARKER.finditer(text):
            contexts.setdefault(m.group(1).strip(), _short(text))
            order.setdefault(m.group(1).strip(), len(order))
    seen: set[str] = set()
    for name in sorted(converted.names, key=lambda n: order.get(n, len(order))):  # document order
        if name not in seen:
            seen.add(name)
            scan.inputs.append(WordInput(name, "marker", "", contexts.get(name, "")))
    for spot in process_spots(converted.data, SpotOptions()).spots:
        if spot.name not in seen:
            seen.add(spot.name)
            scan.inputs.append(WordInput(spot.name, spot.kind, spot.subtype, spot.context))
    for chart in find_charts(converted.data):
        if chart.name not in seen and len(chart.headers) >= 2:
            seen.add(chart.name)
            context = "Dữ liệu biểu đồ: " + " | ".join(chart.headers)
            scan.inputs.append(WordInput(chart.name, "chart", "\t".join(chart.headers), context))
    return scan


def _short(text: str, limit: int = 100) -> str:
    text = re.sub(r"\s+", " ", text).strip()
    return text if len(text) <= limit else text[: limit - 1] + "…"


# ----------------------------------------------------------- suggestions
def _compact(text: str) -> str:
    words = re.findall(r"[a-z0-9]+", V.normalize_label(text, accents=True))
    return "".join(w for w in words if w not in _STOP)


def _tokens(text: str) -> frozenset[str]:
    return frozenset(
        w for w in re.findall(r"[a-z0-9]+", V.normalize_label(text, accents=True)) if w not in _STOP
    )


def similarity(a: str, b: str) -> float:
    ca, cb = _compact(a), _compact(b)
    if not ca or not cb:
        return 0.0
    if ca == cb:
        return 1.0
    if _tokens(a) == _tokens(b):
        return 0.95
    return difflib.SequenceMatcher(None, ca, cb).ratio()


def suggest(
    inputs: Sequence[WordInput], options: Sequence[ValueOption], *, threshold: float = 0.86
) -> dict[str, str]:
    """input name -> option path, only for clear matches (never for 'ngày', 'tháng', …)."""
    result: dict[str, str] = {}
    tables = [o for o in options if o.kind == "table"]
    values = [o for o in options if o.kind != "table"]
    for item in inputs:
        if item.kind == "chart":
            # a chart: the detail sheet having every column of the chart's data
            wanted = {V.normalize_label(h, accents=True) for h in item.subtype.split("\t") if h}
            fits = [o.path for o in tables if wanted <= {V.normalize_label(n, accents=True) for n in o.names}]
            if len(fits) == 1:
                result[item.name] = fits[0]
            continue
        name = strip_merge_suffix(item.name)  # '<<Vị trí lấy mẫu (gộp ô)>>'
        if _compact(name) in _GENERIC or len(_compact(name)) < 3:
            continue
        scored = sorted(
            ((max(similarity(name, n) for n in (o.label, *o.names)), o.path) for o in values),
            reverse=True,
        )
        if not scored or scored[0][0] < threshold:
            continue
        if len(scored) > 1 and scored[1][0] > scored[0][0] - 0.02 and scored[1][1] != scored[0][1]:
            continue  # two values fit equally well: let the user choose
        result[item.name] = scored[0][1]
    return result


# --------------------------------------------------------------- profile
@dataclass(slots=True)
class WordChoice:
    """A Word file of the profile (already copied into the profile folder) and its bindings."""

    file: str
    scan: WordScan
    bindings: dict[str, str] = field(default_factory=dict)


def _title_column(primary: SheetPlan, parts: ProfileParts) -> str | None:
    """A column that names each row ('Tên công việc'), for file names."""
    best: str | None = None
    for i, header in enumerate(primary.headers):
        cid = parts.column_ids.get((primary.name, i))
        values = _column(primary.rows, i)
        if not cid or _kind(values) != "text" or len(set(map(str, values))) < len(values):
            continue
        if "ten" in _tokens(header):
            return cid
        best = best or cid
    return best


def build_profile(
    analysis: QuickAnalysis,
    words: Sequence[WordChoice],
    *,
    profile_id: str,
    name: str,
    one_file_per_row: bool = True,
    separate_files: bool = False,
    combined: bool = True,
    pdf: bool = False,
) -> Profile:
    """The profile for the user's choices.

    *one_file_per_row*: each row of the list gets one file with all the Word forms in order
    ('01 - C1-T5P.docx'); *separate_files*: each form also as its own file, in a folder per row
    ('01 - C1-T5P/03 - BienBan01.docx'); *combined*: one more file with every row, to print;
    *pdf*: PDF copies of the files to print (one per row, or every file without *one_file_per_row*).
    Without *one_file_per_row* the forms are always made as separate files.
    """
    primary = analysis.primary
    if primary is None:
        raise ValueError("Chưa chọn sheet danh sách (mỗi dòng là một bộ tài liệu)")
    parts = plan_ids(analysis)
    options = {o.path: o for o in value_options(analysis)}
    used = {path for w in words for path in w.bindings.values()}
    unknown = sorted(used - set(options))
    if unknown:
        raise ValueError(f"unknown values: {unknown}")

    sheets: list[dict[str, Any]] = []
    relationships: list[dict[str, Any]] = []
    for sheet in analysis.sheets:
        sid = parts.sheet_ids.get(sheet.name)
        if sid is None:
            continue
        if sheet.role == ROLE_INFO:
            columns = [
                {"id": parts.column_ids[(sheet.name, i)], "header": label, "required": False}
                | sheet.info_specs.get(label, {})
                for i, label in enumerate(sheet.info)
                if (sheet.name, i) in parts.column_ids
            ]
        else:
            columns = _table_columns(sheet, parts)
        config: dict[str, Any] = {"id": sid, "match": {"name": sheet.name}, "columns": columns}
        if sheet.role == ROLE_INFO:
            config["layout"] = "key_value"
            relationships.append({"id": f"r_{sid}", "from": PRIMARY_ID, "to": sid, "keys": []})
        elif sheet.header_row and sheet.header_row > 1:
            config["header"] = {"mode": "fixed", "row": sheet.header_row}
        sheets.append(config)
        if sheet.role == ROLE_CHILD:
            pi, ki = sheet.links[0]
            relationships.append(
                {
                    "id": f"r_{sid}",
                    "from": PRIMARY_ID,
                    "to": sid,
                    "keys": [
                        {
                            "from": parts.column_ids[(primary.name, pi)],
                            "to": parts.column_ids[(sheet.name, ki)],
                        }
                    ],
                    "cardinality": "one_to_many",
                    "key_normalize": {"casefold": True},
                }
            )
        if sheet.role == ROLE_LOOKUP:
            for ci, ki in sheet.links:
                pcid = parts.column_ids[(primary.name, ci)]
                relationships.append(
                    {
                        "id": f"r_{pcid}",
                        "from": PRIMARY_ID,
                        "to": sid,
                        "keys": [{"from": pcid, "to": parts.column_ids[(sheet.name, ki)]}],
                        "key_normalize": {"casefold": True},
                    }
                )
    rules = {
        o.path: o.rule
        for o in options.values()
        if (o.base or o.path in used) and not _is_total(o.path) and o.kind != "table"
    }
    upper_fields: set[str] = set()
    templates: list[dict[str, Any]] = []
    taken: set[str] = set()
    for choice in words:
        bindings = dict(choice.bindings)
        kinds = {i.name: i.kind for i in choice.scan.inputs}
        for input_name, path in choice.bindings.items():
            option = options[path]
            if option.kind == "table":
                continue  # a chart drawn with a detail sheet
            if (
                kinds.get(input_name) == "marker"
                and _is_upper(input_name)
                and option.kind in _TEXT_KINDS
                and not _is_upper(option.label)
            ):
                # '<<TÊN CỌC>>' written in capitals: the value is written in capitals too
                upper = f"{path}_in_hoa"
                if upper not in upper_fields:
                    upper_fields.add(upper)
                    rule = dict(option.rule)
                    rule["transforms"] = [*rule.get("transforms", []), "upper"]
                    rules[upper] = rule
                bindings[input_name] = upper
        tid = suggest_identifier(Path(choice.file).stem, taken)
        templates.append(
            {
                "id": tid,
                "file": choice.file,
                "marker": {
                    "style": choice.scan.style.value,
                    "open": choice.scan.open,
                    "close": choice.scan.close,
                },
                "bindings": bindings,
                "missing_placeholder": "empty",  # unmatched inputs were left empty on purpose
            }
        )
    fields = [{"name": path, **rule} for path, rule in rules.items() if "[]" not in path]
    collections: list[dict[str, Any]] = []
    aggregations: list[dict[str, Any]] = []
    for sheet in analysis.sheets:
        list_name = parts.lists.get(sheet.name)
        if sheet.role != ROLE_CHILD or list_name is None:
            continue
        relationship = f"r_{parts.sheet_ids[sheet.name]}"
        prefix = f"bang.{list_name}[]."
        collections.append(
            {
                "name": f"bang.{list_name}",
                "relationship": relationship,
                "fields": [
                    {"name": path[len(prefix) :], **rule}
                    for path, rule in rules.items()
                    if path.startswith(prefix)
                ],
            }
        )
        for path in sorted(used):
            if path.startswith((f"tong.{list_name}.", "dem.")) and path.split(".")[1] == list_name:
                aggregations.append({"name": path, "relationship": relationship, **options[path].rule})
    title = _title_column(primary, parts)
    row_name = "{unit.index:02d}" + (f" - {{dong.{title}}}" if title else "")
    merged_name = f"{row_name}.docx"
    separate = separate_files or not one_file_per_row
    numbered = all(re.match(r"\d", Path(w.file).name) for w in words)
    form_name = "{template.name}" if numbered else "{template.position:02d} - {template.name}"
    output_kind = "both" if one_file_per_row and separate else "merged" if one_file_per_row else "separate"
    data: dict[str, Any] = {
        "profile": {
            "id": profile_id,
            "name": name,
            "description": f"Tạo nhanh từ {analysis.path.name}: mỗi dòng của sheet '{primary.name}' "
            "tạo một bộ tài liệu.",
        },
        "excel": {"primary": PRIMARY_ID, "sheets": sheets, "formula_policy": "cached_warn"},
        "relationships": relationships,
        "fields": fields,
        "collections": collections,
        "aggregations": aggregations,
        "templates": templates,
        "merge": {"order": [t["id"] for t in templates]},
        "generation": {"unit": "record", "output": output_kind},
        "output": {
            "merged_filename": merged_name,
            "individual_filename": f"{row_name}/{form_name}.docx",
            "combined_filename": "Tổng hợp - {profile.name}.docx" if combined else None,
            "pdf": ("merged" if one_file_per_row else "all") if pdf else "none",
        },
    }
    return Profile.model_validate(data)


def _is_total(path: str) -> bool:
    """Totals and counts of a detail sheet (made only when used)."""
    return path.startswith(("tong.", "dem."))


def _is_upper(text: str) -> bool:
    letters = [ch for ch in text if ch.isalpha()]
    return bool(letters) and all(ch.isupper() for ch in letters)


def _table_columns(sheet: SheetPlan, parts: ProfileParts) -> list[dict[str, Any]]:
    """Columns found by their Excel header; repeated headers ('BIỂN SỐ' of Xe 1…Xe 5) also by
    their column letter."""
    raw = sheet.raw_headers or sheet.headers
    counts: dict[str, int] = {}
    for header in raw:
        if header:
            key = V.normalize_label(header)
            counts[key] = counts.get(key, 0) + 1
    columns: list[dict[str, Any]] = []
    for i, label in enumerate(sheet.headers):
        cid = parts.column_ids.get((sheet.name, i))
        if not cid:
            continue
        header = raw[i] if i < len(raw) and raw[i] else label
        column: dict[str, Any] = {"id": cid, "header": header, "required": False}
        if counts.get(V.normalize_label(header), 0) > 1:
            column["position"] = column_letter(i)
        columns.append(column)
    return columns


def default_name(analysis: QuickAnalysis) -> str:
    """The project name when the workbook has one ('Tên công trình'), else the file name."""
    for sheet in analysis.sheets:
        if sheet.role == ROLE_INFO:
            for label, value in sheet.info.items():
                if {"ten", "cong", "trinh"} <= _tokens(label) or {"ten", "du", "an"} <= _tokens(label):
                    if isinstance(value, str) and value.strip():
                        return value.strip()[:80]
    return analysis.path.stem


def describe(analysis: QuickAnalysis) -> list[str]:
    """Plain sentences about what was found (shown in the wizard)."""
    lines: list[str] = []
    for sheet in analysis.sheets:
        if sheet.role == ROLE_LIST:
            lines.append(f"Sheet '{sheet.name}': {sheet.row_count} dòng – mỗi dòng sẽ tạo một bộ tài liệu.")
        elif sheet.role == ROLE_INFO:
            lines.append(
                f"Sheet '{sheet.name}': thông tin chung ({len(sheet.info)} mục), dùng cho mọi tài liệu."
            )
            if sheet.per_row:
                shown = ", ".join(f"'{label}'" for label in sheet.per_row[:4])
                more = "…" if len(sheet.per_row) > 4 else ""
                lines.append(
                    f"   Bỏ qua {shown}{more}: công thức chỉ đúng cho dòng đang chọn trong Excel "
                    "(nên lấy giá trị này từ sheet danh sách)."
                )
        elif sheet.role == ROLE_CHILD and analysis.primary is not None and sheet.links:
            pi, _ = sheet.links[0]
            lines.append(
                f"Sheet '{sheet.name}': bảng chi tiết theo cột '{analysis.primary.headers[pi]}' "
                f"({sheet.row_count} dòng) – dòng bảng Word dùng các cột này sẽ lặp lại cho từng dòng."
            )
        elif sheet.role == ROLE_LOOKUP and analysis.primary is not None:
            cols = ", ".join(f"'{analysis.primary.headers[ci]}'" for ci, _ in sheet.links)
            lines.append(f"Sheet '{sheet.name}': bảng tra cứu theo cột {cols}.")
    return lines


def apply_bindings(words: Sequence[WordChoice], chosen: Mapping[tuple[int, str], str | None]) -> None:
    """Store the user's choices ((file index, input name) -> option path or None)."""
    for (index, name), path in chosen.items():
        if path:
            words[index].bindings[name] = path
        else:
            words[index].bindings.pop(name, None)
