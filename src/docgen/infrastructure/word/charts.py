"""Charts placed in a Word form, refreshed with each document's data.

A chart inserted in Word (Insert → Chart) keeps its numbers twice: in the chart part
(``word/charts/chartN.xml``, the cached values Word draws) and in a small embedded workbook
(``word/embeddings/*.xlsx``, what 'Edit Data' opens). Its first row holds the column titles::

    Thể tích lũy kế (m3) | CĐ BT lý thuyết (m) | CĐ bê tông (m)

When those titles are columns of one detail sheet of the Excel file (several rows per pile), the
chart is drawn with the rows of the document being made: the first column gives the categories
/ X values, the next ones the series, in order. Both copies of the numbers are rewritten; the
chart's look (type, colours, axes, title) is never touched.
"""

from __future__ import annotations

import datetime as dt
import io
import posixpath
import re
import zipfile
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path
from typing import Any

from lxml import etree

from docgen.domain.data import values as V
from docgen.domain.data.excel_format import excel_format_of, format_excel_number

C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_PKG_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package"
_CHART_PART = re.compile(r"^word/charts/chart\d+\.xml$")
_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
_REF = re.compile(r"^(?P<sheet>.+)!\$?(?P<col>[A-Z]{1,3})\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?$")
_EPOCH = dt.datetime(1899, 12, 30)


def c(tag: str) -> str:
    return f"{{{C}}}{tag}"


@dataclass(slots=True)
class ChartInfo:
    part: str
    """Zip member of the chart ('word/charts/chart1.xml')."""
    title: str = ""
    headers: list[str] = field(default_factory=list)
    """Column titles of its data (first row of the embedded workbook)."""
    series: list[str] = field(default_factory=list)
    embedded: str | None = None
    """Zip member of the embedded workbook, if any."""

    @property
    def name(self) -> str:
        """How the chart is called among the places to fill ('Biểu đồ 1: Thể tích bê tông')."""
        number = re.sub(r"\D", "", Path(self.part).stem) or "1"
        return f"Biểu đồ {number}" + (f": {self.title}" if self.title else "")


@dataclass(slots=True)
class ChartData:
    """Columns of one chart: ``columns[0]`` the categories / X values, then one per series."""

    columns: list[list[Any]]

    def to_plain(self) -> dict[str, Any]:
        return {"columns": self.columns}


def _text(el: etree._Element | None) -> str:
    if el is None:
        return ""
    return "".join(t.text or "" for t in el.iter(f"{{{A}}}t", c("v"))).strip()


def _embedding(zf: zipfile.ZipFile, part: str) -> str | None:
    rels = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    if rels not in zf.namelist():
        return None
    root = etree.fromstring(zf.read(rels), _PARSER)
    for rel in root:
        if rel.get("Type") == _PKG_REL and rel.get("TargetMode") != "External":
            target = rel.get("Target", "")
            member = posixpath.normpath(posixpath.join(posixpath.dirname(part), target)).lstrip("/")
            return member if member in zf.namelist() else None
    return None


def _headers(workbook: bytes) -> list[str]:
    from openpyxl import load_workbook

    wb = load_workbook(io.BytesIO(workbook), read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        first = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
        headers: list[str] = []
        for value in first:
            if V.is_empty(value):
                break
            headers.append(str(value).strip())
        return headers
    finally:
        wb.close()


def find_charts(data: bytes) -> list[ChartInfo]:
    """The charts of a .docx and the column titles of their data."""
    found: list[ChartInfo] = []
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        for name in sorted(n for n in zf.namelist() if _CHART_PART.match(n)):
            root = etree.fromstring(zf.read(name), _PARSER)
            chart = root.find(c("chart"))
            title = _text(chart.find(c("title")) if chart is not None else None)
            series = [_text(ser.find(c("tx"))) for ser in root.iter(c("ser"))]
            info = ChartInfo(name, title, series=series)
            info.embedded = _embedding(zf, name)
            if info.embedded:
                try:
                    info.headers = _headers(zf.read(info.embedded))
                except Exception:  # a damaged embedding: the chart is simply not refreshed
                    info.headers = []
            found.append(info)
    return found


# ------------------------------------------------------------------ refreshing
def _number(value: Any) -> float | None:
    if isinstance(value, bool) or V.is_empty(value):
        return None
    if isinstance(value, (int, float, Decimal)):
        return float(value)
    if isinstance(value, dt.datetime):
        return (value - _EPOCH).total_seconds() / 86400
    if isinstance(value, dt.date):
        return float((value - _EPOCH.date()).days)
    if isinstance(value, dt.time):
        return (value.hour * 3600 + value.minute * 60 + value.second) / 86400
    try:
        return float(str(value).replace(",", "."))
    except ValueError:
        return None


def _label(value: Any) -> str:
    code = excel_format_of(value)
    if code is not None:
        text = format_excel_number(value, code)
        if text is not None:
            return text
    if isinstance(value, float):
        return V.number_to_text(value).replace(".", ",")
    if isinstance(value, dt.datetime):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, dt.date):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, dt.time):
        return value.strftime("%H:%M")
    return V.to_text(value)


def _format_code(values: Sequence[Any]) -> str:
    return next((code for v in values if (code := excel_format_of(v))), "General")


def _range(old: str | None, column: int, count: int) -> str:
    """'Sheet1!$B$2:$B$6' for *count* values of the *column* (0-based) of the data sheet."""
    sheet, letter = "Sheet1", _letter(column)
    if old:
        m = _REF.match(old.strip())
        if m:
            sheet, letter = m.group("sheet"), m.group("col")
    last = max(2, count + 1)
    return f"{sheet}!${letter}$2:${letter}${last}"


def _letter(index: int) -> str:
    n, out = index + 1, ""
    while n:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def _cache(tag: str, values: Sequence[Any], numeric: bool) -> etree._Element:
    cache = etree.Element(c(tag))
    if numeric:
        etree.SubElement(cache, c("formatCode")).text = _format_code(values)
    etree.SubElement(cache, c("ptCount")).set("val", str(len(values)))
    for i, value in enumerate(values):
        if numeric:
            number = _number(value)
            if number is None:
                continue
            text = repr(number)
        else:
            if V.is_empty(value):
                continue
            text = _label(value)
        pt = etree.SubElement(cache, c("pt"))
        pt.set("idx", str(i))
        etree.SubElement(pt, c("v")).text = text
    return cache


def _set_data(holder: etree._Element, values: Sequence[Any], column: int, prefer_text: bool) -> None:
    """Replace the numbers (or labels) inside a <c:cat>/<c:val>/<c:xVal>/<c:yVal> element."""
    ref = holder.find(c("numRef"))
    if ref is None:
        ref = holder.find(c("strRef"))
    old_f = ref.findtext(c("f")) if ref is not None else None
    numeric = not prefer_text and all(_number(v) is not None for v in values if not V.is_empty(v))
    for child in list(holder):
        holder.remove(child)
    ref = etree.SubElement(holder, c("numRef" if numeric else "strRef"))
    etree.SubElement(ref, c("f")).text = _range(old_f, column, len(values))
    ref.append(_cache("numCache" if numeric else "strCache", values, numeric))


def _refresh_chart(root: etree._Element, columns: list[list[Any]]) -> None:
    categories = columns[0]
    for k, ser in enumerate(root.iter(c("ser"))):
        if k + 1 >= len(columns):
            break  # more series in Word than columns of data: those keep their numbers
        x = ser.find(c("xVal"))
        cat = ser.find(c("cat"))
        if x is not None:
            _set_data(x, categories, 0, prefer_text=False)
        elif cat is not None:
            _set_data(cat, categories, 0, prefer_text=cat.find(c("strRef")) is not None)
        y = ser.find(c("yVal"))
        val = y if y is not None else ser.find(c("val"))
        if val is not None:
            _set_data(val, columns[k + 1], k + 1, prefer_text=False)


def _refresh_workbook(data: bytes, headers: Sequence[str], columns: list[list[Any]]) -> bytes:
    from openpyxl import load_workbook

    wb = load_workbook(io.BytesIO(data))
    ws = wb.worksheets[0]
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)
    for ci, values in enumerate(columns):
        if ci < len(headers):
            ws.cell(1, ci + 1, headers[ci])
        for ri, value in enumerate(values, start=2):
            number = _number(value)
            if isinstance(value, str) or number is None:
                cell = ws.cell(ri, ci + 1, None if V.is_empty(value) else _label(value))
            else:
                cell = ws.cell(
                    ri, ci + 1, float(number) if not isinstance(value, (dt.date, dt.time)) else value
                )
            code = excel_format_of(value)
            if code:
                cell.number_format = code
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def refresh_charts(path: Path, data: Mapping[str, Mapping[str, Any]]) -> list[str]:
    """Rewrite the charts named in *data* ({part: {'columns': [[x…], [series 1…], …]}}).

    Returns problems (one text per chart that could not be refreshed); the document stays valid.
    """
    if not data:
        return []
    problems: list[str] = []
    raw = path.read_bytes()
    infos = {info.part: info for info in find_charts(raw)}
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw)) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        replaced: dict[str, bytes] = {}
        for part, spec in data.items():
            columns = [list(col) for col in spec.get("columns", [])]
            info = infos.get(part)
            if info is None or len(columns) < 2:
                continue
            try:
                root = etree.fromstring(zin.read(part), _PARSER)
                _refresh_chart(root, columns)
                replaced[part] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                if info.embedded:
                    replaced[info.embedded] = _refresh_workbook(
                        zin.read(info.embedded), info.headers, columns
                    )
            except Exception as exc:  # never lose the document for a chart
                problems.append(f"{info.name}: {exc}")
                replaced.pop(part, None)
                if info.embedded:
                    replaced.pop(info.embedded, None)
        for item in zin.infolist():
            zout.writestr(item, replaced.get(item.filename, zin.read(item.filename)))
    path.write_bytes(out.getvalue())
    return problems
