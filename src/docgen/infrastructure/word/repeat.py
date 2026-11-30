"""Table rows repeated once per item of a list – without writing any tag in Word.

A Word table row whose places to fill are bound to a list (the drilling log lines of a pile,
its trucks of concrete, its samples) is written once in the form, like any other row:

    | <<Từ giờ>> | <<Đến giờ>> | <<Mô tả>> |

When those places are bound to a list (``bang.nhat_ky_khoan[].tu_gio``), the row – or the run of
adjacent rows bound to the same list – is wrapped in docxtpl row tags::

    {%tr for b in b_rows["bang.nhat_ky_khoan"] %}
    | {{ b["Từ giờ"] }} | {{ b["Đến giờ"] }} | {{ b["Mô tả"] }} |
    {%tr endfor %}

Inside the loop ``b`` is the item's values (plus every other value of the form), so markers,
content controls, check boxes and drop-downs of the row work unchanged.
"""

from __future__ import annotations

import functools
import io
import re
import zipfile
from collections.abc import Mapping, Set
from copy import deepcopy
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree

from docgen.infrastructure.word.markers import w

_TEXT_PART = re.compile(r"^word/(document|header\d*|footer\d*)\.xml$")
_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
ROWS_VARIABLE = "b_rows"
CHARTS_VARIABLE = "b_charts"
"""Context entry with the data of the charts to refresh ({chart part: {'columns': …}})."""
MERGE_MARK = "\ue000"
"""Put before the value of a cell to merge with the cells above that hold the same text
(private-use character, removed after rendering)."""
_MERGE_SUFFIX = re.compile(r"\s*\((?:gộp ô|gộp|gop o|gop|merge)\)\s*$", re.IGNORECASE)
# order of the children of <w:tcPr> before <w:vMerge> (ECMA-376 CT_TcPr)
_BEFORE_VMERGE = ("cnfStyle", "tcW", "gridSpan", "hMerge")
_AFTER_VALIGN = ("hideMark", "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange")


def wants_merge(name: str) -> bool:
    """'<<Vị trí lấy mẫu (gộp ô)>>': equal values of consecutive rows share one cell."""
    return bool(_MERGE_SUFFIX.search(name))


def strip_merge_suffix(name: str) -> str:
    return _MERGE_SUFFIX.sub("", name)


@dataclass(slots=True)
class RepeatResult:
    data: bytes
    blocks: int = 0
    outside: list[str] = field(default_factory=list)
    """Names bound to a list but not inside a table row (left unrepeated)."""
    mixed: list[str] = field(default_factory=list)
    """Rows that use several lists at once (left unrepeated)."""


def _row_names(tr: etree._Element, wanted: Set[str]) -> set[str]:
    found: set[str] = set()
    for el in tr.iter():
        texts: list[str] = [el.text or ""] if el.tag == w("t") else []
        texts += [str(v) for v in el.attrib.values() if "b[" in str(v)]
        for text in texts:
            if "b[" not in text:
                continue
            for name in wanted:
                if f'b["{name}"]' in text or f"b['{name}']" in text:
                    found.add(name)
    return found


def _tag_row(template: etree._Element, text: str) -> etree._Element:
    row = deepcopy(template)
    cells = row.findall(w("tc"))
    for cell in cells:
        for child in list(cell):
            if child.tag != w("tcPr"):
                cell.remove(child)
        cell.append(etree.Element(w("p")))  # every cell needs a paragraph
    first = cells[0].find(w("p")) if cells else None
    if first is not None:
        run = etree.SubElement(first, w("r"))
        t = etree.SubElement(run, w("t"))
        t.text = text
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return row


def _process(root: etree._Element, lists: Mapping[str, Set[str]], result: RepeatResult) -> bool:
    owner = {name: coll for coll, names in lists.items() for name in names}
    wanted = set(owner)
    changed = False
    rows_of: dict[etree._Element, str] = {}
    for tr in root.iter(w("tr")):
        nested = {n for inner in tr.iter(w("tr")) if inner is not tr for n in _row_names(inner, wanted)}
        names = _row_names(tr, wanted) - nested
        if not names:
            continue
        colls = {owner[n] for n in names}
        if len(colls) > 1:
            result.mixed.append(", ".join(sorted(names)))
            continue
        rows_of[tr] = colls.pop()
    # names not in any row
    in_rows = {n for tr in rows_of for n in _row_names(tr, wanted)}
    for t in root.iter(w("t")):
        text = t.text or ""
        if "b[" not in text:
            continue
        for name in wanted - in_rows:
            if (f'b["{name}"]' in text or f"b['{name}']" in text) and name not in result.outside:
                result.outside.append(name)
    # adjacent rows of the same table bound to the same list form one block
    done: set[etree._Element] = set()
    for tr, coll in rows_of.items():
        if tr in done:
            continue
        block = [tr]
        nxt = tr.getnext()
        while nxt is not None and nxt.tag == w("tr") and rows_of.get(nxt) == coll:
            block.append(nxt)
            nxt = nxt.getnext()
        done.update(block)
        for row in block:
            _mark_merged_cells(row, {n for n in lists[coll] if wants_merge(n)})
        start = _tag_row(block[0], "{%tr for b in " + ROWS_VARIABLE + '["' + coll + '"] %}')
        end = _tag_row(block[0], "{%tr endfor %}")
        block[0].addprevious(start)
        block[-1].addnext(end)
        result.blocks += 1
        changed = True
    return changed


def _mark_merged_cells(row: etree._Element, names: Set[str]) -> None:
    if not names:
        return
    for t in row.iter(w("t")):
        text = t.text or ""
        if any(f'b["{n}"]' in text or f"b['{n}']" in text for n in names) and MERGE_MARK not in text:
            t.text = MERGE_MARK + text


def _cell_text(tc: etree._Element) -> str:
    return "".join(t.text or "" for t in tc.iter(w("t"))).replace(MERGE_MARK, "").strip()


def _grid_cells(tr: etree._Element) -> dict[int, etree._Element]:
    cells: dict[int, etree._Element] = {}
    column = 0
    for tc in tr.findall(w("tc")):
        cells[column] = tc
        span = tc.find(f"{w('tcPr')}/{w('gridSpan')}")
        column += int(span.get(w("val"), "1")) if span is not None else 1
    return cells


def _tc_pr(tc: etree._Element) -> etree._Element:
    pr = tc.find(w("tcPr"))
    if pr is None:
        pr = etree.Element(w("tcPr"))
        tc.insert(0, pr)
    return pr


def _set_vmerge(tc: etree._Element, restart: bool) -> None:
    pr = _tc_pr(tc)
    for old in pr.findall(w("vMerge")):
        pr.remove(old)
    vmerge = etree.Element(w("vMerge"))
    if restart:
        vmerge.set(w("val"), "restart")
    position = 0
    for i, child in enumerate(pr):
        if etree.QName(child).localname in _BEFORE_VMERGE:
            position = i + 1
    pr.insert(position, vmerge)
    if restart and pr.find(w("vAlign")) is None:  # the shared value in the middle, as in print
        valign = etree.Element(w("vAlign"))
        valign.set(w("val"), "center")
        after = next((c for c in pr if etree.QName(c).localname in _AFTER_VALIGN), None)
        if after is not None:
            after.addprevious(valign)
        else:
            pr.append(valign)


def _clear(tc: etree._Element) -> None:
    paragraphs = tc.findall(w("p"))
    for p in paragraphs[1:]:
        tc.remove(p)
    if paragraphs:
        for child in list(paragraphs[0]):
            if child.tag != w("pPr"):
                paragraphs[0].remove(child)
    else:
        tc.append(etree.Element(w("p")))


def _merge_tables(root: etree._Element) -> bool:
    changed = False
    for tbl in root.iter(w("tbl")):
        previous: dict[int, tuple[etree._Element, str, bool]] = {}  # column -> (start cell, text, merged)
        for tr in tbl.findall(w("tr")):
            current: dict[int, tuple[etree._Element, str, bool]] = {}
            for column, tc in _grid_cells(tr).items():
                if not any(MERGE_MARK in (t.text or "") for t in tc.iter(w("t"))):
                    continue
                text = _cell_text(tc)
                above = previous.get(column)
                if above is not None and text and above[1] == text:
                    if not above[2]:
                        _set_vmerge(above[0], restart=True)
                    _set_vmerge(tc, restart=False)
                    _clear(tc)
                    current[column] = (above[0], text, True)
                else:
                    current[column] = (tc, text, False)
                changed = True
            previous = current
    for t in root.iter(w("t")):
        if t.text and MERGE_MARK in t.text:
            t.text = t.text.replace(MERGE_MARK, "")
            changed = True
    return changed


@functools.lru_cache(maxsize=64)
def has_merge_marks(template: bytes) -> bool:
    """The (compiled) template has cells to merge after rendering."""
    mark = MERGE_MARK.encode("utf-8")
    with zipfile.ZipFile(io.BytesIO(template)) as zf:
        return any(mark in zf.read(name) for name in zf.namelist() if _TEXT_PART.match(name))


def merge_identical_cells(path: Path) -> None:
    """After rendering: cells marked with :data:`MERGE_MARK` merge with the cells above them in
    the same column that hold the same text (vertical merge, as in a printed sampling record)."""
    data = path.read_bytes()
    out = io.BytesIO()
    changed = False
    with zipfile.ZipFile(io.BytesIO(data)) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if _TEXT_PART.match(item.filename) and MERGE_MARK.encode("utf-8") in raw:
                root = etree.fromstring(raw, _PARSER)
                if _merge_tables(root):
                    raw = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                    changed = True
            zout.writestr(item, raw)
    if changed:
        path.write_bytes(out.getvalue())


def repeat_rows(data: bytes, lists: Mapping[str, Set[str]]) -> RepeatResult:
    """Wrap the table rows using *lists* ({list path: placeholder names}) in row loops."""
    result = RepeatResult(data)
    if not any(lists.values()):
        return result
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if _TEXT_PART.match(item.filename):
                root = etree.fromstring(raw, _PARSER)
                if _process(root, lists, result):
                    raw = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(item, raw)
    result.data = out.getvalue()
    return result
