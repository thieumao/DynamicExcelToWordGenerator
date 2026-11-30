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

import io
import re
import zipfile
from collections.abc import Mapping, Set
from copy import deepcopy
from dataclasses import dataclass, field

from lxml import etree

from docgen.infrastructure.word.markers import w

_TEXT_PART = re.compile(r"^word/(document|header\d*|footer\d*)\.xml$")
_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
ROWS_VARIABLE = "b_rows"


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
        start = _tag_row(block[0], "{%tr for b in " + ROWS_VARIABLE + '["' + coll + '"] %}')
        end = _tag_row(block[0], "{%tr endfor %}")
        block[0].addprevious(start)
        block[-1].addnext(end)
        result.blocks += 1
        changed = True
    return changed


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
