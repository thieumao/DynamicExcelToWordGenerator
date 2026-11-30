"""Charts in Word forms drawn with each document's rows (cached values + embedded data)."""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from docx import Document
from openpyxl import load_workbook

from docgen.domain.data.excel_format import with_format
from docgen.infrastructure.word.charts import find_charts, refresh_charts
from docgen.testing.coc_khoan_nhoi import CHART_COLUMNS, add_line_chart


def _form(path: Path, columns: list[str] = CHART_COLUMNS) -> Path:
    doc = Document()
    doc.add_paragraph("Biểu đồ đổ bê tông")
    add_line_chart(doc, "Thể tích bê tông", columns, [[0, -38.0, -38.0], [11, -28.1, -28.54]])
    doc.save(str(path))
    return path


def test_charts_are_found_with_their_data_columns(tmp_path):
    (chart,) = find_charts(_form(tmp_path / "a.docx").read_bytes())
    assert (
        chart.part == "word/charts/chart1.xml"
        and chart.embedded == "word/embeddings/Microsoft_Excel_Worksheet1.xlsx"
    )
    assert chart.headers == CHART_COLUMNS and chart.series == CHART_COLUMNS[1:]
    assert chart.name == "Biểu đồ 1: Thể tích bê tông"


def test_numbers_and_ranges_follow_the_rows(tmp_path):
    path = _form(tmp_path / "a.docx")
    columns = [
        [with_format(v, "0.0") for v in (11.0, 22.0, 33.0, 44.0, 48.5)],
        [-28.1, -18.2, -8.3, 1.6, 5.65],
        [-28.54, -19.08, -9.62, -0.16, 3.71],
    ]
    assert refresh_charts(path, {"word/charts/chart1.xml": {"columns": columns}}) == []
    with zipfile.ZipFile(path) as zf:
        xml = zf.read("word/charts/chart1.xml").decode()
        sheet = load_workbook(io.BytesIO(zf.read("word/embeddings/Microsoft_Excel_Worksheet1.xlsx"))).active
    assert re.findall(r"<c:f>([^<]*)</c:f>", xml) == [
        "Sheet1!$B$1",
        "Sheet1!$A$2:$A$6",
        "Sheet1!$B$2:$B$6",
        "Sheet1!$C$1",
        "Sheet1!$A$2:$A$6",
        "Sheet1!$C$2:$C$6",
    ]
    assert re.findall(r'<c:ptCount val="(\d+)"', xml) == ["1", "5", "5", "1", "5", "5"]
    assert "<c:formatCode>0.0</c:formatCode>" in xml  # the X values keep their Excel format
    assert "<c:v>48.5</c:v>" in xml and "<c:v>3.71</c:v>" in xml
    assert "Thể tích bê tông" in xml and 'scatterStyle val="lineMarker"' in xml  # the look is kept
    assert [c.value for c in sheet[1]] == CHART_COLUMNS
    assert [sheet.cell(r, 1).value for r in range(2, 7)] == [11.0, 22.0, 33.0, 44.0, 48.5]
    assert sheet.cell(6, 3).value == 3.71 and sheet.max_row == 6  # 'Edit Data' shows the same rows


def test_other_charts_and_bad_data_leave_the_document_valid(tmp_path):
    path = _form(tmp_path / "a.docx")
    before = path.read_bytes()
    assert refresh_charts(path, {"word/charts/chart9.xml": {"columns": [[1], [2]]}}) == []
    assert refresh_charts(path, {"word/charts/chart1.xml": {"columns": [[1, 2]]}}) == []  # no series
    with zipfile.ZipFile(path) as zf, zipfile.ZipFile(io.BytesIO(before)) as old:
        assert zf.read("word/charts/chart1.xml") == old.read("word/charts/chart1.xml")
    # labels instead of numbers: written as text categories, nothing lost
    assert (
        refresh_charts(path, {"word/charts/chart1.xml": {"columns": [["a", "b"], [1, None], [2, 3]]}}) == []
    )
    xml = zipfile.ZipFile(path).read("word/charts/chart1.xml").decode()
    assert "<c:strCache>" in xml and '<c:ptCount val="2"/>' in xml
    Document(str(path))  # still opens
