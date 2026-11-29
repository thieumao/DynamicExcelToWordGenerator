"""Numbers are written as Excel shows them (cell number formats)."""

import datetime as dt
import pickle

import pytest
from openpyxl import Workbook

from docgen.domain.data import values as V
from docgen.domain.data.excel_format import (
    ExcelFloat,
    ExcelInt,
    excel_format_of,
    format_excel_number,
    with_format,
)
from docgen.domain.diagnostics import Severity
from docgen.domain.profile.io import parse_profile_text
from docgen.infrastructure.excel.loader import WorkbookLoader
from docgen.infrastructure.excel.sources import open_workbook
from docgen.testing.xlsx_builder import inject_cached_values


@pytest.mark.parametrize(
    ("value", "code", "expected"),
    [
        (4.760000000000001, "0.00", "4,76"),
        (2328216.497, "0.000", "2328216,497"),
        (1938.1650000000002, "#,##0.000", "1.938,165"),
        (1300, "#,##0", "1.300"),
        (2, '"Phụ lục kèm theo: Phụ lục số "00', "Phụ lục kèm theo: Phụ lục số 02"),
        (-37.75, "#,##0.00_ ;\\-#,##0.00\\ ", "-37,75"),
        (10.5, "_(* #,##0.0_);_(* \\(#,##0.0\\);_(* \\-_);_(@_)", "10,5"),
        (-10.5, "_(* #,##0.0_);_(* \\(#,##0.0\\);_(* \\-_);_(@_)", "(10,5)"),
        (0, "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \\-_);_(@_)", "-"),
        (11, "00", "11"),
        (7, "00", "07"),
        (4.14, '\\+0.00" m";\\-0.00" m"', "+4,14 m"),
        (10.176991150442479, "_-* #,##0.0\\ _₫_-;\\-* #,##0.0\\ _₫_-;_-* \\-??\\ _₫_-;_-@_-", "10,2"),
        (0.256, "0.0%", "25,6%"),
        (1234567, "#,##0,", "1.235"),
        (1.5, "0.0#", "1,5"),
        (1.25, "0.0#", "1,25"),
        (-5, "0.00", "-5,00"),
        (2.5, "[Red]0.0", "2,5"),
        (1500, "[$€-x-euro2] #,##0", "€ 1.500"),
    ],
)
def test_excel_number_formats(value, code, expected):
    assert format_excel_number(value, code) == expected


@pytest.mark.parametrize("code", ["General", "@", "dd/mm/yyyy", "h:mm", "0.00E+00", "# ?/?", "[>=100]0;0.0"])
def test_unsupported_or_general_formats_fall_back(code):
    assert format_excel_number(12.5, code) is None
    assert with_format(12.5, code) == 12.5
    assert excel_format_of(with_format(12.5, code)) is None


def test_formatted_numbers_behave_like_numbers():
    x = with_format(4.760000000000001, "0.00")
    assert isinstance(x, ExcelFloat) and x == 4.760000000000001 and excel_format_of(x) == "0.00"
    assert type(x + 1) is float  # arithmetic drops the format
    copy = pickle.loads(pickle.dumps(x))  # sent to worker processes
    assert excel_format_of(copy) == "0.00" and copy == x
    n = with_format(40, "#,##0")
    assert isinstance(n, ExcelInt) and n == 40 and hash(n) == hash(40)
    assert excel_format_of(pickle.loads(pickle.dumps(n))) == "#,##0"
    assert with_format(True, "0.00") is True


def test_float_noise_is_removed_by_default():
    assert V.number_to_text(4.760000000000001) == "4.76"
    assert V.number_to_text(2328220.1829999997) == "2328220.183"
    assert V.number_to_text(0.1 + 0.2) == "0.3"
    assert V.number_to_text(1e20) == "100000000000000000000"


def _workbook(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Tên", "Khối lượng", "Tọa độ", "KL xe", "X định vị"])
    for i, (name, volume) in enumerate([("A", 1938.1650000000002), ("B", 45.787)], start=2):
        ws.append([name, volume, 2328216.497 + i, 11, f"=RANDBETWEEN(2,50)/1000+C{i}"])
        ws[f"B{i}"].number_format = "#,##0.000"
        ws[f"C{i}"].number_format = "0.000"
        ws[f"D{i}"].number_format = "dd/mm/yyyy"  # a volume formatted as a date by mistake
    wb.save(path)
    inject_cached_values(path, 1, {"E2": 2328218.52, "E3": 2328219.51})
    return path


def test_loader_keeps_formats_and_reports_suspicious_cells(tmp_path):
    path = _workbook(tmp_path / "w.xlsx")
    prof = parse_profile_text("""
profile: {id: t, name: T}
excel:
  primary: d
  formula_policy: cached_warn
  sheets:
    - id: d
      match: {name: Data}
      columns: [{id: ten, header: Tên}, {id: kl, header: Khối lượng}, {id: td, header: Tọa độ},
                {id: xe, header: KL xe}, {id: xdv, header: X định vị}]
""")
    result = WorkbookLoader(prof.excel, prof.formatting).load(path)
    table = result.dataset.tables["d"]
    assert excel_format_of(table.rows[0][1]) == "#,##0.000"
    assert format_excel_number(table.rows[0][1], excel_format_of(table.rows[0][1])) == "1.938,165"
    assert excel_format_of(table.rows[1][2]) == "0.000"
    assert isinstance(table.rows[0][3], dt.datetime)  # kept as Excel shows it…
    by_code = {i.code: i for i in result.issues}
    shown = by_code["excel.number_as_date"]  # …but reported
    assert shown.severity is Severity.WARNING and shown.params["value"] == "11"
    random = by_code["excel.volatile_formula"]
    assert random.params["function"] == "RANDBETWEEN" and random.params["count"] == 2
    assert random.row == 2 and "X định vị" in random.column


def test_number_formats_and_merged_ranges_are_read_from_the_file(tmp_path):
    path = _workbook(tmp_path / "w.xlsx")
    wb = __import__("openpyxl").load_workbook(path)
    wb["Data"].merge_cells("A5:C5")
    wb["Data"].merge_cells("A6:C6")
    wb.save(path)
    source = open_workbook(path)
    try:
        assert source.number_formats("Data", {1, 2, 0}, 2, 3) == {1: "#,##0.000", 2: "0.000"}
        assert source.cell_formats("Data", {(2, 1), (2, 0)}) == {(2, 1): "#,##0.000"}
        assert source.merged_count("Data") == 2
    finally:
        source.close()
