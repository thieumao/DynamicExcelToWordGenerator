"""Synthetic 'Hồ sơ KCS cọc khoan nhồi' (bored-pile quality records), shaped like a real
contractor workbook but with invented names, companies and figures.

One row of 'DS COC' is one pile; each pile gets its own set of documents (cover, list of
records, request + record + appendix per inspected task). Details that vary in length per pile
live in their own sheets with a 'Tên cọc' column (drilling log, concrete pours, samples) and the
inspection schedule has one row per pile ('Lịch nghiệm thu').

``realistic=True`` adds what real workbooks made for printing one pile at a time contain and
the app must cope with: a 'DATA' sheet mixing 'Label: value' lines with other tables and a
formula that is only right for the pile selected in Excel, print pages computed from other
sheets, random formulas (RANDBETWEEN) and a quantity formatted as a date by mistake.
"""

from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from docgen.testing.xlsx_builder import inject_cached_values, saved_by_excel

WORKBOOK_NAME = "HoSo_CocKhoanNhoi.xlsx"

PROJECT = (
    "Đầu tư xây dựng tuyến đường kết nối khu công nghiệp Mẫu với quốc lộ 99 (giả lập) từ Km0+000 đến Km5+200"
)
PACKAGE = "Gói thầu XL-01"
PACKAGE_TEXT = "Thi công xây dựng đoạn từ Km0+000 - Km5+200"
OWNER = "Công ty TNHH Đầu tư Hạ tầng Mẫu"
SUPERVISOR_COMPANY = "Công ty Cổ phần Tư vấn Giám sát Mẫu"
CONTRACTOR = "Liên danh Công ty Cổ phần Xây dựng Mẫu A – Công ty Cổ phần Hạ tầng Mẫu B"
PLACE = "Xã Mẫu, Tỉnh Mẫu"
SUPERVISOR = ("Nguyễn Văn An", "Tư vấn giám sát viên")
ENGINEER = ("Trần Quốc Bảo", "Cán bộ kỹ thuật")
REQUESTER = "Lê Minh Châu"
LAB = ("Phạm Thị Dung", "Thí nghiệm viên", "Phòng thí nghiệm LAS-XD Mẫu")

# (pier, pile, branch, length, construction day, X design, Y design)
PILES: list[tuple[str, str, str, int, dt.date, float, float]] = [
    ("T5P", "C1", "Phải", 40, dt.date(2026, 8, 20), 2328216.497, 561431.791),
    ("T5P", "C2", "Phải", 40, dt.date(2026, 8, 14), 2328220.138, 561432.448),
    ("T5P", "C3", "Phải", 40, dt.date(2026, 8, 15), 2328223.779, 561433.105),
    ("T6P", "C1", "Phải", 44, dt.date(2026, 8, 24), 2328251.402, 561438.106),
    ("T6P", "C2", "Phải", 44, dt.date(2026, 8, 25), 2328255.043, 561438.763),
    ("T6P", "C3", "Phải", 44, dt.date(2026, 8, 26), 2328258.684, 561439.420),
]
TRUCKS = ["99H-02202", "99H-02706", "99H-00572", "99H-02744", "99F-00202"]

DATE = "dd/mm/yyyy"
TIME = "h:mm"


def pile_name(index: int) -> str:
    pier, pile = PILES[index][0], PILES[index][1]
    return f"{pile}-{pier}"


# ------------------------------------------------------------------ helpers
def _put(ws: Any, ref: str, value: Any, number_format: str | None = None) -> None:
    ws[ref] = value
    if number_format:
        ws[ref].number_format = number_format


def _excel_serial(day: dt.date) -> int:
    return (day - dt.date(1899, 12, 30)).days


# ---------------------------------------------------------------- DS COC
DS_COLUMNS = [
    # (header, number format)
    ("STT", None),
    ("Trụ", None),
    ("Cọc", None),
    ("Tên cọc", None),
    ("Nhánh cầu", None),
    ("Mã cầu (số BB)", None),
    ("Chiều dài cọc L (m)", None),
    ("CĐ đáy bệ (m)", "0.00"),
    ("CĐ mũi cọc TK (m)", "0.00"),
    ("BT cọc C30 TK (m3)", "0.000"),
    ("Thép D>18 (kg)", "#,##0.00"),
    ("Ngày thi công", DATE),
    ("Ngày đổ bê tông", DATE),
    ("X tim cọc TK (m)", "0.000"),
    ("Y tim cọc TK (m)", "0.000"),
    ("CĐ đỉnh vách TT (m)", "0.00"),
    ("Bentonite trước hạ lồng - tỷ trọng", "0.00"),
    ("- độ nhớt (s)", "0.00"),
    ("Bentonite trước đổ BT - tỷ trọng", "0.00"),
    ("- độ nhớt (s)", "0.00"),
    ("BT thực tế (m3)", "0.00"),
]
TRUCK_COLUMNS = [("BIỂN SỐ", None), ("ĐẾN", TIME), ("ĐỔ", TIME), ("KL", "0.0")]
N_TRUCK_GROUPS = 3


def _ds_coc(wb: Workbook, realistic: bool) -> dict[str, Any]:
    """The pile list; returns {cell: cached value} for its formulas."""
    ws = wb.create_sheet("DS COC")
    ws["A1"] = "DANH SÁCH CỌC KHOAN NHỒI - HỒ SƠ KCS (GIẢ LẬP)"
    ws.merge_cells("A1:L1")
    ws["A3"] = "SỐ LIỆU THIẾT KẾ / KẾ HOẠCH"
    ws.merge_cells("A3:M3")
    ws["N3"] = "SỐ LIỆU THỰC TẾ HIỆN TRƯỜNG (NHẬP)"
    first_truck = len(DS_COLUMNS) + 1
    for g in range(N_TRUCK_GROUPS):
        ws.cell(4, first_truck + g * len(TRUCK_COLUMNS), f"Xe {g + 1}")
    headers = list(DS_COLUMNS) + TRUCK_COLUMNS * N_TRUCK_GROUPS
    for c, (header, _) in enumerate(headers, start=1):
        ws.cell(5, c, header)
    cached: dict[str, Any] = {}
    for i, (pier, pile, branch, length, day, x, y) in enumerate(PILES):
        r = 6 + i
        rnd = (i * 37) % 11  # deterministic 'measurements'
        values: list[Any] = [
            i + 1,
            pier,
            pile,
            f'=C{r}&"-"&B{r}',
            branch,
            "CAU19P",
            length,
            2,
            f"=H{r}-G{r}",
            {40: 45.787, 44: 50.367, 45: 51.512}[length],
            {40: 3234.63, 44: 3558.093, 45: 3638.96}[length],
            day,
            f"=L{r}+1",
            x,
            y,
            4.5 + rnd / 100,
            1.05,
            18.09 + rnd / 100,
            1.07,
            18.5,
            48 + rnd % 3,
        ]
        for g in range(N_TRUCK_GROUPS):
            arrive = dt.time(15 + g, 45 - 10 * g)
            pour = dt.time(15 + g, 50 - 10 * g)
            values += [TRUCKS[(i + g) % len(TRUCKS)], arrive, pour, 11.0 + g * 0.5]
        for c, ((_, fmt), value) in enumerate(zip(headers, values, strict=True), start=1):
            ref = f"{get_column_letter(c)}{r}"
            _put(ws, ref, value, fmt)
        cached[f"D{r}"] = pile_name(i)
        cached[f"I{r}"] = 2 - length
        cached[f"M{r}"] = _excel_serial(day + dt.timedelta(days=1))
        if realistic:
            # a 'measured' value produced by a random formula, and a volume shown as a date
            extra = len(headers) + 1
            ws.cell(5, extra, "X định vị TT (m)")
            ref = f"{get_column_letter(extra)}{r}"
            _put(ws, ref, f"=RANDBETWEEN(2,50)/1000+N{r}", "0.000")
            cached[ref] = round(x + (rnd + 2) / 1000, 3)
            ws.cell(5, extra + 1, "KL xe cuối (m3)")
            _put(ws, f"{get_column_letter(extra + 1)}{r}", 4.5, DATE)
    return cached


# ----------------------------------------------------- general information
def _thong_tin_chung(wb: Workbook) -> None:
    ws = wb.create_sheet("Thông tin chung")
    rows = [
        ("THÔNG TIN CHUNG CỦA HỒ SƠ", None),
        (None, None),
        ("Dự án", PROJECT),
        ("Gói thầu", f"{PACKAGE}: {PACKAGE_TEXT}"),
        ("Công trình", "Cầu Km2+150 nhánh Phải"),
        ("Địa điểm xây dựng", PLACE),
        ("Chủ đầu tư", OWNER),
        ("Tư vấn giám sát", SUPERVISOR_COMPANY),
        ("Nhà thầu thi công", CONTRACTOR),
        ("Họ tên tư vấn giám sát", SUPERVISOR[0]),
        ("Chức vụ tư vấn giám sát", SUPERVISOR[1]),
        ("Họ tên cán bộ kỹ thuật", ENGINEER[0]),
        ("Chức vụ cán bộ kỹ thuật", ENGINEER[1]),
        ("Người ký phiếu yêu cầu", REQUESTER),
        ("Đơn vị thí nghiệm", LAB[2]),
        ("Họ tên thí nghiệm viên", LAB[0]),
    ]
    for r, (label, value) in enumerate(rows, start=1):
        if label:
            ws.cell(r, 1, label)
        if value is not None:
            ws.cell(r, 2, value)


def _data_sheet(wb: Workbook) -> dict[str, Any]:
    """Like the 'DATA' sheet of real workbooks: label lines, a pile selector, per-pile formulas,
    signers by block and a list of trucks."""
    ws = wb.create_sheet("DATA")
    ws["B2"], ws["C2"] = "Dự án: ", PROJECT
    ws["G2"], ws["H2"] = "CHỌN CỌC (STT) ►", 1
    ws["B4"], ws["C4"] = f"{PACKAGE}: ", PACKAGE_TEXT
    ws["B5"] = "Lý trình: "
    ws["C5"] = "=\"Cầu Km2+150 nhánh \"&INDEX('DS COC'!$E$6:$E$11,DATA!$H$2)"
    ws["B7"], ws["C7"] = "Hạng mục: ", "Cọc khoan nhồi"
    ws["B8"], ws["C8"] = "Địa điểm xây dựng: ", PLACE
    ws["A11"], ws["C11"] = "ĐẠI DIỆN TƯ VẤN GIÁM SÁT", SUPERVISOR_COMPANY
    ws["B12"], ws["C12"] = SUPERVISOR
    ws["A14"], ws["C14"] = "ĐẠI DIỆN NHÀ THẦU THI CÔNG", CONTRACTOR
    ws["B15"], ws["C15"] = ENGINEER
    ws["B19"] = "=INDEX('DS COC'!$B$6:$B$11,DATA!$H$2)"
    ws["C19"] = '=D19&"-"&B19'
    ws["D19"] = "=INDEX('DS COC'!$C$6:$C$11,DATA!$H$2)"
    for k, plate in enumerate(TRUCKS * 3):
        ws.cell(19 + k, 11, plate)
    return {"C5": "Cầu Km2+150 nhánh Phải", "B19": "T5P", "C19": "C1-T5P", "D19": "C1"}


def _print_page(wb: Workbook) -> dict[str, Any]:
    """A page computed for the selected pile only (like 'LIST'): to be left aside."""
    ws = wb.create_sheet("LIST")
    ws["B3"] = "DANH MỤC BIÊN BẢN KIỂM TRA/ NGHIỆM THU"
    ws["A7"], ws["B7"], ws["E7"], ws["M7"] = "STT", "Biên bản số", "Nội dung", "Ngày nghiệm thu"
    cached: dict[str, Any] = {}
    for k in range(8):
        r = 8 + k
        ws[f"A{r}"] = k + 1
        ws[f"B{r}"] = f'="CVXD/CKN/"&DATA!$C$19&"-{k + 1:02d}"'
        ws[f"E{r}"] = f'="Biên bản NTCVXD số {k + 1} cọc "&DATA!$C$19'
        ws[f"M{r}"] = "=INDEX('DS COC'!$L$6:$L$11,DATA!$H$2)"
        ws[f"M{r}"].number_format = DATE
        cached[f"B{r}"] = f"CVXD/CKN/C1-T5P-{k + 1:02d}"
        cached[f"E{r}"] = f"Biên bản NTCVXD số {k + 1} cọc C1-T5P"
        cached[f"M{r}"] = _excel_serial(PILES[0][4])
        ws.merge_cells(f"B{r}:D{r}")
        ws.merge_cells(f"E{r}:L{r}")
    ws.merge_cells("B3:S3")
    return cached


# --------------------------------------------------- per-pile detail tables
def _schedule(wb: Workbook) -> None:
    """One row per pile: date, start/end time and request number of each inspection."""
    ws = wb.create_sheet("Lịch nghiệm thu")
    tasks = ["BB01", "BB02", "BB05", "BB10"]
    headers = ["Tên cọc"]
    for task in tasks:
        headers += [f"{task} Ngày", f"{task} Giờ bắt đầu", f"{task} Giờ kết thúc", f"{task} Số phiếu yêu cầu"]
    ws.append(headers)
    for i, (_, _, _, _, day, _, _) in enumerate(PILES):
        row: list[Any] = [pile_name(i)]
        for t, task in enumerate(tasks):
            when = day if task != "BB10" else day + dt.timedelta(days=1)
            start = dt.time(13 + t, 20)
            end = dt.time(13 + t, 35)
            row += [when, start, end, f"{when.day}{when.month}-{t + 1}/{when.year}/PYC/{pile_name(i)}"]
        ws.append(row)
    for r in range(2, len(PILES) + 2):
        for t in range(len(tasks)):
            base = 2 + t * 4
            ws.cell(r, base).number_format = DATE
            ws.cell(r, base + 1).number_format = TIME
            ws.cell(r, base + 2).number_format = TIME


def _drilling_log(wb: Workbook) -> None:
    ws = wb.create_sheet("Nhật ký khoan")
    ws.append(
        [
            "Tên cọc",
            "Ngày",
            "Từ giờ",
            "Đến giờ",
            "Cao độ từ (m)",
            "Cao độ đến (m)",
            "Lớp TK",
            "Lớp TT",
            "Mô tả",
        ]
    )
    layers = [
        ("D", "Đường hiện hữu", 2.83),
        ("2", "Sét ít dẻo, xám nâu", -2.77),
        ("3", "Cát lẫn bụi, xám vàng", -7.37),
        ("4", "Sét ít dẻo lẫn sạn", -13.37),
        ("6", "Cát lẫn bụi, chặt vừa", -33.77),
        ("7a", "Cát sạn lẫn cuội sỏi", -38.0),
    ]
    for i, (_, _, _, length, day, _, _) in enumerate(PILES):
        top = 4.5
        count = 4 if i % 2 else 6  # piles have logs of different length
        for k in range(count):
            code, text, bottom = layers[k]
            bottom = bottom if k < count - 1 else 2 - length
            ws.append(
                [pile_name(i), day, dt.time(7 + k, 0), dt.time(8 + k, 0), top, bottom, code, code, text]
            )
            top = bottom
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 2).number_format = DATE
        ws.cell(r, 3).number_format = TIME
        ws.cell(r, 4).number_format = TIME
        ws.cell(r, 5).number_format = "0.00"
        ws.cell(r, 6).number_format = "0.00"


def _pours(wb: Workbook) -> None:
    ws = wb.create_sheet("Đổ bê tông")
    ws.append(
        [
            "Tên cọc",
            "Xe số",
            "Biển số xe",
            "Giờ đến",
            "Chờ (phút)",
            "Giờ đổ",
            "Độ sụt (cm)",
            "Nhiệt độ (°C)",
            "Thể tích (m3)",
            "CĐ ống đổ (m)",
            "CĐ bê tông (m)",
            "Số mẫu",
            "Thể tích lũy kế (m3)",
            "CĐ BT lý thuyết (m)",
        ]
    )
    for i in range(len(PILES)):
        trucks = 5 if i % 2 == 0 else 4
        level = -38.0
        total = 0.0
        for k in range(trucks):
            volume = 11.0 if k < trucks - 1 else 4.5
            level += volume * 0.86
            total += volume
            ws.append(
                [
                    pile_name(i),
                    k + 1,
                    TRUCKS[(i + k) % len(TRUCKS)],
                    dt.time(15 + k // 2, (45 + 10 * k) % 60),
                    5 + 5 * (k % 3),
                    dt.time(15 + (k + 1) // 2, (50 + 10 * k) % 60),
                    18 + k % 3,
                    26 + k % 2,
                    volume,
                    level - 9.5,
                    level,
                    3 if k < trucks - 1 else 2,
                    total,
                    round(-38.0 + total * 0.9, 2),
                ]
            )
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 4).number_format = TIME
        ws.cell(r, 6).number_format = TIME
        ws.cell(r, 9).number_format = "0.0"
        ws.cell(r, 10).number_format = "#,##0.00_ ;\\-#,##0.00\\ "
        ws.cell(r, 11).number_format = "#,##0.00_ ;\\-#,##0.00\\ "
        ws.cell(r, 13).number_format = "0.0"
        ws.cell(r, 14).number_format = "0.00"


def _samples(wb: Workbook) -> None:
    ws = wb.create_sheet("Lấy mẫu")
    ws.append(["Tên cọc", "Ký hiệu mẫu", "Vị trí lấy mẫu", "Đơn vị", "Số lượng", "Yêu cầu thí nghiệm"])
    for i in range(len(PILES)):
        count = 14 if i % 2 == 0 else 11
        name = pile_name(i).replace("-", " ")
        for k in range(count):
            ws.append(
                [pile_name(i), f"{name}-{k + 1}", TRUCKS[(i + k // 3) % len(TRUCKS)], "BT Mẫu", 1, "C30(1)"]
            )


def _rebar(wb: Workbook) -> None:
    """Rebar schedule by pile length (a detail table keyed by 'Chiều dài cọc L (m)')."""
    ws = wb.create_sheet("Bảng thép")
    ws.append(
        [
            "STT",
            "Chiều dài cọc L (m)",
            "Ký hiệu",
            "Đường kính",
            "Chiều dài (mm)",
            "Số lượng",
            "Khối lượng (kg)",
        ]
    )
    n = 0
    for length in (40, 44, 45):
        for k, (mark, diameter) in enumerate((("P1A", 25), ("P1B", 25), ("P2", 25), ("P3", 16), ("P4", 10))):
            n += 1
            pieces = 10 if diameter == 25 else 24
            each = 10700 + 100 * k + (400 if length == 44 else 0)
            weight = round(pieces * each / 1000 * {25: 3.85, 16: 1.58, 10: 0.617}[diameter], 2)
            ws.append([n, length, mark, diameter, each, pieces, weight])
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 5).number_format = "#,##0"
        ws.cell(r, 7).number_format = "#,##0.00"


# ------------------------------------------------------------------ public
def write_workbook(path: Path, *, realistic: bool = False) -> Path:
    """Write the synthetic workbook; formulas carry cached results like a file saved by Excel."""
    wb = Workbook()
    default = wb.active
    if default is not None:
        wb.remove(default)
    guide = wb.create_sheet("HUONG DAN")
    guide["A1"] = "Hồ sơ KCS cọc khoan nhồi (giả lập): mỗi dòng của sheet DS COC là một cọc."
    guide.sheet_state = "hidden"
    cached_ds = _ds_coc(wb, realistic)
    _thong_tin_chung(wb)
    cached_data: dict[str, Any] = {}
    cached_list: dict[str, Any] = {}
    if realistic:
        cached_data = _data_sheet(wb)
        cached_list = _print_page(wb)
    _schedule(wb)
    _drilling_log(wb)
    _pours(wb)
    _samples(wb)
    _rebar(wb)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(path))
    names = wb.sheetnames
    inject_cached_values(path, names.index("DS COC") + 1, cached_ds)
    if realistic:
        inject_cached_values(path, names.index("DATA") + 1, cached_data)
        inject_cached_values(path, names.index("LIST") + 1, cached_list)
    saved_by_excel(path)
    return path


# ------------------------------------------------------------------ Word forms
# Many small Word files, as contractors keep them: their order is the page order of each
# pile's set of documents.
TASKS = {
    "01": (
        "BB01",
        "Kiểm tra máy móc, thiết bị, vật tư thi công cọc khoan nhồi",
        "Chấp nhận nghiệm thu, cho phép sử dụng các loại máy móc thiết bị, vật liệu vào thi công.",
    ),
    "10": (
        "BB10",
        "Kiểm tra công tác đổ bê tông và lấy mẫu bê tông cọc khoan nhồi",
        "Chấp nhận nghiệm thu, cho phép triển khai các công việc xây dựng tiếp theo.",
    ),
}
STANDARDS = (
    "TCVN 4055:2012 Tổ chức thi công",
    "TCVN 9395:2012 Cọc khoan nhồi - Thi công và nghiệm thu",
    "TCVN 5308:1991 Quy phạm kỹ thuật an toàn trong xây dựng",
)


def _word() -> Any:
    from docgen.testing.construction import _document

    return _document()


def _p(doc: Any, text: str = "", **kw: Any) -> Any:
    from docgen.testing.construction import _line

    return _line(doc, text, **kw)


def _cell(table: Any, row: int, col: int, text: str, *, bold: bool = False, center: bool = True) -> None:
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    paragraph = table.cell(row, col).paragraphs[0]
    paragraph.add_run(text).bold = bold
    if center:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER


def cover_template(path: Path) -> None:
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    doc = _word()
    center = WD_ALIGN_PARAGRAPH.CENTER
    _p(doc, "<<CHỦ ĐẦU TƯ>>", bold=True, align=center)
    for _ in range(4):
        _p(doc)
    _p(doc, "DỰ ÁN: <<DỰ ÁN>>", bold=True, align=center)
    _p(doc, "<<GÓI THẦU>>", bold=True, align=center)
    for _ in range(3):
        _p(doc)
    _p(doc, "HỒ SƠ NGHIỆM THU", bold=True, align=center, size=26)
    _p(doc, "HẠNG MỤC: CỌC KHOAN NHỒI - <<CÔNG TRÌNH>>", bold=True, align=center, size=14)
    _p(doc, "CỌC <<CỌC>> - TRỤ <<TRỤ>>", bold=True, align=center, size=18)
    for _ in range(3):
        _p(doc)
    _p(doc, "CHỦ ĐẦU TƯ: <<CHỦ ĐẦU TƯ>>", bold=True)
    _p(doc, "TƯ VẤN GIÁM SÁT: <<TƯ VẤN GIÁM SÁT>>", bold=True)
    _p(doc, "NHÀ THẦU: <<NHÀ THẦU THI CÔNG>>", bold=True)
    for _ in range(4):
        _p(doc)
    _p(doc, "<<ĐỊA ĐIỂM XÂY DỰNG>>, NĂM <<Ngày đổ bê tông năm>>", bold=True, align=center)
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))


def list_template(path: Path) -> None:
    """'Danh mục biên bản': a fixed table, one line per record of the pile."""
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    doc = _word()
    center = WD_ALIGN_PARAGRAPH.CENTER
    _p(doc, "<<DỰ ÁN>>", bold=True, align=center)
    _p(doc, "DANH MỤC BIÊN BẢN KIỂM TRA/NGHIỆM THU", bold=True, align=center, size=14)
    _p(doc, "HẠNG MỤC: CỌC KHOAN NHỒI <<TÊN CỌC>>", bold=True, align=center)
    rows = [("01", "BB01", TASKS["01"][1]), ("10", "BB10", TASKS["10"][1])]
    table = doc.add_table(rows=1 + len(rows), cols=4)
    table.style = "Table Grid"
    for c, title in enumerate(("Biên bản số", "Nội dung", "Ngày nghiệm thu", "Đánh giá")):
        _cell(table, 0, c, title, bold=True)
    for r, (number, code, task) in enumerate(rows, start=1):
        _cell(table, r, 0, f"CVXD/CKN/<<Mã cầu (số BB)>>/<<Tên cọc>>-{number}")
        _cell(table, r, 1, f"Biên bản NTCVXD: {task} <<Tên cọc>>. (Phụ lục số {number})", center=False)
        _cell(table, r, 2, f"<<{code} Ngày>>")
        _cell(table, r, 3, "☑")
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))


def request_template(path: Path, number: str) -> None:
    """'Phiếu yêu cầu nghiệm thu' of one record."""
    from docgen.testing.construction import _national_header, _signatures

    code, task, _ = TASKS[number]
    doc = _word()
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    center = WD_ALIGN_PARAGRAPH.CENTER
    _national_header(doc, f"<<Địa điểm xây dựng>>, <<{code} Ngày hôm trước bằng chữ>>")
    _p(doc, "PHIẾU YÊU CẦU NGHIỆM THU", bold=True, align=center, size=15)
    _p(doc, f"Số: <<{code} Số phiếu yêu cầu>>", bold=True, align=center)
    _p(doc, "Kính gửi: - <<Chủ đầu tư>>.", bold=True)
    _p(doc, "               - <<Tư vấn giám sát>>.", bold=True)
    _p(
        doc,
        "Đề nghị: <<Chủ đầu tư>> và Tư vấn giám sát xem xét kiểm tra hiện trường và nghiệm thu "
        "hạng mục công việc sau:",
    )
    table = doc.add_table(rows=2, cols=4)
    table.style = "Table Grid"
    for c, title in enumerate(("TT", "Thời gian", "Hạng mục", "Địa điểm")):
        _cell(table, 0, c, title, bold=True)
    _cell(table, 1, 0, "1")
    _cell(table, 1, 1, f"<<{code} Giờ bắt đầu h>> ngày <<{code} Ngày>>")
    _cell(table, 1, 2, f"{task} <<Tên cọc>>.")
    _cell(table, 1, 3, "CỌC <<CỌC>> - TRỤ <<TRỤ>>")
    _p(
        doc,
        "Nhà thầu đã thi công đúng theo Hồ sơ thiết kế, chỉ dẫn kỹ thuật được phê duyệt, quy chuẩn kỹ "
        "thuật, tiêu chuẩn áp dụng.",
    )
    _p(doc, "Ý kiến của tư vấn giám sát:   Đồng ý ☑      Không đồng ý ☐")
    _signatures(
        doc,
        ("Ý KIẾN CỦA TƯ VẤN GIÁM SÁT", "<<Họ tên tư vấn giám sát>>"),
        ("NHÀ THẦU THI CÔNG", "<<Người ký phiếu yêu cầu>>"),
    )
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))


def record_template(path: Path, number: str) -> None:
    """'Biên bản nghiệm thu công việc xây dựng' of one record."""
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    from docgen.testing.construction import _signatures

    code, task, conclusion = TASKS[number]
    doc = _word()
    center = WD_ALIGN_PARAGRAPH.CENTER
    head = doc.add_table(rows=1, cols=2)
    _cell(head, 0, 0, "<<CHỦ ĐẦU TƯ>>", bold=True)
    _cell(head, 0, 1, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập - Tự do - Hạnh phúc", bold=True)
    _p(doc, f"<<Địa điểm xây dựng>>, <<{code} Ngày bằng chữ>>", italic=True, align=WD_ALIGN_PARAGRAPH.RIGHT)
    _p(doc, f"BIÊN BẢN SỐ: CVXD/CKN/<<Mã cầu (số BB)>>/<<Tên cọc>>-{number}", bold=True, align=center)
    _p(doc, f"NGHIỆM THU CÔNG VIỆC XÂY DỰNG {task.upper()} <<TÊN CỌC>>.", bold=True, align=center)
    _p(doc, "Dự án: <<Dự án>>")
    _p(doc, "<<Gói thầu>>")
    _p(doc, "Công trình: <<Công trình>>")
    _p(doc, "Địa điểm xây dựng: <<Địa điểm xây dựng>>")
    _p(doc, "Hạng mục: Cọc khoan nhồi <<Tên cọc>>")
    _p(doc, "1. Tên công việc nghiệm thu:", bold=True)
    _p(doc, f"Đối tượng nghiệm thu: {task} <<Tên cọc>>.")
    _p(doc, "2. Thời gian và địa điểm nghiệm thu:", bold=True)
    _p(doc, f"Bắt đầu: <<{code} Giờ bắt đầu giờ phút>> <<{code} Ngày bằng chữ>>", italic=True)
    _p(doc, f"Kết thúc: <<{code} Giờ kết thúc giờ phút>> <<{code} Ngày bằng chữ>>", italic=True)
    _p(doc, "Địa điểm: <<Công trình>> - <<Tên cọc>>", italic=True)
    _p(doc, "3. Thành phần nghiệm thu:", bold=True)
    _p(doc, "3.1. Tư vấn giám sát: <<Tư vấn giám sát>>", bold=True)
    _p(doc, "Ông: <<Họ tên tư vấn giám sát>>          Chức vụ: <<Chức vụ tư vấn giám sát>>")
    _p(doc, "3.2. Nhà thầu thi công: <<Nhà thầu thi công>>", bold=True)
    _p(doc, "Ông: <<Họ tên cán bộ kỹ thuật>>          Chức vụ: <<Chức vụ cán bộ kỹ thuật>>")
    _p(doc, "4. Nội dung kiểm tra:", bold=True)
    _p(doc, "4.1. Về tài liệu làm căn cứ nghiệm thu:", bold=True)
    _p(doc, "- Phiếu yêu cầu nghiệm thu của nhà thầu;")
    _p(doc, "- Tiêu chuẩn, quy chuẩn được áp dụng:")
    for standard in STANDARDS:
        _p(doc, f"      + {standard}")
    _p(doc, "4.2. Về chất lượng công việc xây dựng:", bold=True)
    _p(
        doc,
        "- Chất lượng công việc xây dựng đảm bảo hồ sơ thiết kế, quy chuẩn kỹ thuật và tiêu chuẩn áp dụng.",
    )
    _p(doc, "4.3. Về khối lượng công việc xây dựng:", bold=True)
    _p(doc, f"Phụ lục kèm theo: Phụ lục số {number}")
    _p(doc, "4.4. Các ý kiến khác (nếu có): Không", bold=True)
    _p(doc, "5. Kết luận và kiến nghị:", bold=True)
    _p(doc, f"- {conclusion}")
    _signatures(
        doc,
        ("ĐẠI DIỆN TƯ VẤN GIÁM SÁT", "<<Họ tên tư vấn giám sát>>"),
        ("ĐẠI DIỆN NHÀ THẦU THI CÔNG", "<<Họ tên cán bộ kỹ thuật>>"),
    )
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))


def _appendix_head(doc: Any, number: str, title: str) -> None:
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    center = WD_ALIGN_PARAGRAPH.CENTER
    _p(doc, "<<Dự án>>", bold=True, align=center)
    _p(doc, "<<Gói thầu>>", align=center)
    _p(doc, f"PHỤ LỤC SỐ: {number}", bold=True, align=center)
    _p(
        doc,
        f"(Kèm theo biên bản nghiệm thu số: CVXD/CKN/<<Mã cầu (số BB)>>/<<Tên cọc>>-{number})",
        bold=True,
        align=center,
    )
    _p(doc, f"1. Nội dung kiểm tra: {title}", bold=True)


def _detail_table(doc: Any, headers: list[str], row: list[str], total: list[str] | None = None) -> None:
    """A table whose second row is repeated once per line of a detail sheet."""
    table = doc.add_table(rows=2 + (1 if total else 0), cols=len(headers))
    table.style = "Table Grid"
    for c, title in enumerate(headers):
        _cell(table, 0, c, title, bold=True)
    for c, marker in enumerate(row):
        _cell(table, 1, c, marker)
    for c, text in enumerate(total or []):
        _cell(table, 2, c, text, bold=True)


def _appendix_end(doc: Any) -> None:
    from docgen.testing.construction import _signatures

    _p(doc, "2. Các ý kiến khác (nếu có): Không")
    _p(doc, "3. Kết luận:   ☑ Đồng ý nghiệm thu        ☐ Không đồng ý nghiệm thu", bold=True)
    _signatures(
        doc,
        ("ĐẠI DIỆN TƯ VẤN GIÁM SÁT", "<<Họ tên tư vấn giám sát>>"),
        ("ĐẠI DIỆN NHÀ THẦU THI CÔNG", "<<Họ tên cán bộ kỹ thuật>>"),
    )


def rebar_template(path: Path) -> None:
    """PL04: the rebar schedule of the pile's length."""
    doc = _word()
    _appendix_head(doc, "04", "Lồng cốt thép cọc khoan nhồi <<Tên cọc>> (L = <<Chiều dài cọc L (m)>> m)")
    _detail_table(
        doc,
        ["STT", "Ký hiệu", "Đường kính", "Chiều dài (mm)", "Số lượng", "Khối lượng (kg)"],
        [
            "<<Bảng thép STT>>",
            "<<Ký hiệu>>",
            "<<Đường kính>>",
            "<<Chiều dài (mm)>>",
            "<<Bảng thép Số lượng>>",
            "<<Khối lượng (kg)>>",
        ],
        ["", "Tổng", "", "", "", "<<Tổng Khối lượng (kg)>>"],
    )
    _appendix_end(doc)
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))


def drilling_template(path: Path) -> None:
    """PL05: the drilling log, one table line per line of 'Nhật ký khoan'."""
    doc = _word()
    _appendix_head(doc, "05", "Công tác khoan cọc <<Tên cọc>>")
    _p(doc, "- Cao độ đỉnh ống vách: <<CĐ đỉnh vách TT (m)>> m")
    _p(doc, "- Cao độ mũi cọc thiết kế: <<CĐ mũi cọc TK (m)>> m")
    _detail_table(
        doc,
        [
            "TT",
            "Ngày",
            "Từ giờ",
            "Đến giờ",
            "Cao độ từ (m)",
            "Cao độ đến (m)",
            "Lớp TK",
            "Lớp TT",
            "Mô tả địa chất",
        ],
        [
            "<<Nhật ký khoan STT>>",
            "<<Nhật ký khoan Ngày>>",
            "<<Từ giờ h>>",
            "<<Đến giờ h>>",
            "<<Cao độ từ (m)>>",
            "<<Cao độ đến (m)>>",
            "<<Lớp TK>>",
            "<<Lớp TT>>",
            "<<Mô tả>>",
        ],
    )
    _appendix_end(doc)
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))


CHART_COLUMNS = ["Thể tích lũy kế (m3)", "CĐ BT lý thuyết (m)", "CĐ bê tông (m)"]


def add_line_chart(doc: Any, title: str, columns: list[str], rows: list[list[float]]) -> None:
    """A Word line (XY) chart with its embedded data, as Insert → Chart makes it: the first
    column gives the X values, the next ones the series."""
    import io as _io

    from docx.opc.constants import CONTENT_TYPE as CT
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.opc.packuri import PackURI
    from docx.opc.part import Part
    from docx.oxml import parse_xml

    data = Workbook()
    sheet = data.active
    assert sheet is not None
    sheet.title = "Sheet1"
    sheet.append(columns)
    for row in rows:
        sheet.append(row)
    blob = _io.BytesIO()
    data.save(blob)
    package = doc.part.package
    count = len([p for p in package.iter_parts() if str(p.partname).startswith("/word/charts/chart")]) + 1
    embedded = Part(
        PackURI(f"/word/embeddings/Microsoft_Excel_Worksheet{count}.xlsx"),
        CT.SML_SHEET,
        blob.getvalue(),
        package,
    )

    def cache(values: list[Any], numeric: bool = True) -> str:
        points = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(values))
        head = "<c:formatCode>General</c:formatCode>" if numeric else ""
        tag = "numCache" if numeric else "strCache"
        return f'<c:{tag}>{head}<c:ptCount val="{len(values)}"/>{points}</c:{tag}>'

    last = len(rows) + 1
    series = ""
    for k, name in enumerate(columns[1:], start=1):
        letter = chr(65 + k)
        series += (
            f'<c:ser><c:idx val="{k - 1}"/><c:order val="{k - 1}"/>'
            f"<c:tx><c:strRef><c:f>Sheet1!${letter}$1</c:f>{cache([name], numeric=False)}</c:strRef></c:tx>"
            f'<c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>'
            f"<c:xVal><c:numRef><c:f>Sheet1!$A$2:$A${last}</c:f>{cache([r[0] for r in rows])}"
            "</c:numRef></c:xVal>"
            f"<c:yVal><c:numRef><c:f>Sheet1!${letter}$2:${letter}${last}</c:f>{cache([r[k] for r in rows])}"
            f'</c:numRef></c:yVal><c:smooth val="0"/></c:ser>'
        )
    axis = (
        '<c:valAx><c:axId val="{id}"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
        '<c:delete val="0"/><c:axPos val="{pos}"/><c:majorGridlines/>'
        "<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>{title}</a:t></a:r></a:p></c:rich></c:tx>"
        '<c:overlay val="0"/></c:title><c:numFmt formatCode="General" sourceLinked="1"/>'
        '<c:tickLblPos val="nextTo"/><c:crossAx val="{cross}"/><c:crosses val="autoZero"/>'
        '<c:crossBetween val="midCat"/></c:valAx>'
    )
    xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<c:roundedCorners val="0"/><c:chart>'
        f"<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>{title}</a:t></a:r></a:p></c:rich></c:tx>"
        '<c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>'
        '<c:plotArea><c:layout/><c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>'
        f'{series}<c:axId val="501"/><c:axId val="502"/></c:scatterChart>'
        + axis.format(id=501, pos="b", title=columns[0], cross=502)
        + axis.format(id=502, pos="l", title="Cao độ bê tông (m)", cross=501)
        + '</c:plotArea><c:legend><c:legendPos val="t"/><c:overlay val="0"/></c:legend>'
        '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>'
        '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>'
    )
    chart = Part(PackURI(f"/word/charts/chart{count}.xml"), CT.DML_CHART, xml.encode("utf-8"), package)
    assert chart.relate_to(embedded, RT.PACKAGE) == "rId1"
    rid = doc.part.relate_to(chart, RT.CHART)
    paragraph = doc.add_paragraph()
    run = paragraph.add_run()
    run._r.append(
        parse_xml(
            '<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="5400000" cy="2160000"/>'
            f'<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="{900 + count}" name="Biểu đồ {count}"/>'
            "<wp:cNvGraphicFramePr/><a:graphic>"
            '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
            f'<c:chart r:id="{rid}"/></a:graphicData></a:graphic></wp:inline></w:drawing>'
        )
    )


def pour_template(path: Path) -> None:
    """PL10: concrete pour, one line per truck and the totals."""
    doc = _word()
    _appendix_head(doc, "10", "Theo dõi đổ bê tông và lấy mẫu bê tông")
    _p(doc, "- Khối lượng bê tông thiết kế: <<BT cọc C30 TK (m3)>> m3")
    _p(doc, "- Khối lượng bê tông thực tế: <<BT thực tế (m3)>> m3")
    _p(doc, "- Biện pháp và cấp bê tông: <<Số dòng Đổ bê tông>> xe mix")
    _detail_table(
        doc,
        [
            "Số xe",
            "Biển số",
            "Đến",
            "Chờ (phút)",
            "Đổ",
            "Độ sụt (cm)",
            "Nhiệt độ (°C)",
            "Thể tích (m3)",
            "CĐ ống đổ (m)",
            "CĐ BT (m)",
            "Số mẫu",
        ],
        [
            "<<Xe số>>",
            "<<Biển số xe>>",
            "<<Giờ đến h>>",
            "<<Chờ (phút)>>",
            "<<Giờ đổ h>>",
            "<<Độ sụt (cm)>>",
            "<<Nhiệt độ (°C)>>",
            "<<Thể tích (m3)>>",
            "<<CĐ ống đổ (m)>>",
            "<<CĐ bê tông (m)>>",
            "<<Số mẫu>>",
        ],
        ["Tổng", "", "", "", "", "", "", "<<Tổng Thể tích (m3)>>", "", "", "<<Tổng Số mẫu>>"],
    )
    # the chart is drawn with the pile's trucks (its data columns are named like the sheet's)
    add_line_chart(doc, "Thể tích bê tông", CHART_COLUMNS, [[0, -38.0, -38.0], [11, -28.1, -28.54]])
    _appendix_end(doc)
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))


def samples_template(path: Path) -> None:
    """Biên bản lấy mẫu bê tông: one line per sample."""
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    from docgen.testing.construction import _signatures

    doc = _word()
    center = WD_ALIGN_PARAGRAPH.CENTER
    _p(doc, "Phiếu yêu cầu <<BB10 Số phiếu yêu cầu>>", italic=True, align=center)
    _p(doc, "BIÊN BẢN LẤY MẪU BÊ TÔNG XI MĂNG", bold=True, align=center, size=14)
    _p(doc, "1. Dự án: <<Dự án>>")
    _p(doc, "2. Hạng mục: Bê tông CKN <<Tên cọc>>")
    _p(doc, "Ngày lấy mẫu: <<BB10 Ngày bằng chữ>>")
    _p(doc, "Đơn vị thí nghiệm: <<Đơn vị thí nghiệm>> – Ông (bà): <<Họ tên thí nghiệm viên>>")
    _detail_table(
        doc,
        ["Stt", "Ký hiệu mẫu", "Vị trí lấy mẫu", "Đơn vị", "Số lượng", "Yêu cầu thí nghiệm"],
        [
            "<<Lấy mẫu STT>>",
            "<<Ký hiệu mẫu>>",
            "<<Vị trí lấy mẫu (gộp ô)>>",
            "<<Đơn vị>>",
            "<<Lấy mẫu Số lượng>>",
            "<<Yêu cầu thí nghiệm>>",
        ],
    )
    _signatures(
        doc,
        ("ĐƠN VỊ THI CÔNG", "<<Họ tên cán bộ kỹ thuật>>"),
        ("TƯ VẤN GIÁM SÁT", "<<Họ tên tư vấn giám sát>>"),
    )
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))


TEMPLATE_DIR = "templates"


def write_templates(directory: Path) -> list[Path]:
    """The Word forms of one pile's set of documents, named in page order."""
    folder = directory / TEMPLATE_DIR
    files = [
        (folder / "00 - Bia.docx", cover_template),
        (folder / "01 - Danh muc bien ban.docx", list_template),
        (folder / "02 - PYC 01.docx", lambda p: request_template(p, "01")),
        (folder / "03 - BB 01.docx", lambda p: record_template(p, "01")),
        (folder / "10 - PL 04.docx", rebar_template),
        (folder / "11 - PL 05.docx", drilling_template),
        (folder / "20 - PYC 10.docx", lambda p: request_template(p, "10")),
        (folder / "21 - BB 10.docx", lambda p: record_template(p, "10")),
        (folder / "22 - PL 10.docx", pour_template),
        (folder / "23 - BB lay mau.docx", samples_template),
    ]
    for path, make in files:
        make(path)
    return [path for path, _ in files]


KIT_ID = "ho_so_coc_khoan_nhoi"
KIT_NAME = "Hồ sơ KCS cọc khoan nhồi (mẫu)"
PROFILE_FILE = "profile_coc_khoan_nhoi.yaml"


def build_kit_profile(directory: Path, workbook: Path, files: list[Path]) -> Any:
    """The profile made by the quick-start wizard from the kit's Excel and Word files, with the
    suggested matches only (every <<…>> of the kit's forms is found by its name)."""
    from docgen.application import quickstart as q

    analysis = q.analyze_workbook(workbook)
    values = q.value_options(analysis)
    words = []
    for path in files:
        scan = q.scan_word(path)
        words.append(
            q.WordChoice(path.relative_to(directory).as_posix(), scan, q.suggest(scan.inputs, values))
        )
    return q.build_profile(
        analysis,
        words,
        profile_id=KIT_ID,
        name=KIT_NAME,
        one_file_per_row=True,
        separate_files=True,
        combined=False,
    )


def write_kit(directory: Path) -> tuple[Path, Path]:
    """Excel, Word forms and profile of the bored-pile kit; returns (profile file, workbook)."""
    from docgen.domain.profile.io import profile_to_text

    workbook = write_workbook(directory / WORKBOOK_NAME)
    files = write_templates(directory)
    profile = build_kit_profile(directory, workbook, files)
    target = directory / PROFILE_FILE
    target.write_text(profile_to_text(profile), encoding="utf-8")
    return target, workbook
