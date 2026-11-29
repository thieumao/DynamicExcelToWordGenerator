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

from docgen.testing.xlsx_builder import inject_cached_values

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
            {40: 45.787, 44: 50.367}[length],
            {40: 3234.63, 44: 3558.093}[length],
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
        ]
    )
    for i in range(len(PILES)):
        trucks = 5 if i % 2 == 0 else 4
        level = -38.0
        for k in range(trucks):
            volume = 11.0 if k < trucks - 1 else 4.5
            level += volume * 0.86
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
                ]
            )
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 4).number_format = TIME
        ws.cell(r, 6).number_format = TIME
        ws.cell(r, 9).number_format = "0.0"
        ws.cell(r, 10).number_format = "#,##0.00_ ;\\-#,##0.00\\ "
        ws.cell(r, 11).number_format = "#,##0.00_ ;\\-#,##0.00\\ "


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
    for length in (40, 44):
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
    return path
