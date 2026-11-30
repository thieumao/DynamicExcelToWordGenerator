"""Bored-pile quality records ('Hồ sơ KCS cọc khoan nhồi'), shaped like a real contractor
workbook: the wizard must find the pile list, the general information and the schedule, and the
documents must show numbers, dates and times as the contractor writes them."""

from __future__ import annotations

import shutil
import zipfile
from pathlib import Path

import pytest
from docx import Document
from lxml import etree

from docgen.application import quickstart as q
from docgen.application.generation.job import GenerationRequest
from docgen.application.generation.service import DocumentGenerationService
from docgen.domain.diagnostics import Severity
from docgen.domain.profile.io import parse_profile_text, profile_to_text
from docgen.domain.profile.validator import validate_profile
from docgen.testing.coc_khoan_nhoi import write_workbook

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def text_of(path: Path) -> str:
    root = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
    return "\n".join("".join(t.text or "" for t in p.iter(W + "t")) for p in root.iter(W + "p"))


def test_wizard_finds_the_pile_list_in_a_workbook_made_for_printing(tmp_path):
    analysis = q.analyze_workbook(write_workbook(tmp_path / "hs.xlsx", realistic=True))
    roles = {s.name: s.role for s in analysis.sheets}
    assert roles["DS COC"] == q.ROLE_LIST  # 6 piles, not the 75 samples nor the print page
    assert roles["Thông tin chung"] == q.ROLE_INFO
    assert roles["DATA"] == q.ROLE_INFO  # 'Dự án:' lines beside other tables
    assert roles["LIST"] == q.ROLE_IGNORE  # a page computed for the selected pile
    assert roles["Lịch nghiệm thu"] == q.ROLE_LOOKUP
    for detail in ("Nhật ký khoan", "Đổ bê tông", "Lấy mẫu", "Bảng thép"):
        assert roles[detail] != q.ROLE_LIST
    data = next(s for s in analysis.sheets if s.name == "DATA")
    assert data.per_row == ["Lý trình"]  # =INDEX('DS COC'…, DATA!H2): right for one pile only
    assert "Lý trình" not in data.info and data.info["Hạng mục"] == "Cọc khoan nhồi"
    # signers listed as 'name | role' below a title in capitals
    assert data.info["ĐẠI DIỆN TƯ VẤN GIÁM SÁT ▸ Tư vấn giám sát viên"] == "Nguyễn Văn An"
    assert data.info["ĐẠI DIỆN NHÀ THẦU THI CÔNG"].startswith("Liên danh")
    assert data.info_specs["ĐẠI DIỆN NHÀ THẦU THI CÔNG ▸ Cán bộ kỹ thuật"] == {
        "header": "Cán bộ kỹ thuật",
        "section": "ĐẠI DIỆN NHÀ THẦU THI CÔNG",
        "value_side": "left",
    }
    assert any("Bỏ qua 'Lý trình'" in line for line in q.describe(analysis))

    options = {o.label: o for o in q.value_options(analysis)}
    assert options["Xe 2 ▸ BIỂN SỐ"].sample == "99H-02706"  # two-level header
    assert options["Bentonite trước đổ BT - độ nhớt (s)"].sample == "18,50"  # '- độ nhớt (s)'
    assert options["BT cọc C30 TK (m3)"].sample == "45,787"  # the cell format 0.000
    assert options["Thép D>18 (kg)"].sample == "3.234,63"  # #,##0.00
    assert options["Lịch nghiệm thu ▸ BB01 Giờ bắt đầu (08h 30')"].sample == "13h 20'"
    assert options["Lịch nghiệm thu ▸ BB01 Giờ bắt đầu (08 giờ 30 phút)"].sample == "13 giờ 20 phút"
    assert options["Ngày thi công – ngày hôm trước"].sample == "19/08/2026"


def _template(path: Path) -> Path:
    doc = Document()
    for line in (
        "BIÊN BẢN SỐ: CVXD/CKN/<<Mã cầu (số BB)>>/<<Tên cọc>>-01",
        "NGHIỆM THU CÔNG VIỆC XÂY DỰNG CỌC KHOAN NHỒI <<TÊN CỌC>>",
        "Hạng mục: <<Hạng mục>> <<Tên cọc>>",
        "Bắt đầu: <<BB01 Giờ bắt đầu>> <<BB01 Ngày bằng chữ>>",
        "Phiếu yêu cầu ngày <<Ngày thi công hôm trước>>",
        "Bê tông thiết kế: <<BT cọc C30 TK (m3)>> m3; thép: <<Thép D>18 (kg)>> kg",
        "Độ nhớt trước đổ BT: <<Bentonite trước đổ BT - độ nhớt (s)>> s",
        "Xe 2: <<Xe 2 BIỂN SỐ>>",
        "Tư vấn giám sát: <<Tư vấn giám sát viên>> – <<ĐẠI DIỆN TƯ VẤN GIÁM SÁT>>",
    ):
        doc.add_paragraph(line)
    doc.save(str(path))
    return path


def test_documents_from_the_wizard_match_the_contractors_writing(tmp_path):
    workbook = write_workbook(tmp_path / "kit" / "hs.xlsx", realistic=True)
    template = _template(tmp_path / "kit" / "BienBan01.docx")
    analysis = q.analyze_workbook(workbook)
    options = q.value_options(analysis)
    scan = q.scan_word(template)
    bindings = q.suggest(scan.inputs, options)
    assert bindings["Tên cọc"] == "dong.ten_coc"
    assert bindings["TÊN CỌC"] == "dong.ten_coc"
    assert bindings["Xe 2 BIỂN SỐ"] == "dong.xe_2_bien_so"
    words = [q.WordChoice("BienBan01.docx", scan, bindings)]
    q.apply_bindings(words, {(0, "BB01 Giờ bắt đầu"): "tra.ten_coc.bb01_gio_bat_dau_gio_phut"})
    profile = q.build_profile(analysis, words, profile_id="kcs", name="KCS")
    assert not [i for i in validate_profile(profile) if i.severity is Severity.ERROR]
    assert parse_profile_text(profile_to_text(profile)) == profile
    ds = next(s for s in profile.excel.sheets if s.id == q.PRIMARY_ID)
    plates = [c for c in ds.columns if c.header == "BIỂN SỐ"]
    assert [c.position for c in plates] == ["V", "Z", "AD"]  # repeated headers: by column letter

    result = DocumentGenerationService().run(
        GenerationRequest(profile, tmp_path / "kit", workbook, tmp_path / "out")
    )
    assert result.status == "completed", [str(i) for i in result.all_issues()]
    assert len(result.documents) == 6  # one per pile
    text = text_of(Path(result.documents[0]))
    for expected in (
        "BIÊN BẢN SỐ: CVXD/CKN/CAU19P/C1-T5P-01",
        "NGHIỆM THU CÔNG VIỆC XÂY DỰNG CỌC KHOAN NHỒI C1-T5P",
        "Hạng mục: Cọc khoan nhồi C1-T5P",
        "Bắt đầu: 13 giờ 20 phút ngày 20 tháng 08 năm 2026",
        "Phiếu yêu cầu ngày 19/08/2026",
        "Bê tông thiết kế: 45,787 m3; thép: 3.234,63 kg",
        "Độ nhớt trước đổ BT: 18,50 s",
        "Xe 2: 99H-02706",
        "Tư vấn giám sát: Nguyễn Văn An – Công ty Cổ phần Tư vấn Giám sát Mẫu",
    ):
        assert expected in text, (expected, text)
    codes = {i.code for i in result.all_issues()}
    assert "excel.volatile_formula" in codes  # 'X định vị TT' comes from RANDBETWEEN
    assert "excel.number_as_date" in codes  # 'KL xe cuối' 4,5 shown as a date


def test_upper_case_markers_follow_the_value_kind(tmp_path):
    workbook = write_workbook(tmp_path / "hs.xlsx")
    doc = Document()
    doc.add_paragraph("CỌC <<CỌC>> - TRỤ <<TRỤ>>; L = <<CHIỀU DÀI CỌC L (M)>> m; <<NGÀY THI CÔNG BẰNG CHỮ>>")
    doc.save(str(tmp_path / "Bia.docx"))
    analysis = q.analyze_workbook(workbook)
    scan = q.scan_word(tmp_path / "Bia.docx")
    words = [q.WordChoice("Bia.docx", scan, q.suggest(scan.inputs, q.value_options(analysis)))]
    profile = q.build_profile(analysis, words, profile_id="bia", name="Bìa", combined=False)
    bindings = profile.templates[0].bindings
    assert bindings["CỌC"] == "dong.coc_in_hoa"
    assert bindings["NGÀY THI CÔNG BẰNG CHỮ"] == "dong.ngay_thi_cong_bang_chu_in_hoa"
    assert bindings["CHIỀU DÀI CỌC L (M)"] == "dong.chieu_dai_coc_l_m"  # numbers stay numbers
    result = DocumentGenerationService().run(GenerationRequest(profile, tmp_path, workbook, tmp_path / "o"))
    assert result.status == "completed", [str(i) for i in result.all_issues()]
    assert "CỌC C1 - TRỤ T5P; L = 40 m; NGÀY 20 THÁNG 08 NĂM 2026" in text_of(Path(result.documents[0]))


def _wizard_profile(tmp_path: Path, **options):
    """Excel + the pile's Word forms through the wizard, as a user would do it."""
    from docgen.testing.coc_khoan_nhoi import write_templates

    kit = tmp_path / "kit"
    workbook = write_workbook(kit / "HoSo.xlsx")
    files = write_templates(kit)
    analysis = q.analyze_workbook(workbook)
    values = q.value_options(analysis)
    words = []
    for path in files:
        scan = q.scan_word(path)
        words.append(q.WordChoice(f"templates/{path.name}", scan, q.suggest(scan.inputs, values)))
    profile = q.build_profile(analysis, words, profile_id="kcs", name="Hồ sơ KCS", **options)
    return kit, workbook, words, profile


def test_one_file_per_pile_with_every_form_in_order(tmp_path):
    kit, workbook, words, profile = _wizard_profile(tmp_path, separate_files=True, combined=False)
    unmatched = [
        (w.file, i.name)
        for w in words
        for i in w.scan.inputs
        if i.kind == "marker" and i.name not in w.bindings
    ]
    assert unmatched == []  # every <<…>> in the forms found its value by name
    assert profile.generation.output.value == "both"
    result = DocumentGenerationService().run(GenerationRequest(profile, kit, workbook, tmp_path / "out"))
    assert result.status == "completed", [str(i) for i in result.all_issues()]
    out = tmp_path / "out"
    merged = sorted(p.name for p in out.glob("*.docx"))
    assert merged == [
        f"0{i + 1} - {name}.docx"
        for i, name in enumerate(["C1-T5P", "C2-T5P", "C3-T5P", "C1-T6P", "C2-T6P", "C3-T6P"])
    ]
    folder = out / "01 - C1-T5P"
    assert sorted(p.name for p in folder.glob("*.docx")) == [
        "00 - Bia.docx",
        "01 - Danh muc bien ban.docx",
        "02 - PYC 01.docx",
        "03 - BB 01.docx",
        "10 - PL 04.docx",
        "11 - PL 05.docx",
        "20 - PYC 10.docx",
        "21 - BB 10.docx",
        "22 - PL 10.docx",
        "23 - BB lay mau.docx",
    ]
    text = text_of(out / "01 - C1-T5P.docx")
    order = [
        "HỒ SƠ NGHIỆM THU",
        "DANH MỤC BIÊN BẢN KIỂM TRA/NGHIỆM THU",
        "Số: 208-1/2026/PYC/C1-T5P",  # PYC 01
        "BIÊN BẢN SỐ: CVXD/CKN/CAU19P/C1-T5P-01",
        "Số: 218-4/2026/PYC/C1-T5P",  # PYC 10 (the pour, the day after)
        "BIÊN BẢN SỐ: CVXD/CKN/CAU19P/C1-T5P-10",
    ]
    positions = [text.index(t) for t in order]
    assert positions == sorted(positions)  # page order = order of the Word files
    for expected in (
        "CỌC C1 - TRỤ T5P",
        "XÃ MẪU, TỈNH MẪU, NĂM 2026",
        "Xã Mẫu, Tỉnh Mẫu, ngày 19 tháng 08 năm 2026",  # the request: the day before
        "13h 20' ngày 20/08/2026",
        "Bắt đầu: 13 giờ 20 phút ngày 20 tháng 08 năm 2026",
        "NGHIỆM THU CÔNG VIỆC XÂY DỰNG KIỂM TRA MÁY MÓC, THIẾT BỊ, VẬT TƯ THI CÔNG CỌC KHOAN NHỒI C1-T5P.",
        "Ông: Nguyễn Văn An",
    ):
        assert expected in text, expected
    root = etree.fromstring(zipfile.ZipFile(out / "01 - C1-T5P.docx").read("word/document.xml"))
    assert len(list(root.iter(W + "sectPr"))) == 10  # each form keeps its own page setup


def _table_rows(path: Path, index: int = 0) -> list[list[str]]:
    table = Document(str(path)).tables[index]
    return [[cell.text for cell in row.cells] for row in table.rows]


def test_table_rows_repeat_once_per_line_of_each_pile(tmp_path):
    kit, workbook, words, profile = _wizard_profile(tmp_path, separate_files=True, combined=False)
    pl10 = next(t for t in profile.templates if t.file.endswith("22 - PL 10.docx"))
    assert pl10.bindings["Biển số xe"] == "bang.do_be_tong[].bien_so_xe"
    assert pl10.bindings["Tổng Thể tích (m3)"] == "tong.do_be_tong.the_tich_m3"
    assert {c.name for c in profile.collections} == {
        "bang.nhat_ky_khoan",
        "bang.do_be_tong",
        "bang.lay_mau",
        "bang.bang_thep",
    }
    result = DocumentGenerationService().run(GenerationRequest(profile, kit, workbook, tmp_path / "out"))
    assert result.status == "completed", [str(i) for i in result.all_issues()]
    first, second = tmp_path / "out" / "01 - C1-T5P", tmp_path / "out" / "02 - C2-T5P"

    trucks = _table_rows(first / "22 - PL 10.docx")
    assert len(trucks) == 1 + 5 + 1  # header, 5 trucks, total
    assert trucks[1][:5] == ["1", "99H-02202", "15h 45'", "5", "15h 50'"]
    assert trucks[1][7:10] == ["11,0", "-38,04", "-28,54"]  # the cells' Excel formats
    assert trucks[-1][0] == "Tổng" and trucks[-1][7] == "48,5" and trucks[-1][10] == "14"
    assert len(_table_rows(second / "22 - PL 10.docx")) == 1 + 4 + 1  # this pile had 4 trucks
    assert _table_rows(second / "22 - PL 10.docx")[-1][7] == "37,5"
    assert "Biện pháp và cấp bê tông: 5 xe mix" in text_of(first / "22 - PL 10.docx")

    log = _table_rows(first / "11 - PL 05.docx")
    assert [r[0] for r in log[1:]] == ["1", "2", "3", "4", "5", "6"]  # automatic line numbers
    assert log[1][1:4] == ["20/08/2026", "07h 00'", "08h 00'"] and log[-1][8] == "Cát sạn lẫn cuội sỏi"
    assert len(_table_rows(second / "11 - PL 05.docx")) == 1 + 4

    samples = _table_rows(first / "23 - BB lay mau.docx")
    assert len(samples) == 1 + 14 and samples[14][1] == "C1 T5P-14"
    # '<<Vị trí lấy mẫu (gộp ô)>>': the samples of one truck share one cell, as in print
    table = etree.fromstring(zipfile.ZipFile(first / "23 - BB lay mau.docx").read("word/document.xml"))
    merges = [
        (r, m.get(W + "val", "continue"))
        for r, tr in enumerate(next(table.iter(W + "tbl")).findall(W + "tr"))
        for m in tr.iter(W + "vMerge")
    ]
    assert [r for r, kind in merges if kind == "restart"] == [1, 4, 7, 10, 13]  # 5 trucks
    assert len([r for r, kind in merges if kind == "continue"]) == 9
    assert "\ue000" not in zipfile.ZipFile(first / "23 - BB lay mau.docx").read("word/document.xml").decode()
    assert [r[2] for r in samples[1:4]] == ["99H-02202"] * 3
    assert len(_table_rows(second / "23 - BB lay mau.docx")) == 1 + 11

    rebar = _table_rows(first / "10 - PL 04.docx")  # by pile length L = 40
    assert [r[1] for r in rebar[1:-1]] == ["P1A", "P1B", "P2", "P3", "P4"]
    assert rebar[1][3] == "10.700" and rebar[-1][5] == "1.828,89"
    t6p = _table_rows(tmp_path / "out" / "04 - C1-T6P" / "10 - PL 04.docx")  # L = 44
    assert t6p[1][3] == "11.100"


def test_list_values_outside_a_table_row_are_reported(tmp_path):
    kit, workbook, words, profile = _wizard_profile(tmp_path, combined=False)
    doc = Document()
    doc.add_paragraph("Mô tả: <<Mô tả>>")  # a detail column, not in a table row
    doc.save(str(kit / "templates" / "99 - Sai.docx"))
    scan = q.scan_word(kit / "templates" / "99 - Sai.docx")
    analysis = q.analyze_workbook(workbook)
    words = [q.WordChoice("templates/99 - Sai.docx", scan, q.suggest(scan.inputs, q.value_options(analysis)))]
    assert words[0].bindings == {"Mô tả": "bang.nhat_ky_khoan[].mo_ta"}
    profile = q.build_profile(analysis, words, profile_id="sai", name="Sai", combined=False)
    result = DocumentGenerationService().run(GenerationRequest(profile, kit, workbook, tmp_path / "o"))
    issue = next(i for i in result.all_issues() if i.code == "template.list_outside_table")
    assert issue.severity is Severity.ERROR and issue.placeholder == "Mô tả"


def test_pdf_needs_word_or_libreoffice(tmp_path):
    kit, workbook, _, profile = _wizard_profile(tmp_path, combined=False, pdf=True)
    assert profile.output.pdf == "merged"
    request = GenerationRequest(profile, kit, workbook, tmp_path / "out", rows=[6])
    result = DocumentGenerationService(pdf_converter="").run(request)
    assert result.status == "completed" and len(result.documents) == 1  # the Word file is made
    warning = next(i for i in result.all_issues() if i.code == "pdf.no_converter")
    assert warning.severity is Severity.WARNING and result.pdf_paths == []


@pytest.mark.libreoffice
@pytest.mark.skipif(shutil.which("soffice") is None, reason="LibreOffice not installed")
def test_pdf_of_each_pile_with_libreoffice(tmp_path):
    kit, workbook, _, profile = _wizard_profile(tmp_path, separate_files=True, combined=False, pdf=True)
    request = GenerationRequest(profile, kit, workbook, tmp_path / "out", rows=[6, 7])
    result = DocumentGenerationService(pdf_converter="libreoffice").run(request)
    assert result.status == "completed", [str(i) for i in result.all_issues()]
    assert sorted(Path(p).name for p in result.pdf_paths) == ["01 - C1-T5P.pdf", "02 - C2-T5P.pdf"]
    for path in result.pdf_paths:
        assert Path(path).read_bytes().startswith(b"%PDF")
    assert not list((tmp_path / "out" / "01 - C1-T5P").glob("*.pdf"))  # 'merged': the files to print only


def test_chart_drawn_with_each_piles_trucks(tmp_path):
    kit, workbook, words, profile = _wizard_profile(tmp_path, separate_files=True, combined=False)
    pl10 = next(t for t in profile.templates if t.file.endswith("22 - PL 10.docx"))
    assert pl10.bindings["Biểu đồ 1: Thể tích bê tông"] == "bang.do_be_tong"  # suggested by the wizard
    scan = next(w.scan for w in words if w.file.endswith("22 - PL 10.docx"))
    chart = next(i for i in scan.inputs if i.kind == "chart")
    assert chart.context == "Dữ liệu biểu đồ: Thể tích lũy kế (m3) | CĐ BT lý thuyết (m) | CĐ bê tông (m)"
    result = DocumentGenerationService().run(GenerationRequest(profile, kit, workbook, tmp_path / "out"))
    assert result.status == "completed", [str(i) for i in result.all_issues()]
    points = {}
    for folder in ("01 - C1-T5P", "02 - C2-T5P"):
        with zipfile.ZipFile(tmp_path / "out" / folder / "22 - PL 10.docx") as zf:
            xml = zf.read("word/charts/chart1.xml").decode()
        points[folder] = xml.count("<c:pt ")
    # 2 series x (X + Y) values of 5 trucks, then 4 trucks; plus the 2 series names
    assert points == {"01 - C1-T5P": 2 * 2 * 5 + 2, "02 - C2-T5P": 2 * 2 * 4 + 2}
    with zipfile.ZipFile(tmp_path / "out" / "01 - C1-T5P.docx") as zf:  # kept in the file per pile
        assert any(n.startswith("word/charts/chart") for n in zf.namelist())


def test_chart_with_other_columns_keeps_its_numbers(tmp_path):
    from docgen.testing.coc_khoan_nhoi import add_line_chart

    kit, workbook, _, _ = _wizard_profile(tmp_path, combined=False)
    doc = Document()
    add_line_chart(doc, "Khác", ["Ngày", "Nhiệt độ ngoài trời"], [[1, 30.0], [2, 31.0]])
    doc.save(str(kit / "templates" / "98 - Khac.docx"))
    analysis = q.analyze_workbook(workbook)
    scan = q.scan_word(kit / "templates" / "98 - Khac.docx")
    words = [
        q.WordChoice("templates/98 - Khac.docx", scan, q.suggest(scan.inputs, q.value_options(analysis)))
    ]
    assert words[0].bindings == {}
    profile = q.build_profile(analysis, words, profile_id="khac", name="Khác", combined=False)
    result = DocumentGenerationService().run(
        GenerationRequest(profile, kit, workbook, tmp_path / "o", rows=[6])
    )
    assert result.status == "completed"
    assert any(i.code == "template.chart_unmatched" for i in result.all_issues())
