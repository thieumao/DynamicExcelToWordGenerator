"""PDF copies: Microsoft Word through PowerShell (simulated here), LibreOffice, or neither."""

from __future__ import annotations

import subprocess
import zipfile
from pathlib import Path

from docx import Document

from docgen.infrastructure import pdf


def _docx(path: Path, update_fields: bool = False) -> Path:
    Document().save(str(path))
    if update_fields:
        with zipfile.ZipFile(path) as zin:
            items = {i.filename: zin.read(i.filename) for i in zin.infolist()}
        settings = items["word/settings.xml"].decode("utf-8")
        items["word/settings.xml"] = settings.replace(
            "</w:settings>", '<w:updateFields w:val="true"/></w:settings>'
        ).encode()
        with zipfile.ZipFile(path, "w") as zout:
            for name, data in items.items():
                zout.writestr(name, data)
    return path


def test_the_word_script_saves_as_pdf_without_dialogs():
    script = pdf.WORD_SCRIPT
    assert "New-Object -ComObject Word.Application" in script
    assert "$word.DisplayAlerts = 0" in script and "$word.Visible = $false" in script
    assert "ExportAsFixedFormat($parts[1], 17)" in script  # 17 = wdExportFormatPDF
    assert "$word.Quit(0)" in script  # Word never stays open in the background


def test_copies_lose_the_update_fields_question(tmp_path):
    source = _docx(tmp_path / "a.docx", update_fields=True)
    copy = tmp_path / "b.docx"
    pdf._without_update_fields(source, copy)
    assert b"updateFields" not in zipfile.ZipFile(copy).read("word/settings.xml")
    assert b"updateFields" in zipfile.ZipFile(source).read("word/settings.xml")  # the original is kept


def test_word_conversion_in_batches(tmp_path, monkeypatch):
    """PowerShell + Word simulated: PDFs land next to the Word files, failures are reported."""
    files = [_docx(tmp_path / f"{i:02d} - Hồ sơ.docx") for i in range(12)]
    calls: list[list[str]] = []

    def fake_run(cmd, **kwargs):
        calls.append(cmd)
        listing = Path(cmd[cmd.index("-List") + 1])
        out = []
        for line in listing.read_text(encoding="utf-8-sig").splitlines():
            copy, target, index = line.split("\t")
            assert b"updateFields" not in Path(copy).read_bytes()
            if index == "3" and len(calls) == 1:
                out.append(f"ERR\t{index}\tThe file is locked")
                continue
            Path(target).write_bytes(b"%PDF-1.7 fake")
            out.append(f"OK\t{index}")
        return subprocess.CompletedProcess(cmd, 0, "\n".join(out).encode("utf-8"), b"")

    monkeypatch.setattr(pdf, "powershell", lambda: "powershell.exe")
    monkeypatch.setattr(pdf.subprocess, "run", fake_run)
    result = pdf.export_pdf(files, converter="word")
    assert len(calls) == 2  # 10 + 2 files: one Word session per batch
    assert len(result.written) == 11 and result.failed == {str(files[3]): "The file is locked"}
    assert (tmp_path / "00 - Hồ sơ.pdf").read_bytes().startswith(b"%PDF")


def test_word_that_cannot_start_fails_every_file(tmp_path, monkeypatch):
    files = [_docx(tmp_path / "a.docx"), _docx(tmp_path / "b.docx")]
    monkeypatch.setattr(pdf, "powershell", lambda: "powershell.exe")
    monkeypatch.setattr(
        pdf.subprocess,
        "run",
        lambda cmd, **kw: subprocess.CompletedProcess(
            cmd, 0, b"FATAL\tRetrieving the COM class factory failed", b""
        ),
    )
    result = pdf.export_pdf(files, converter="word")
    assert not result.written and set(result.failed) == {str(f) for f in files}
    assert "COM class factory" in result.failed[str(files[0])]


def test_no_converter_means_no_pdf(tmp_path, monkeypatch):
    monkeypatch.setattr(pdf, "word_available", lambda: False)
    monkeypatch.setattr(pdf, "soffice", lambda: None)
    assert pdf.available_converter() == ""
    result = pdf.export_pdf([_docx(tmp_path / "a.docx")])
    assert result.converter == "" and not result.written and not result.failed


def test_cancel_stops_between_batches(tmp_path, monkeypatch):
    files = [_docx(tmp_path / f"{i}.docx") for i in range(3)]
    monkeypatch.setattr(pdf, "powershell", lambda: "powershell.exe")
    result = pdf.export_pdf(files, converter="word", cancelled=lambda: True)
    assert not result.written and not result.failed
