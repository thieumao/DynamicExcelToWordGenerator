"""PDF copies of the generated Word files.

* Windows with Microsoft Word: Word itself writes the PDF (exactly what the user would get with
  'Save as PDF'), driven through PowerShell and Word's COM interface – no extra Python package.
  One Word instance converts a batch of files, then quits.
* Otherwise LibreOffice (``soffice --headless --convert-to pdf``) when it is installed.
* Neither: the caller reports that PDF needs Word or LibreOffice; the Word files are kept.

The PDF is written next to its Word file, with the same name. Each file is converted from a
temporary copy without Word's 'update fields when opening' flag, so no dialog can block an
unattended conversion (the fields are updated by the converter instead).
"""

from __future__ import annotations

import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from collections.abc import Callable, Sequence
from dataclasses import dataclass, field
from pathlib import Path

BATCH = 10
"""Files per Word session (cancellation is checked between batches)."""
TIMEOUT_PER_FILE = 120

Cancelled = Callable[[], bool]


@dataclass(slots=True)
class PdfResult:
    converter: str = ""
    """'word' | 'libreoffice' | '' (none available)."""
    written: dict[str, str] = field(default_factory=dict)
    """Word file -> PDF file."""
    failed: dict[str, str] = field(default_factory=dict)
    """Word file -> reason."""


# ------------------------------------------------------------------ finding a converter
def word_available() -> bool:
    """Microsoft Word is installed (its COM class is registered) on this Windows computer."""
    if sys.platform != "win32":
        return False
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID"):
            return True
    except OSError:
        return False


def powershell() -> str | None:
    found = shutil.which("powershell") or shutil.which("pwsh")
    if found:
        return found
    root = os.environ.get("SYSTEMROOT", r"C:\Windows")
    path = Path(root) / "System32" / "WindowsPowerShell" / "v1.0" / "powershell.exe"
    return str(path) if path.exists() else None


def soffice() -> str | None:
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    candidates = [
        Path(os.environ.get("PROGRAMFILES", r"C:\Program Files")) / "LibreOffice" / "program" / "soffice.exe",
        Path(os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)"))
        / "LibreOffice"
        / "program"
        / "soffice.exe",
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
    ]
    return next((str(p) for p in candidates if p.exists()), None)


def available_converter() -> str:
    if word_available() and powershell():
        return "word"
    if soffice():
        return "libreoffice"
    return ""


# ------------------------------------------------------------------ helpers
def _without_update_fields(source: Path, target: Path) -> None:
    """Copy *source* to *target* without <w:updateFields> (it makes Word ask a question)."""
    with zipfile.ZipFile(source) as zin:
        settings = zin.read("word/settings.xml") if "word/settings.xml" in zin.namelist() else b""
        if b"updateFields" not in settings:
            shutil.copyfile(source, target)
            return
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "word/settings.xml":
                    data = re.sub(rb"<w:updateFields[^>]*/>", b"", data)
                zout.writestr(item, data)
    target.write_bytes(out.getvalue())


WORD_SCRIPT = r"""
param([string]$List)
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = 'Stop'
$word = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    foreach ($line in Get-Content -LiteralPath $List -Encoding UTF8) {
        if (-not $line) { continue }
        $parts = $line -split "`t"
        try {
            $doc = $word.Documents.Open($parts[0], $false, $true, $false)
            try {
                [void]$doc.Fields.Update()
                $doc.ExportAsFixedFormat($parts[1], 17)
                Write-Output ("OK`t" + $parts[2])
            } finally {
                $doc.Close(0)
            }
        } catch {
            Write-Output ("ERR`t" + $parts[2] + "`t" + $_.Exception.Message)
        }
    }
} catch {
    Write-Output ("FATAL`t" + $_.Exception.Message)
} finally {
    if ($word -ne $null) {
        $word.Quit(0)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
}
"""


def parse_word_output(text: str, files: Sequence[Path], result: PdfResult, targets: dict[str, Path]) -> None:
    """Read the script's 'OK/ERR/FATAL' lines (one per file, by index)."""
    seen: set[str] = set()
    for line in text.splitlines():
        parts = line.strip().split("\t")
        if parts[0] == "OK" and len(parts) >= 2 and parts[1].isdigit():
            source = str(files[int(parts[1])])
            if targets[source].exists():
                result.written[source] = str(targets[source])
            else:
                result.failed[source] = "Word did not write the PDF"
            seen.add(source)
        elif parts[0] == "ERR" and len(parts) >= 2 and parts[1].isdigit():
            source = str(files[int(parts[1])])
            result.failed[source] = parts[2] if len(parts) > 2 else "Word could not convert the file"
            seen.add(source)
        elif parts[0] == "FATAL":
            reason = parts[1] if len(parts) > 1 else "Microsoft Word could not be started"
            for f in files:
                result.failed.setdefault(str(f), reason)
            return
    for f in files:
        if str(f) not in seen:
            result.failed.setdefault(str(f), "Word did not answer for this file")


def _convert_with_word(files: Sequence[Path], work: Path, result: PdfResult, cancelled: Cancelled) -> None:
    shell = powershell()
    assert shell is not None
    script = work / "to_pdf.ps1"
    script.write_text(WORD_SCRIPT, encoding="utf-8-sig")
    for start in range(0, len(files), BATCH):
        if cancelled():
            return
        batch = list(files[start : start + BATCH])
        targets: dict[str, Path] = {}
        lines = []
        for i, source in enumerate(batch):
            copy = work / f"{start + i}.docx"
            _without_update_fields(source, copy)
            targets[str(source)] = source.with_suffix(".pdf")
            lines.append(f"{copy}\t{work / f'{start + i}.pdf'}\t{i}")
        listing = work / f"batch{start}.txt"
        listing.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
        try:
            done = subprocess.run(
                [
                    shell,
                    "-NoProfile",
                    "-NonInteractive",
                    "-ExecutionPolicy",
                    "Bypass",
                    "-File",
                    str(script),
                    "-List",
                    str(listing),
                ],
                capture_output=True,
                timeout=60 + TIMEOUT_PER_FILE * len(batch),
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            output = done.stdout.decode("utf-8", "replace")
        except (OSError, subprocess.TimeoutExpired) as exc:
            output = f"FATAL\t{exc}"
        # the PDFs were written to the work folder: move them next to their Word files
        for i, source in enumerate(batch):
            produced = work / f"{start + i}.pdf"
            if produced.exists():
                shutil.move(str(produced), str(targets[str(source)]))
        parse_word_output(output, batch, result, targets)


def _convert_with_libreoffice(
    files: Sequence[Path], work: Path, result: PdfResult, cancelled: Cancelled
) -> None:
    office = soffice()
    assert office is not None
    profile = (work / "lo-profile").as_uri()  # own settings: works while LibreOffice is open
    for start in range(0, len(files), BATCH):
        if cancelled():
            return
        batch = list(files[start : start + BATCH])
        copies = []
        for i, source in enumerate(batch):
            copy = work / f"{start + i}.docx"
            _without_update_fields(source, copy)
            copies.append(str(copy))
        reason = "LibreOffice did not write the PDF"
        try:
            subprocess.run(
                [
                    office,
                    f"-env:UserInstallation={profile}",
                    "--headless",
                    "--norestore",
                    "--nolockcheck",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(work),
                    *copies,
                ],
                capture_output=True,
                timeout=60 + TIMEOUT_PER_FILE * len(batch),
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        except (OSError, subprocess.TimeoutExpired) as exc:
            reason = str(exc)
        for i, source in enumerate(batch):
            produced = work / f"{start + i}.pdf"
            if produced.exists():
                target = source.with_suffix(".pdf")
                shutil.move(str(produced), str(target))
                result.written[str(source)] = str(target)
            else:
                result.failed[str(source)] = reason


def export_pdf(
    files: Sequence[Path], *, converter: str | None = None, cancelled: Cancelled = lambda: False
) -> PdfResult:
    """Write a PDF next to each Word file in *files* (in that order)."""
    chosen = available_converter() if converter is None else converter
    result = PdfResult(chosen)
    if not files or not chosen:
        return result
    with tempfile.TemporaryDirectory(prefix="docgen-pdf-") as tmp:
        work = Path(tmp)
        if chosen == "word":
            _convert_with_word(files, work, result, cancelled)
        else:
            _convert_with_libreoffice(files, work, result, cancelled)
    return result
