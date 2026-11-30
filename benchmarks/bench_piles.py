"""Bored-pile quality records at a real contractor's scale.

40 piles x 36 Word forms (cover, list of records, 11 tasks x request + record + appendix, sampling
record) – one file per pile with every form in order, plus each form in a folder per pile – the
shape of the 'Hồ sơ KCS cọc khoan nhồi' workbook the release was checked against.

Usage::

    uv run python benchmarks/bench_piles.py               # 40 piles, automatic workers
    uv run python benchmarks/bench_piles.py --piles 10 --workers 1
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import platform
import shutil
import sys
import tempfile
import threading
import time
from pathlib import Path

import psutil

from docgen.application.generation.job import GenerationRequest
from docgen.application.generation.service import DocumentGenerationService
from docgen.testing import coc_khoan_nhoi as kit


def make_piles(count: int) -> list[tuple[str, str, str, int, dt.date, float, float]]:
    piers = [("T5P", "Phải", 40), ("T6P", "Phải", 44), ("T7T", "Trái", 45), ("T8T", "Trái", 40)]
    start = dt.date(2026, 8, 13)
    piles = []
    for i in range(count):
        pier, branch, length = piers[(i // 10) % len(piers)]
        piles.append(
            (
                pier,
                f"C{i % 10 + 1}",
                branch,
                length,
                start + dt.timedelta(days=i),
                2328216.497 + 3.641 * i,
                561431.791 + 0.657 * i,
            )
        )
    return piles


def make_forms(folder: Path) -> list[Path]:
    """36 forms: the kit's forms, repeated for 11 tasks."""
    base = {p.name: p for p in kit.write_templates(folder)}
    tpl = folder / kit.TEMPLATE_DIR
    appendices = ["10 - PL 04.docx", "11 - PL 05.docx", "22 - PL 10.docx"]
    forms = [base["00 - Bia.docx"], base["01 - Danh muc bien ban.docx"]]
    for task in range(1, 12):
        for suffix, source in (
            ("a - PYC", "02 - PYC 01.docx"),
            ("b - BB", "03 - BB 01.docx"),
            ("c - PL", appendices[task % 3]),
        ):
            target = tpl / f"{task + 1:02d}{suffix} {task:02d}.docx"
            shutil.copyfile(base[source], target)
            forms.append(target)
    forms.append(base["23 - BB lay mau.docx"])
    for name in set(base) - {p.name for p in forms}:
        (tpl / name).unlink()
    return sorted(forms, key=lambda p: p.name)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--piles", type=int, default=40)
    parser.add_argument("--workers", type=int)
    parser.add_argument("--keep", action="store_true", help="keep the output folder")
    args = parser.parse_args(argv)

    kit.PILES[:] = make_piles(args.piles)
    work = Path(tempfile.mkdtemp(prefix="docgen-bench-piles-"))
    try:
        workbook = kit.write_workbook(work / kit.WORKBOOK_NAME)
        forms = make_forms(work)
        profile = kit.build_kit_profile(work, workbook, forms)
        peak = [0]
        stop = threading.Event()
        me = psutil.Process()

        def sample() -> None:
            while not stop.is_set():
                rss = me.memory_info().rss + sum(
                    c.memory_info().rss for c in me.children(recursive=True) if c.is_running()
                )
                peak[0] = max(peak[0], rss)
                time.sleep(0.05)

        sampler = threading.Thread(target=sample, daemon=True)
        sampler.start()
        started = time.perf_counter()
        result = DocumentGenerationService().run(
            GenerationRequest(profile, work, workbook, work / "out", workers=args.workers)
        )
        elapsed = time.perf_counter() - started
        stop.set()
        sampler.join()
        report = {
            "scenario": f"{args.piles} piles x {len(forms)} Word forms (one file per pile + each form)",
            "status": result.status,
            "documents": len(result.documents),
            "seconds": round(elapsed, 1),
            "per_pile_seconds": round(elapsed / max(1, args.piles), 2),
            "stages": {k: round(v, 1) for k, v in result.stage_seconds.items()},
            "peak_rss_mb": round(peak[0] / 1e6),
            "workers": args.workers or "auto",
            "machine": {
                "python": sys.version.split()[0],
                "platform": platform.platform(),
                "cpus": os.cpu_count(),
            },
        }
        print(json.dumps(report, ensure_ascii=False, indent=2))
        if args.keep:
            print(f"output kept in {work / 'out'}")
        return 0 if result.status == "completed" else 1
    finally:
        if not args.keep:
            shutil.rmtree(work, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())
