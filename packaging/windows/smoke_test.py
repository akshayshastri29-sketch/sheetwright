"""Smoke-test the packaged Sheetwright.exe with tiny synthetic data."""

from __future__ import annotations

import argparse
import re
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

PROJECT_ROOT = Path(__file__).resolve().parents[2]


def _run(exe: Path, *args: str) -> subprocess.CompletedProcess[str]:
    command = [str(exe), *args]
    print("+", " ".join(command), flush=True)
    result = subprocess.run(
        command,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
        check=False,
    )
    if result.stdout.strip():
        print(result.stdout.strip())
    if result.stderr.strip():
        print(result.stderr.strip(), file=sys.stderr)
    if result.returncode != 0:
        raise RuntimeError(f"Packaged command failed with exit code {result.returncode}: {command}")
    return result


def _staging_id(output: str) -> str:
    match = re.search(r"--staging\s+([A-Za-z0-9_-]+)", output)
    if match is None:
        raise RuntimeError(f"Could not find a staging id in output:\n{output}")
    return match.group(1)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--exe",
        default=str(PROJECT_ROOT / "dist" / "Sheetwright" / "Sheetwright.exe"),
        help="Path to the packaged Sheetwright.exe.",
    )
    args = parser.parse_args(argv)
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass
    exe = Path(args.exe).resolve()
    if not exe.is_file():
        raise RuntimeError(f"Packaged executable not found: {exe}")

    version = _run(exe, "--version")
    if not re.search(r"sheetwright\s+\d+\.\d+\.\d+", version.stdout, re.IGNORECASE):
        raise RuntimeError(f"Unexpected --version output: {version.stdout!r}")

    with tempfile.TemporaryDirectory(prefix="sheetwright-smoke-") as tmp:
        folder = Path(tmp)
        roster = folder / "class.csv"
        roster.write_text(
            "Student ID,Name\nS001,Alice\nS002,Ben\nS003,Chloe\n",
            encoding="utf-8",
        )
        marks = folder / "exam1.csv"
        marks.write_text(
            "Student ID,Student,Mark\nS001,Alice,88\nS002,Ben,79\nS003,Chloe,92\n",
            encoding="utf-8",
        )
        corrected = folder / "exam1-corrected.csv"
        corrected.write_text(
            "Student ID,Student,Mark\nS001,Alice,91\nS002,Ben,79\nS003,Chloe,92\n",
            encoding="utf-8",
        )
        workbook = folder / "Gradebook.xlsx"

        _run(exe, "init", "--roster", str(roster), "--out", str(workbook))
        if not workbook.is_file():
            raise RuntimeError("Packaged app did not create the gradebook.")
        _run(exe, "inspect", "--workbook", str(workbook))

        staged = _run(
            exe, "add", "--workbook", str(workbook), "--exam", "Exam 1", "--marks", str(marks)
        )
        _run(exe, "approve", "--workbook", str(workbook), "--staging", _staging_id(staged.stdout))

        staged = _run(
            exe, "add", "--workbook", str(workbook), "--exam", "Exam 1", "--marks", str(corrected)
        )
        _run(exe, "approve", "--workbook", str(workbook), "--staging", _staging_id(staged.stdout))

        wb = load_workbook(workbook)
        try:
            ws = wb["Gradebook"]
            assert [ws.cell(row=row, column=3).value for row in (2, 3, 4)] == [91, 79, 92]
            assert ws.cell(row=2, column=4).value == '=IFERROR(AVERAGE(C2:C2),"")'
        finally:
            wb.close()

        checkpoints = list((folder / "Versions").glob("*.xlsx"))
        if not checkpoints:
            raise RuntimeError("Packaged app did not create checkpoints in Versions/.")
        print(f"Smoke test passed: {exe.name}, synthetic workbook created and updated.")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
