"""Build the standalone Sheetwright app and its Windows installer.

Run from anywhere with the project virtual environment:

    python packaging/windows/build.py

The standalone app is written to ``dist/Sheetwright/Sheetwright.exe`` and the
per-user installer to ``dist/Sheetwright (Setup).exe``. Build output stays out
of git (``dist/``, ``build/``, and ``*.exe`` are ignored).
"""

from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[2]
WINDOWS_DIR = PROJECT_ROOT / "packaging" / "windows"
SPEC_PATH = WINDOWS_DIR / "Sheetwright.spec"
ISS_PATH = WINDOWS_DIR / "Sheetwright.iss"
DIST_DIR = PROJECT_ROOT / "dist"
BUILD_DIR = PROJECT_ROOT / "build" / "pyinstaller"
APP_DIR = DIST_DIR / "Sheetwright"
EXE_PATH = APP_DIR / "Sheetwright.exe"
INSTALLER_PATH = DIST_DIR / "Sheetwright (Setup).exe"


def _read_version() -> str:
    source = (PROJECT_ROOT / "src" / "sheetwright" / "__init__.py").read_text(encoding="utf-8")
    for line in source.splitlines():
        if line.startswith("__version__ = "):
            return line.split("=", 1)[1].strip().strip('"').strip("'")
    raise RuntimeError("Could not find __version__ in src/sheetwright/__init__.py.")


def find_iscc(explicit: str | None = None) -> Path:
    """Locate the Inno Setup 6 compiler on this machine or in CI."""
    candidates: list[Path] = []
    if explicit:
        candidates.append(Path(explicit))
    env_value = os.environ.get("SHEETWRIGHT_ISCC")
    if env_value:
        candidates.append(Path(env_value))

    for name in ("ISCC.exe", "iscc.exe", "iscc"):
        found = shutil.which(name)
        if found:
            candidates.append(Path(found))

    local_app_data = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local"))
    program_files = [
        Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")),
        Path(os.environ.get("ProgramFiles", r"C:\Program Files")),
    ]
    for base in (local_app_data / "Programs", *program_files):
        for folder in ("Inno Setup 6", "Inno Setup 7"):
            candidates.append(base / folder / "ISCC.exe")

    for candidate in candidates:
        if candidate.is_file():
            return candidate
    raise RuntimeError(
        "Inno Setup 6 was not found. Install it from https://jrsoftware.org/isdl.php "
        "(or run `winget install JRSoftware.InnoSetup --scope user`) and try again, or "
        "pass --iscc PATH. Use --skip-installer to build only the standalone app."
    )


def _run(command: list[str], *, cwd: Path) -> None:
    print("+", " ".join(f'"{part}"' if " " in part else part for part in command), flush=True)
    subprocess.run(command, cwd=cwd, check=True)


def build_app() -> None:
    if APP_DIR.exists():
        shutil.rmtree(APP_DIR)
    if INSTALLER_PATH.exists():
        INSTALLER_PATH.unlink()
    if BUILD_DIR.exists():
        shutil.rmtree(BUILD_DIR)

    _run(
        [
            sys.executable,
            "-m",
            "PyInstaller",
            "--noconfirm",
            "--clean",
            "--distpath",
            str(DIST_DIR),
            "--workpath",
            str(BUILD_DIR),
            str(SPEC_PATH),
        ],
        cwd=PROJECT_ROOT,
    )
    if not EXE_PATH.is_file():
        raise RuntimeError(f"PyInstaller did not create {EXE_PATH}.")
    print(f"Standalone app: {EXE_PATH}")


def build_installer(iscc: Path, version: str) -> None:
    _run(
        [
            str(iscc),
            f"/DMyAppVersion={version}",
            str(ISS_PATH),
        ],
        cwd=PROJECT_ROOT,
    )
    if not INSTALLER_PATH.is_file():
        raise RuntimeError(f"Inno Setup did not create {INSTALLER_PATH}.")
    print(f"Installer: {INSTALLER_PATH}")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--iscc", help="Path to Inno Setup's ISCC.exe.")
    parser.add_argument(
        "--skip-installer",
        action="store_true",
        help="Build only the standalone Sheetwright.exe, without Inno Setup.",
    )
    args = parser.parse_args(argv)

    version = _read_version()
    print(f"Building Sheetwright {version} on {sys.platform}...")
    build_app()
    if not args.skip_installer:
        iscc = find_iscc(args.iscc)
        print(f"Using Inno Setup compiler: {iscc}")
        build_installer(iscc, version)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
