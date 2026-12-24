"""Filesystem safety: hashing, staging folders, checkpoints, and history."""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
from datetime import datetime
from pathlib import Path
from uuid import uuid4

from .errors import SheetwrightError

SIDECAR_DIRNAME = ".sheetwright"
VERSIONS_DIRNAME = "Versions"
HISTORY_FILENAME = "history.json"
STAGING_DIRNAME = "staging"
MAX_CHECKPOINTS = 10
STAGING_ID_RE = re.compile(r"[A-Za-z0-9_-]+")
_BAD_CHECKPOINT_CHARS = frozenset('<>:"|?*')


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def sidecar_root(workbook_path: Path) -> Path:
    return Path(workbook_path).parent / SIDECAR_DIRNAME


def sidecar_dir(workbook_path: Path) -> Path:
    """Per-workbook private state, so two workbooks in one folder never mix history."""
    workbook_path = Path(workbook_path)
    return sidecar_root(workbook_path) / workbook_path.resolve().name


def history_path(workbook_path: Path) -> Path:
    return sidecar_dir(workbook_path) / HISTORY_FILENAME


def staging_root(workbook_path: Path) -> Path:
    return sidecar_dir(workbook_path) / STAGING_DIRNAME


def staging_dir(workbook_path: Path, staging_id: str) -> Path:
    if not isinstance(staging_id, str) or not STAGING_ID_RE.fullmatch(staging_id):
        raise SheetwrightError(f"Invalid staging id: {staging_id!r}")
    return staging_root(workbook_path) / staging_id


def versions_dir(workbook_path: Path) -> Path:
    return Path(workbook_path).parent / VERSIONS_DIRNAME


def ensure_not_locked(workbook_path: Path) -> None:
    workbook_path = Path(workbook_path)
    if not workbook_path.exists():
        raise SheetwrightError(f"Workbook not found: {workbook_path}")
    lock_file = workbook_path.with_name("~$" + workbook_path.name)
    if lock_file.exists():
        raise SheetwrightError(
            f"{workbook_path.name} looks open in Excel (lock file found). "
            "Close Excel and try again."
        )
    try:
        with open(workbook_path, "r+b"):
            pass
    except PermissionError as exc:
        raise SheetwrightError(
            f"{workbook_path.name} is locked by another program. Close it and try again."
        ) from exc


def _checkpoint_path(versions: Path, workbook_path: Path) -> Path:
    stamp = datetime.now().strftime("%d %b %Y, %H.%M.%S")
    base = f"{workbook_path.stem} — saved {stamp}"
    candidate = versions / f"{base}.xlsx"
    counter = 2
    while candidate.exists():
        candidate = versions / f"{base} ({counter}).xlsx"
        counter += 1
    return candidate


def create_checkpoint(workbook_path: Path, label: str) -> dict:
    workbook_path = Path(workbook_path)
    versions = versions_dir(workbook_path)
    tmp: Path | None = None
    try:
        versions.mkdir(parents=True, exist_ok=True)
        checkpoint = _checkpoint_path(versions, workbook_path)
        tmp = checkpoint.with_name(f".{checkpoint.name}.{uuid4().hex}.tmp")
        shutil.copy2(workbook_path, tmp)
        os.replace(tmp, checkpoint)
    except OSError as exc:
        if tmp is not None:
            try:
                tmp.unlink()
            except OSError:
                pass
        raise SheetwrightError(f"Could not save a checkpoint in {versions}: {exc}") from exc
    return {
        "checkpoint": checkpoint.name,
        "label": label,
        "saved_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "checkpoint_sha256": sha256_file(checkpoint),
    }


def _safe_checkpoint_name(name: object) -> bool:
    return (
        isinstance(name, str)
        and bool(name)
        and name not in {".", ".."}
        and "/" not in name
        and "\\" not in name
        and not any(character in name for character in _BAD_CHECKPOINT_CHARS)
    )


def load_history(workbook_path: Path) -> dict:
    path = history_path(workbook_path)
    if not path.exists():
        return {"version": 1, "entries": []}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise SheetwrightError(f"Could not read history file {path}: {exc}") from exc
    if not isinstance(data, dict) or not isinstance(data.get("entries"), list):
        raise SheetwrightError(f"History file {path} is not valid.")
    for entry in data["entries"]:
        if not isinstance(entry, dict) or not _safe_checkpoint_name(entry.get("checkpoint")):
            raise SheetwrightError(f"History file {path} has an invalid checkpoint entry.")
        if "label" in entry and not isinstance(entry["label"], str):
            raise SheetwrightError(f"History file {path} has an invalid checkpoint label.")
        if "checkpoint_sha256" in entry and not isinstance(entry["checkpoint_sha256"], str):
            raise SheetwrightError(f"History file {path} has an invalid checkpoint hash.")
    data.setdefault("version", 1)
    return data


def write_json_atomic(path: Path, data: object) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(f".{path.name}.{uuid4().hex}.tmp")
    try:
        tmp.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp, path)
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass


def save_history(workbook_path: Path, history: dict) -> None:
    write_json_atomic(history_path(workbook_path), history)


def trim_history(workbook_path: Path, history: dict, keep: int = MAX_CHECKPOINTS) -> list[str]:
    """Drop the oldest entries from the list and return their checkpoint file names."""
    entries = history["entries"]
    removed: list[str] = []
    while len(entries) > keep:
        old = entries.pop(0)
        name = old.get("checkpoint", "")
        if _safe_checkpoint_name(name):
            removed.append(name)
    return removed


def delete_checkpoints(workbook_path: Path, names: list[str]) -> None:
    versions = versions_dir(workbook_path)
    for name in names:
        if not _safe_checkpoint_name(name):
            continue
        candidate = versions / name
        try:
            candidate.unlink()
        except OSError:
            pass


def atomic_replace_from(source_path: Path, target_path: Path) -> None:
    target_path = Path(target_path)
    tmp = target_path.with_name(f".~{target_path.name}.{uuid4().hex}.tmp")
    try:
        shutil.copy2(source_path, tmp)
        os.replace(tmp, target_path)
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass
