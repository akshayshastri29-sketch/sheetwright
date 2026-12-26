"""Core loop: init a gradebook, stage a new exam, approve safely, undo."""

from __future__ import annotations

import json
import os
import re
import shutil
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from uuid import uuid4

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from . import storage, workbook
from .errors import ConflictError, SheetwrightError
from .table import (
    clean_id,
    clean_text,
    find_identity_columns,
    norm_header,
    normalize_name,
    parse_mark,
    read_table,
)

_XLSX_SUFFIX = ".xlsx"
_INTAKE_SUFFIXES = frozenset({".csv", ".xlsx", ".docx", ".pdf"})
_SHA256_RE = re.compile(r"[0-9a-f]{64}")
_CELL_RE = re.compile(r"[A-Z]{1,3}[1-9][0-9]*")
_COLUMN_RE = re.compile(r"[A-Z]{1,3}")


def _require_file(path: Path, label: str) -> Path:
    path = Path(path)
    if not path.exists():
        raise SheetwrightError(f"{label} not found: {path}")
    if not path.is_file():
        raise SheetwrightError(f"{label} is not a file: {path}")
    return path


def _require_xlsx(path: Path, label: str = "Workbook") -> Path:
    path = _require_file(path, label)
    if path.suffix.lower() != _XLSX_SUFFIX:
        raise SheetwrightError(f"{label} must be an .xlsx file: {path.name}")
    return path.resolve()


def _same_path(first: Path, second: Path) -> bool:
    return os.path.normcase(str(first)) == os.path.normcase(str(second))


def _remove_checkpoint_file(workbook_path: Path, checkpoint_name: str) -> None:
    candidate = storage.versions_dir(workbook_path) / checkpoint_name
    try:
        candidate.unlink()
    except OSError:
        pass


def _cleanup_staged_folder(workbook_path: Path, staging_folder: Path) -> None:
    shutil.rmtree(staging_folder, ignore_errors=True)
    try:
        storage.staging_root(workbook_path).rmdir()
    except OSError:
        pass


def _read_roster_rows(roster_path: Path) -> dict:
    """Read a roster table, keeping Student IDs optional for update matching."""
    headers, rows = read_table(roster_path)
    id_idx, name_idx = find_identity_columns(headers)
    if name_idx is None:
        raise SheetwrightError(
            f"Roster file needs a 'Name' or 'Student Name' column. Found: {', '.join(headers)}"
        )
    has_ids = id_idx is not None
    students: list[dict] = []
    seen_ids: set[str] = set()
    seen_names: set[str] = set()
    for row_number, row in enumerate(rows, start=2):
        name = clean_text(row[name_idx] if name_idx < len(row) else None)
        if not name:
            raise SheetwrightError(f"Roster row {row_number}: missing student name.")
        if has_ids:
            assert id_idx is not None
            student_id = clean_id(row[id_idx] if id_idx < len(row) else None)
            if not student_id:
                raise SheetwrightError(f"Roster row {row_number}: missing Student ID for {name}.")
            id_key = student_id.casefold()
            if id_key in seen_ids:
                raise SheetwrightError(
                    f"Roster row {row_number}: duplicate Student ID '{student_id}'."
                )
            seen_ids.add(id_key)
        else:
            student_id = None
            id_key = None
        name_key = normalize_name(name)
        if not has_ids and name_key in seen_names:
            raise SheetwrightError(f"Roster row {row_number}: duplicate student name '{name}'.")
        seen_names.add(name_key)
        students.append(
            {
                "row": row_number,
                "id": student_id,
                "id_key": id_key,
                "name": name,
                "name_key": name_key,
            }
        )
    if not students:
        raise SheetwrightError("Roster file has no student rows.")
    return {"has_ids": has_ids, "students": students}


def _parse_roster(roster_path: Path) -> list[dict[str, str]]:
    """Read and validate a roster table into student id/name pairs."""
    parsed = _read_roster_rows(roster_path)
    has_ids = parsed["has_ids"]
    students: list[dict[str, str]] = []
    for entry in parsed["students"]:
        student_id = entry["id"] if has_ids else f"S{len(students) + 1:03d}"
        students.append({"id": student_id, "name": entry["name"]})
    return students


def init_gradebook(roster_path, out_path) -> dict:
    """Create the baseline workbook from a roster CSV/XLSX."""
    roster_path = _require_file(Path(roster_path), "Roster file")
    out_path = Path(out_path)
    if out_path.suffix.lower() != _XLSX_SUFFIX:
        raise SheetwrightError("The gradebook must be saved as an .xlsx file.")
    if out_path.exists():
        raise SheetwrightError(
            f"{out_path.name} already exists. "
            "Choose a new name so the original is never overwritten."
        )
    students = _parse_roster(roster_path)
    try:
        workbook.build_gradebook(students, out_path)
    except OSError as exc:
        raise SheetwrightError(f"Could not create {out_path.name}: {exc}") from exc
    return {
        "path": str(out_path),
        "students": len(students),
        "summary_text": f"Created {out_path.name} with {len(students)} students.",
    }


def _is_roster_table(path: Path) -> bool:
    """True when a table has a name column and no column of mark-like values."""
    try:
        headers, rows = read_table(path)
    except SheetwrightError:
        return False
    id_idx, name_idx = find_identity_columns(headers)
    if name_idx is None:
        return False
    identity = {index for index in (id_idx, name_idx) if index is not None}
    for row in rows:
        for index, value in enumerate(row):
            if index in identity or value is None:
                continue
            try:
                mark = parse_mark(value)
            except ValueError:
                continue
            if mark is not None:
                return False
    return True


def classify_input(path) -> dict:
    """Work out whether a file is a gradebook, a marks file, or a class roster."""
    path = _require_file(Path(path), "File")
    suffix = path.suffix.lower()
    if suffix not in _INTAKE_SUFFIXES:
        raise SheetwrightError(
            f"Unsupported file type '{suffix or '(none)'}'. Use .csv, .xlsx, .docx, or .pdf."
        )
    if suffix == _XLSX_SUFFIX:
        sheets = list_visible_sheets(path)
        try:
            inspection = inspect_workbook(path)
        except SheetwrightError as exc:
            if "several sheets that look like gradebooks" in str(exc):
                return {
                    "kind": "gradebook",
                    "path": str(path),
                    "name": path.name,
                    "needs_sheet_choice": True,
                    "visible_sheets": sheets,
                    "single_exam_sheet": False,
                    "message": (
                        f"{path.name} looks like a gradebook with more than one sheet. "
                        "Choose the right sheet in the Gradebook step."
                    ),
                }
            gradebook_error = exc
        else:
            single_exam = (
                len(inspection["exam_columns"]) == 1 and inspection["average_column"] is None
            )
            return {
                "kind": "gradebook",
                "path": str(path),
                "name": path.name,
                "needs_sheet_choice": False,
                "sheet": inspection["sheet"],
                "student_count": inspection["student_count"],
                "single_exam_sheet": single_exam,
                "message": (
                    f"{path.name} looks like a gradebook "
                    f"({inspection['student_count']} students on sheet '{inspection['sheet']}')."
                ),
            }
        if _is_roster_table(path):
            students = _parse_roster(path)
            return {
                "kind": "roster",
                "path": str(path),
                "name": path.name,
                "student_count": len(students),
                "message": f"{path.name} looks like a class roster ({len(students)} students).",
            }
        raise SheetwrightError(f"{path.name} is not a gradebook or class roster. {gradebook_error}")

    if _is_roster_table(path):
        students = _parse_roster(path)
        return {
            "kind": "roster",
            "path": str(path),
            "name": path.name,
            "student_count": len(students),
            "message": f"{path.name} looks like a class roster ({len(students)} students).",
        }
    _headers, rows = read_table(path)
    return {
        "kind": "marks",
        "path": str(path),
        "name": path.name,
        "row_count": len(rows),
        "message": f"{path.name} looks like a marks file ({len(rows)} rows).",
    }


def list_visible_sheets(workbook_path) -> list[str]:
    """List visible worksheets so a caller can ask the user which one to use."""
    workbook_path = _require_xlsx(workbook_path, "Workbook")
    return workbook.visible_sheet_names(workbook_path)


def inspect_workbook(workbook_path, sheet_name: str | None = None) -> dict:
    """Describe a gradebook's detected layout and students without changing it."""
    workbook_path = _require_xlsx(workbook_path, "Workbook")
    layout = workbook.inspect_gradebook(workbook_path, sheet_name=sheet_name)
    avg_col = layout["avg_col"]
    id_col = layout["id_col"]
    return {
        "path": str(workbook_path),
        "workbook_name": workbook_path.name,
        "sheet": layout["sheet_name"],
        "kind": layout["kind"],
        "student_count": len(layout["students"]),
        "students": [
            {"row": student["row"], "id": student["id"], "name": student["name"]}
            for student in layout["students"]
        ],
        "exam_columns": [
            {"name": exam["name"], "column": get_column_letter(exam["col"])}
            for exam in layout["exam_cols"]
        ],
        "average_column": get_column_letter(avg_col) if avg_col is not None else None,
        "id_column": get_column_letter(id_col) if id_col is not None else None,
        "id_hidden": layout.get("id_hidden"),
        "id_source": layout["id_source"],
    }


def _read_marks(
    marks_path: Path,
    exam_name: str,
    layout: dict,
    updating: bool = False,
) -> tuple[list[dict], list[str], int, list[str]]:
    """Match marks to students. Returns (marks, warnings, blank count, blank id keys)."""
    verb = "update" if updating else "add"
    headers, rows = read_table(marks_path)
    id_idx, name_idx = find_identity_columns(headers)
    raw_id_idx = id_idx
    use_workbook_ids = layout.get("id_source", "workbook") == "workbook"
    if not use_workbook_ids:
        if id_idx is not None and name_idx is None:
            raise SheetwrightError(
                f"{marks_path.name} identifies students by Student ID, but the workbook has "
                "no Student ID column yet. Include a Student/Name column instead."
            )
        id_idx = None
    if id_idx is None and name_idx is None:
        raise SheetwrightError(
            "Marks file needs a student column ('Student ID' or 'Student'/'Name'). "
            f"Found: {', '.join(headers)}"
        )
    identity = {index for index in (raw_id_idx, name_idx) if index is not None}
    value_cols = [index for index in range(len(headers)) if index not in identity]
    if not value_cols:
        raise SheetwrightError(f"Marks file {marks_path.name} has no mark column.")
    norm_exam = norm_header(exam_name)
    if len(value_cols) == 1:
        mark_idx = value_cols[0]
    else:
        matches = [index for index in value_cols if norm_header(headers[index]) == norm_exam]
        if len(matches) == 1:
            mark_idx = matches[0]
        else:
            columns_list = ", ".join(f"'{headers[index]}'" for index in value_cols)
            raise ConflictError(
                f"Marks file has several value columns ({columns_list}). "
                f"Include a column named '{exam_name}' or keep only one mark column."
            )

    by_id = {student["id_key"]: student for student in layout["students"]}
    by_name: dict[str, list[dict]] = defaultdict(list)
    for student in layout["students"]:
        by_name[student["name_key"]].append(student)

    issues: list[str] = []
    warnings: list[str] = []
    resolved: dict[str, dict] = {}
    for row_number, row in enumerate(rows, start=2):
        sid = clean_id(row[id_idx]) if id_idx is not None and id_idx < len(row) else ""
        name = clean_text(row[name_idx]) if name_idx is not None and name_idx < len(row) else ""
        student = None
        if sid:
            student = by_id.get(sid.casefold())
            if student is None:
                issues.append(f"Row {row_number}: Student ID '{sid}' is not in the roster.")
                continue
            if name and normalize_name(name) != student["name_key"]:
                issues.append(
                    f"Row {row_number}: Student ID '{sid}' is '{student['name']}' in the "
                    f"workbook but '{name}' in the file."
                )
                continue
        elif name:
            matches = by_name.get(normalize_name(name), [])
            if not matches:
                issues.append(f"Row {row_number}: '{name}' is not in the roster.")
                continue
            if len(matches) > 1:
                issues.append(
                    f"Row {row_number}: '{name}' matches more than one student — "
                    "add a Student ID column."
                )
                continue
            student = matches[0]
        else:
            issues.append(f"Row {row_number}: no student name or ID.")
            continue

        raw_mark = row[mark_idx] if mark_idx < len(row) else None
        try:
            value = parse_mark(raw_mark)
        except ValueError:
            issues.append(
                f"Row {row_number} ({student['name']}): '{raw_mark}' is not a valid mark."
            )
            continue

        key = student["id_key"]
        existing = resolved.get(key)
        if existing is None:
            resolved[key] = {"student": student, "row": row_number, "value": value}
            continue
        old_value = existing["value"]
        if old_value is None and value is not None:
            existing["value"] = value
            warnings.append(
                f"Row {row_number} ({student['name']}): earlier blank entry ignored — "
                f"mark {value} used."
            )
        elif value is None:
            if old_value is None:
                warnings.append(
                    f"Row {row_number} ({student['name']}): duplicate blank entry ignored."
                )
            else:
                warnings.append(
                    f"Row {row_number} ({student['name']}): duplicate blank entry ignored — "
                    f"mark {old_value} already given."
                )
        elif old_value != value:
            issues.append(
                f"Row {row_number} ({student['name']}): two different marks "
                f"({old_value} and {value}) for the same student."
            )
        else:
            warnings.append(
                f"Row {row_number} ({student['name']}): duplicate mark {value} ignored."
            )

    if issues:
        raise ConflictError(
            f"Could not {verb} '{exam_name}' — fix these first:\n - " + "\n - ".join(issues),
            issues=issues,
        )

    marks: list[dict] = []
    blanks = 0
    blank_keys: list[str] = []
    for item in resolved.values():
        student = item["student"]
        value = item["value"]
        if value is None:
            blanks += 1
            blank_keys.append(student["id_key"])
            if updating:
                warnings.append(f"Row {item['row']} ({student['name']}): no mark — left unchanged.")
            else:
                warnings.append(f"Row {item['row']} ({student['name']}): no mark — left blank.")
            continue
        marks.append(
            {
                "id_key": student["id_key"],
                "student_id": student["id"],
                "student_name": student["name"],
                "row": student["row"],
                "value": value,
            }
        )
    if not marks:
        raise ConflictError(f"Marks file has no marks to {verb} for '{exam_name}'.")
    return marks, warnings, blanks, blank_keys


def _mark_count(value: int) -> str:
    return f"{value} mark" if value == 1 else f"{value} marks"


def _deletes_phrase(value: int) -> str:
    return "deletes nothing" if not value else f"deletes {_mark_count(value)}"


def _exam_summary_text(exam: str, action: str, summary: dict) -> str:
    if action == "update":
        text = (
            f"Updates {exam}: adds {_mark_count(summary['marks_added'])}, "
            f"changes {_mark_count(summary['marks_changed'])}, "
            f"{_deletes_phrase(summary['marks_deleted'])}."
        )
        if summary["blanks"]:
            text += f" {summary['blanks']} blank mark(s) left unchanged."
        return text
    text = (
        f"Adds 1 exam ({exam}) and {_mark_count(summary['marks_added'])}. "
        f"Changes {_mark_count(summary['marks_changed'])}, "
        f"{_deletes_phrase(summary['marks_deleted'])}."
    )
    if summary["blanks"]:
        text += f" {summary['blanks']} blank mark(s) left empty."
    return text


def _summarize_exam(changeset: dict) -> dict:
    """Recompute counts and plain-English summary from the current changeset."""
    action = changeset.get("exam_action", "add")
    changes = changeset.get("changes", [])
    by_cell = {change["cell"]: change for change in changes}
    draft_base = changeset.get("draft_base", {})
    draft_blanks = changeset.get("draft_blanks", [])
    if action == "update":
        added = sum(
            1 for change in changes if change.get("old") is None and change.get("new") is not None
        )
        changed = sum(
            1
            for change in changes
            if change.get("old") is not None and change.get("new") is not None
        )
        deleted = sum(
            1 for change in changes if change.get("old") is not None and change.get("new") is None
        )
        blanks = sum(1 for cell in draft_blanks if cell not in by_cell)
    else:
        added = sum(1 for change in changes if change.get("new") is not None)
        changed = sum(
            1
            for cell, original in draft_base.items()
            if original is not None and (by_cell.get(cell) or {}).get("new") not in (None, original)
        )
        deleted = sum(
            1
            for cell, original in draft_base.items()
            if original is not None and (by_cell.get(cell) or {}).get("new") is None
        )
        blanks = sum(1 for cell in draft_blanks if (by_cell.get(cell) or {}).get("new") is None)
    summary = {
        "students_added": 0,
        "exams_added": 1 if action == "add" else 0,
        "exams_updated": 1 if action == "update" else 0,
        "marks_added": added,
        "marks_changed": changed,
        "marks_deleted": deleted,
        "blanks": blanks,
    }
    changeset["summary"] = summary
    changeset["summary_text"] = _exam_summary_text(changeset["exam"], action, summary)
    return changeset


def _existing_exam_values(workbook_path: Path, layout: dict, exam: dict) -> dict:
    """Read current marks for an existing exam, refusing formulas or non-numbers."""
    try:
        wb = load_workbook(workbook_path)
    except Exception as exc:  # noqa: BLE001
        raise SheetwrightError(f"Could not open workbook {workbook_path.name}: {exc}") from exc
    try:
        ws = wb[layout["sheet_name"]]
        values: dict[str, object] = {}
        for student in layout["students"]:
            cell = ws.cell(row=student["row"], column=exam["col"])
            value = cell.value
            if isinstance(value, str) and value.startswith("="):
                raise SheetwrightError(
                    f"{workbook_path.name}: exam '{exam['name']}' has a formula for "
                    f"{student['name']} at cell {cell.coordinate}; Sheetwright will not "
                    "overwrite formulas when updating marks."
                )
            if value is not None and (
                isinstance(value, bool) or not isinstance(value, (int, float))
            ):
                raise SheetwrightError(
                    f"{workbook_path.name}: exam '{exam['name']}' has a non-numeric value "
                    f"for {student['name']} at cell {cell.coordinate}; "
                    "this layout is not supported."
                )
            values[student["id_key"]] = value
        return values
    finally:
        wb.close()


def stage_exam(workbook_path, exam_name, marks_path, sheet_name: str | None = None) -> dict:
    """Prepare a working copy that adds a new exam or updates an existing one."""
    workbook_path = _require_xlsx(workbook_path, "Workbook")
    marks_path = _require_file(Path(marks_path), "Marks file")
    exam_name = clean_text(exam_name)
    if not exam_name:
        raise SheetwrightError("Exam name cannot be empty.")

    base_hash = storage.sha256_file(workbook_path)
    layout = workbook.inspect_gradebook(workbook_path, sheet_name=sheet_name)
    norm_exam = norm_header(exam_name)
    existing_exam = next(
        (exam for exam in layout["exam_cols"] if norm_header(exam["name"]) == norm_exam),
        None,
    )
    action = "update" if existing_exam is not None else "add"
    display_exam = existing_exam["name"] if existing_exam is not None else exam_name
    existing_values: dict[str, object] = {}
    if existing_exam is not None:
        existing_values = _existing_exam_values(workbook_path, layout, existing_exam)

    marks, warnings, blanks, blank_keys = _read_marks(
        marks_path, display_exam, layout, updating=action == "update"
    )
    student_by_key = {student["id_key"]: student for student in layout["students"]}
    if existing_exam is not None:
        exam_col = get_column_letter(existing_exam["col"])
        planned_changes: list[dict] = []
        for mark in marks:
            student = student_by_key[mark["id_key"]]
            old_value = existing_values[mark["id_key"]]
            if old_value == mark["value"]:
                continue
            planned_changes.append(
                {
                    "student_id": student["id"],
                    "student_name": student["name"],
                    "row": student["row"],
                    "cell": f"{exam_col}{student['row']}",
                    "old": old_value,
                    "new": mark["value"],
                }
            )
        if not planned_changes:
            raise ConflictError(
                f"No changes needed for '{display_exam}': every mark in {marks_path.name} "
                f"already matches {workbook_path.name}."
            )

    staging_id = datetime.now().strftime("%Y%m%d-%H%M%S") + "-" + uuid4().hex[:6]
    staging_folder = storage.staging_dir(workbook_path, staging_id)
    staged_wb = staging_folder / "workbook.xlsx"
    try:
        staging_folder.mkdir(parents=True, exist_ok=False)
    except OSError as exc:
        raise SheetwrightError(f"Could not create a staging folder: {exc}") from exc
    try:
        shutil.copy2(workbook_path, staged_wb)
        if (
            storage.sha256_file(staged_wb) != base_hash
            or storage.sha256_file(workbook_path) != base_hash
        ):
            raise SheetwrightError(
                "The workbook changed while the preview was being prepared. "
                "Nothing was saved — run add again."
            )
        if existing_exam is not None:
            workbook.update_exam_cells(staged_wb, layout["sheet_name"], exam_col, planned_changes)
            workbook.ensure_hidden_id_column(staged_wb, layout["sheet_name"])
            changes = planned_changes
            average_column = (
                get_column_letter(layout["avg_col"]) if layout["avg_col"] is not None else None
            )
        else:
            result = workbook.add_exam_to_workbook(
                staged_wb, display_exam, marks, sheet_name=layout["sheet_name"]
            )
            changes = result["changes"]
            exam_col = result["exam_column"]
            average_column = result.get("average_column")
        staged_hash = storage.sha256_file(staged_wb)
        preview_marks = {student["id"]: None for student in layout["students"]}
        if existing_exam is not None:
            for student in layout["students"]:
                preview_marks[student["id"]] = existing_values[student["id_key"]]
        for mark in marks:
            preview_marks[mark["student_id"]] = mark["value"]
        changeset = {
            "kind": "exam",
            "exam_action": action,
            "staging_id": staging_id,
            "workbook": str(workbook_path),
            "workbook_name": workbook_path.name,
            "sheet": layout["sheet_name"],
            "exam": display_exam,
            "exam_column": exam_col,
            "average_column": average_column,
            "created_at": datetime.now().astimezone().isoformat(timespec="seconds"),
            "base_sha256": base_hash,
            "staged_sha256": staged_hash,
            "label": (
                f"Before {display_exam} marks were updated"
                if existing_exam is not None
                else f"Before {display_exam} marks were added"
            ),
            "changes": changes,
            "draft_blanks": [f"{exam_col}{student_by_key[key]['row']}" for key in blank_keys],
            "preview_marks": preview_marks,
            "warnings": warnings,
        }
        if existing_exam is not None:
            changeset["original_marks"] = {
                student["id"]: existing_values[student["id_key"]] for student in layout["students"]
            }
        else:
            changeset["draft_base"] = {change["cell"]: change["new"] for change in changes}
        _summarize_exam(changeset)
        storage.write_json_atomic(staging_folder / "changeset.json", changeset)
    except OSError as exc:
        _cleanup_staged_folder(workbook_path, staging_folder)
        raise SheetwrightError(f"Could not prepare the working copy: {exc}") from exc
    except Exception:
        _cleanup_staged_folder(workbook_path, staging_folder)
        raise
    changeset["staging_workbook"] = str(staged_wb)
    return changeset


def _generated_id_factory(used_ids: set[str]):
    """Return a callable that generates the next unused S001-style Student ID."""
    max_number = 0
    for key in used_ids:
        match = re.fullmatch(r"s(\d+)", key)
        if match:
            max_number = max(max_number, int(match.group(1)))
    counter = max_number + 1

    def make() -> str:
        nonlocal counter
        while True:
            candidate = f"S{counter:03d}"
            counter += 1
            if candidate.casefold() not in used_ids:
                used_ids.add(candidate.casefold())
                return candidate

    return make


def _roster_summary_text(summary: dict) -> str:
    parts: list[str] = []
    if summary["students_added"]:
        count = summary["students_added"]
        parts.append(f"adds {count} student" + ("" if count == 1 else "s"))
    if summary["students_updated"]:
        count = summary["students_updated"]
        parts.append(f"renames {count} student" + ("" if count == 1 else "s"))
    text = "Updates class roster: " + ", ".join(parts) + "."
    missing = summary["students_missing"]
    if missing:
        noun = "student" if missing == 1 else "students"
        verb = "is" if missing == 1 else "are"
        text += f" {missing} {noun} in the workbook {verb} not in the new roster — kept unchanged."
    return text


def stage_roster_update(workbook_path, roster_path, sheet_name: str | None = None) -> dict:
    """Stage adding/renaming students from a roster; the original is never touched."""
    workbook_path = _require_xlsx(workbook_path, "Workbook")
    roster_path = _require_file(Path(roster_path), "Roster file")
    base_hash = storage.sha256_file(workbook_path)
    layout = workbook.inspect_gradebook(workbook_path, sheet_name=sheet_name)
    parsed = _read_roster_rows(roster_path)
    entries = parsed["students"]
    has_roster_ids = parsed["has_ids"]
    existing = layout["students"]
    has_workbook_ids = layout.get("id_source") == "workbook"

    by_id = {student["id_key"]: student for student in existing}
    by_name: dict[str, list[dict]] = defaultdict(list)
    for student in existing:
        by_name[student["name_key"]].append(student)

    matched_rows: set[int] = set()
    renamed: list[dict] = []
    added_plan: list[dict] = []
    existing_ids_by_row: dict[int, str] = {}

    if has_workbook_ids and has_roster_ids:
        for entry in entries:
            student = by_id.get(entry["id_key"])
            if student is None:
                added_plan.append(
                    {"id": entry["id"], "name": entry["name"], "roster_row": entry["row"]}
                )
                continue
            matched_rows.add(student["row"])
            if entry["name_key"] != student["name_key"]:
                renamed.append(
                    {
                        "row": student["row"],
                        "student_id": student["id"],
                        "old_name": student["name"],
                        "new_name": entry["name"],
                    }
                )
    elif has_workbook_ids:
        for entry in entries:
            matches = by_name.get(entry["name_key"], [])
            if len(matches) > 1:
                raise ConflictError(
                    f"Roster row {entry['row']}: '{entry['name']}' matches more than one "
                    "student in the workbook — include a Student ID column to update safely."
                )
            if matches:
                matched_rows.add(matches[0]["row"])
            else:
                added_plan.append({"id": None, "name": entry["name"], "roster_row": entry["row"]})
        factory = _generated_id_factory({student["id_key"] for student in existing})
        for added in added_plan:
            added["id"] = factory()
    elif has_roster_ids:
        # The workbook has no ID column yet, so match by unique name and assign IDs now.
        reserved = {entry["id_key"] for entry in entries}
        for entry in entries:
            matches = by_name.get(entry["name_key"], [])
            if len(matches) > 1:
                raise ConflictError(
                    f"Roster row {entry['row']}: '{entry['name']}' matches more than one "
                    "student in the workbook, which has no Student ID column yet — resolve "
                    "the duplicate name first."
                )
            if not matches:
                added_plan.append(
                    {"id": entry["id"], "name": entry["name"], "roster_row": entry["row"]}
                )
                continue
            student = matches[0]
            if student["row"] in matched_rows:
                raise ConflictError(
                    f"Roster row {entry['row']}: '{entry['name']}' appears more than once "
                    "and matches the same workbook student."
                )
            matched_rows.add(student["row"])
            existing_ids_by_row[student["row"]] = entry["id"]
        factory = _generated_id_factory(reserved)
        for student in existing:
            if student["row"] not in existing_ids_by_row:
                existing_ids_by_row[student["row"]] = factory()
    else:
        for entry in entries:
            matches = by_name.get(entry["name_key"], [])
            if len(matches) > 1:
                raise ConflictError(
                    f"Roster row {entry['row']}: '{entry['name']}' matches more than one "
                    "student in the workbook — include a Student ID column to update safely."
                )
            if matches:
                matched_rows.add(matches[0]["row"])
            else:
                added_plan.append({"id": None, "name": entry["name"], "roster_row": entry["row"]})
        for student in existing:
            existing_ids_by_row[student["row"]] = student["id"]
        factory = _generated_id_factory({student["id_key"] for student in existing})
        for added in added_plan:
            added["id"] = factory()

    if not matched_rows:
        raise ConflictError(
            f"This roster has no students in common with {workbook_path.name}. "
            "It does not look like an update for this gradebook — use 'New from roster' "
            "to create a new gradebook."
        )
    missing = [
        {"row": student["row"], "student_id": student["id"], "student_name": student["name"]}
        for student in existing
        if student["row"] not in matched_rows
    ]
    if not added_plan and not renamed:
        raise ConflictError(
            f"No roster changes needed for {workbook_path.name}: every student in "
            f"{roster_path.name} is already in the workbook."
        )

    next_row = max(student["row"] for student in existing) + 1
    added = [
        {
            "row": next_row + index,
            "student_id": added_item["id"],
            "student_name": added_item["name"],
        }
        for index, added_item in enumerate(added_plan)
    ]
    changes = [
        {
            "action": "rename",
            "row": item["row"],
            "student_id": item["student_id"],
            "old_name": item["old_name"],
            "new_name": item["new_name"],
        }
        for item in renamed
    ] + [
        {
            "action": "add",
            "row": item["row"],
            "student_id": item["student_id"],
            "student_name": item["student_name"],
        }
        for item in added
    ]
    summary = {
        "students_added": len(added),
        "students_updated": len(renamed),
        "students_missing": len(missing),
        "exams_added": 0,
        "exams_updated": 0,
        "marks_added": 0,
        "marks_changed": 0,
        "marks_deleted": 0,
        "blanks": 0,
    }
    plan = {
        "name_updates": [
            {"row": item["row"], "old_name": item["old_name"], "new_name": item["new_name"]}
            for item in renamed
        ],
        "new_students": [
            {"id": item["student_id"], "name": item["student_name"]} for item in added
        ],
    }
    if not has_workbook_ids:
        plan["existing_ids"] = existing_ids_by_row

    staging_id = datetime.now().strftime("%Y%m%d-%H%M%S") + "-" + uuid4().hex[:6]
    staging_folder = storage.staging_dir(workbook_path, staging_id)
    staged_wb = staging_folder / "workbook.xlsx"
    try:
        staging_folder.mkdir(parents=True, exist_ok=False)
    except OSError as exc:
        raise SheetwrightError(f"Could not create a staging folder: {exc}") from exc
    try:
        shutil.copy2(workbook_path, staged_wb)
        if (
            storage.sha256_file(staged_wb) != base_hash
            or storage.sha256_file(workbook_path) != base_hash
        ):
            raise SheetwrightError(
                "The workbook changed while the preview was being prepared. "
                "Nothing was saved — try again."
            )
        workbook.update_roster_in_workbook(staged_wb, layout["sheet_name"], plan)
        staged_hash = storage.sha256_file(staged_wb)
        changeset = {
            "kind": "roster",
            "staging_id": staging_id,
            "workbook": str(workbook_path),
            "workbook_name": workbook_path.name,
            "sheet": layout["sheet_name"],
            "created_at": datetime.now().astimezone().isoformat(timespec="seconds"),
            "base_sha256": base_hash,
            "staged_sha256": staged_hash,
            "label": "Before class roster was updated",
            "summary": summary,
            "summary_text": _roster_summary_text(summary),
            "changes": changes,
            "added_students": added,
            "renamed_students": renamed,
            "missing_students": missing,
            "warnings": [],
        }
        storage.write_json_atomic(staging_folder / "changeset.json", changeset)
    except OSError as exc:
        _cleanup_staged_folder(workbook_path, staging_folder)
        raise SheetwrightError(f"Could not prepare the working copy: {exc}") from exc
    except Exception:
        _cleanup_staged_folder(workbook_path, staging_folder)
        raise
    changeset["staging_workbook"] = str(staged_wb)
    return changeset


def _load_changeset(changeset_path: Path, staging_id: str, workbook_path: Path) -> dict:
    try:
        changeset = json.loads(changeset_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise SheetwrightError(f"Could not read staged change '{staging_id}': {exc}") from exc
    invalid = SheetwrightError(
        f"Staged change '{staging_id}' is not valid; nothing was saved — run add again."
    )
    if not isinstance(changeset, dict):
        raise invalid
    if changeset.get("staging_id") != staging_id:
        raise invalid
    recorded_workbook = changeset.get("workbook")
    if not isinstance(recorded_workbook, str):
        raise invalid
    if not _same_path(Path(recorded_workbook).resolve(), workbook_path):
        raise SheetwrightError(
            f"This staged change belongs to a different workbook, not {workbook_path.name}. "
            "Nothing was saved."
        )
    if changeset.get("kind", "exam") not in {"exam", "roster"}:
        raise invalid
    if not isinstance(changeset.get("sheet"), str) or not changeset["sheet"].strip():
        raise invalid
    for field in ("base_sha256", "staged_sha256"):
        value = changeset.get(field)
        if not isinstance(value, str) or not _SHA256_RE.fullmatch(value):
            raise invalid
    changes = changeset.get("changes")
    if not isinstance(changes, list) or not changes:
        raise invalid
    if changeset.get("kind", "exam") == "roster":
        for change in changes:
            if not isinstance(change, dict):
                raise invalid
            action = change.get("action")
            row = change.get("row")
            student_id = change.get("student_id")
            if action not in {"add", "rename"}:
                raise invalid
            if isinstance(row, bool) or not isinstance(row, int) or row < 2:
                raise invalid
            if not isinstance(student_id, str) or not student_id.strip():
                raise invalid
            if action == "add":
                name = change.get("student_name")
                if not isinstance(name, str) or not name.strip():
                    raise invalid
            else:
                for field in ("old_name", "new_name"):
                    name = change.get(field)
                    if not isinstance(name, str) or not name.strip():
                        raise invalid
        return changeset
    if changeset.get("exam_action", "add") not in {"add", "update"}:
        raise invalid
    if not isinstance(changeset.get("exam"), str) or not changeset["exam"].strip():
        raise invalid
    exam_column = changeset.get("exam_column")
    if not isinstance(exam_column, str) or not _COLUMN_RE.fullmatch(exam_column):
        raise invalid
    for change in changes:
        if not isinstance(change, dict):
            raise invalid
        cell_ref = change.get("cell")
        if not isinstance(cell_ref, str) or not _CELL_RE.fullmatch(cell_ref):
            raise invalid
        value = change.get("new")
        if value is not None and (isinstance(value, bool) or not isinstance(value, (int, float))):
            raise invalid
        old = change.get("old")
        if old is not None and (isinstance(old, bool) or not isinstance(old, (int, float))):
            raise invalid
    return changeset


def discard_staging(workbook_path, staging_id: str) -> dict:
    """Remove only a staged working copy; the original workbook is never touched."""
    workbook_path = _require_xlsx(workbook_path, "Workbook")
    staging_folder = storage.staging_dir(workbook_path, staging_id)
    if not staging_folder.exists():
        raise SheetwrightError(f"No staged change '{staging_id}' found for {workbook_path.name}.")
    try:
        shutil.rmtree(staging_folder)
    except OSError as exc:
        raise SheetwrightError(f"Could not discard staged change '{staging_id}': {exc}") from exc
    try:
        storage.staging_root(workbook_path).rmdir()
    except OSError:
        pass
    return {
        "path": str(workbook_path),
        "staging_id": staging_id,
        "summary_text": "Preview discarded. Original workbook unchanged.",
    }


def get_staged_preview(workbook_path, staging_id: str) -> dict:
    """Return a staged change for display, leaving the workbook and staging copy alone."""
    workbook_path = _require_xlsx(workbook_path, "Workbook")
    staging_folder = storage.staging_dir(workbook_path, staging_id)
    changeset_path = staging_folder / "changeset.json"
    if not changeset_path.exists():
        raise SheetwrightError(f"No staged change '{staging_id}' found for {workbook_path.name}.")
    changeset = _load_changeset(changeset_path, staging_id, workbook_path)
    staged_wb = staging_folder / "workbook.xlsx"
    if not staged_wb.exists():
        raise SheetwrightError(f"Staged workbook is missing for '{staging_id}'.")
    changeset["staging_workbook"] = str(staged_wb)
    return changeset


def edit_staged_mark(workbook_path, staging_id: str, student_id, new_value) -> dict:
    """Change one student's mark in a staged exam preview; the original is untouched."""
    workbook_path = _require_xlsx(workbook_path, "Workbook")
    staging_folder = storage.staging_dir(workbook_path, staging_id)
    changeset_path = staging_folder / "changeset.json"
    if not changeset_path.exists():
        raise SheetwrightError(f"No staged change '{staging_id}' found for {workbook_path.name}.")
    changeset = _load_changeset(changeset_path, staging_id, workbook_path)
    if changeset.get("kind", "exam") == "roster":
        raise SheetwrightError("This preview is a roster update; there are no marks to edit.")
    staged_wb = staging_folder / "workbook.xlsx"
    if not staged_wb.exists():
        raise SheetwrightError(f"Staged workbook is missing for '{staging_id}'.")
    if storage.sha256_file(staged_wb) != changeset["staged_sha256"]:
        raise SheetwrightError(
            "The staged workbook was modified after the preview. Nothing was saved — run add again."
        )
    try:
        mark = parse_mark(new_value)
    except ValueError as exc:
        raise SheetwrightError(
            f"'{new_value}' is not a valid mark. Use a number of 0 or more, or clear the mark."
        ) from exc

    layout = workbook.inspect_gradebook(staged_wb, changeset["sheet"])
    student = next(
        (
            candidate
            for candidate in layout["students"]
            if candidate["id_key"] == clean_id(student_id).casefold()
        ),
        None,
    )
    if student is None:
        raise SheetwrightError(f"Student '{student_id}' is not in this preview.")
    cell_ref = f"{changeset['exam_column']}{student['row']}"
    changes = list(changeset["changes"])
    existing_index = next(
        (index for index, change in enumerate(changes) if change.get("cell") == cell_ref),
        None,
    )
    existing = changes[existing_index] if existing_index is not None else None

    try:
        wb = load_workbook(staged_wb)
    except Exception as exc:  # noqa: BLE001
        raise SheetwrightError(f"Could not open the staged workbook: {exc}") from exc
    try:
        ws = wb[changeset["sheet"]]
        current = ws[cell_ref].value
        if isinstance(current, str) and current.startswith("="):
            raise SheetwrightError(
                f"Cell {cell_ref} has a formula; Sheetwright will not overwrite it."
            )
        original = existing.get("old") if existing is not None else current
        prospective = list(changes)
        if mark == original:
            if existing_index is not None:
                prospective.pop(existing_index)
        else:
            entry = {
                "student_id": student["id"],
                "student_name": student["name"],
                "row": student["row"],
                "cell": cell_ref,
                "old": original,
                "new": mark,
            }
            if existing_index is not None:
                prospective[existing_index] = entry
            else:
                prospective.append(entry)
        prospective_marks = (
            dict(changeset["preview_marks"])
            if isinstance(changeset.get("preview_marks"), dict)
            else {}
        )
        prospective_marks[student["id"]] = mark
        if prospective_marks:
            if not any(value is not None for value in prospective_marks.values()):
                raise SheetwrightError("Keep at least one mark in this exam before saving.")
        elif not any(change.get("new") is not None for change in prospective):
            raise SheetwrightError("Keep at least one mark in this exam before saving.")
        if not prospective:
            raise SheetwrightError(
                "No changes left for this exam — discard the preview if you "
                "do not want to save anything."
            )
        ws[cell_ref] = mark
        try:
            wb.save(staged_wb)
        except OSError as exc:
            raise SheetwrightError(f"Could not update the working copy: {exc}") from exc
    finally:
        wb.close()

    changeset["changes"] = prospective
    changeset["staged_sha256"] = storage.sha256_file(staged_wb)
    if isinstance(changeset.get("preview_marks"), dict):
        changeset["preview_marks"][student["id"]] = mark
    _summarize_exam(changeset)
    storage.write_json_atomic(changeset_path, changeset)
    changeset["staging_workbook"] = str(staged_wb)
    return changeset


def approve_staging(workbook_path, staging_id: str) -> dict:
    """Promote the reviewed working copy, keeping the previous version as a checkpoint."""
    workbook_path = _require_xlsx(workbook_path, "Workbook")
    staging_folder = storage.staging_dir(workbook_path, staging_id)
    changeset_path = staging_folder / "changeset.json"
    if not changeset_path.exists():
        raise SheetwrightError(f"No staged change '{staging_id}' found for {workbook_path.name}.")
    changeset = _load_changeset(changeset_path, staging_id, workbook_path)

    storage.ensure_not_locked(workbook_path)
    base_hash = changeset["base_sha256"]
    if base_hash != storage.sha256_file(workbook_path):
        raise SheetwrightError(
            "The original workbook has changed since this preview was made. "
            "Nothing was saved — run add again."
        )

    staged_wb = staging_folder / "workbook.xlsx"
    if not staged_wb.exists():
        raise SheetwrightError(f"Staged workbook is missing for '{staging_id}'.")
    if storage.sha256_file(staged_wb) != changeset["staged_sha256"]:
        raise SheetwrightError(
            "The staged workbook was modified after the preview. Nothing was saved — run add again."
        )
    if changeset.get("kind", "exam") == "roster":
        workbook.validate_staged_roster(staged_wb, changeset)
    else:
        workbook.validate_staged(
            staged_wb,
            changeset["exam"],
            changeset["exam_column"],
            changeset["changes"],
            sheet_name=changeset["sheet"],
        )

    history = storage.load_history(workbook_path)
    entry = storage.create_checkpoint(workbook_path, changeset.get("label") or "Before change")
    checkpoint_path = storage.versions_dir(workbook_path) / entry["checkpoint"]
    entry["new_sha256"] = changeset["staged_sha256"]
    entry["summary"] = changeset.get("summary_text", "")
    try:
        if (
            entry["checkpoint_sha256"] != base_hash
            or storage.sha256_file(workbook_path) != base_hash
        ):
            raise SheetwrightError(
                "The workbook changed while it was being saved. Nothing was saved — try again."
            )
    except Exception:
        _remove_checkpoint_file(workbook_path, entry["checkpoint"])
        raise

    try:
        storage.atomic_replace_from(staged_wb, workbook_path)
    except Exception as exc:
        _remove_checkpoint_file(workbook_path, entry["checkpoint"])
        raise SheetwrightError(f"Could not save {workbook_path.name}: {exc}") from exc

    history["entries"].append(entry)
    removed = storage.trim_history(workbook_path, history)
    try:
        storage.save_history(workbook_path, history)
    except Exception as exc:
        try:
            storage.atomic_replace_from(checkpoint_path, workbook_path)
        except Exception as rollback_exc:
            raise SheetwrightError(
                f"The new version was saved, but its history could not be recorded ({exc}). "
                f"Your previous version is safe at {checkpoint_path}. "
                f"Rolling back also failed: {rollback_exc}."
            ) from exc
        _remove_checkpoint_file(workbook_path, entry["checkpoint"])
        raise SheetwrightError(
            f"Could not record the save, so the workbook was left unchanged: {exc}"
        ) from exc

    storage.delete_checkpoints(workbook_path, removed)
    shutil.rmtree(staging_folder, ignore_errors=True)
    try:
        storage.staging_root(workbook_path).rmdir()
    except OSError:
        pass
    return {
        "path": str(workbook_path),
        "staging_id": staging_id,
        "checkpoint": entry["checkpoint"],
        "summary_text": changeset.get("summary_text", "Saved."),
    }


def _restore_history_entry(
    workbook_path: Path,
    history: dict,
    index: int,
    before_label: str,
) -> tuple[dict, dict]:
    """Swap in a history checkpoint and keep the current workbook as a checkpoint."""
    entry = history["entries"][index]
    checkpoint_name = entry["checkpoint"]
    checkpoint_path = storage.versions_dir(workbook_path) / checkpoint_name
    if not checkpoint_path.exists():
        raise SheetwrightError(f"Checkpoint file is missing: {checkpoint_name}")
    expected_hash = entry.get("checkpoint_sha256")
    if expected_hash and storage.sha256_file(checkpoint_path) != expected_hash:
        raise SheetwrightError(
            f"Checkpoint file '{checkpoint_name}' has changed; refusing to restore it."
        )

    current_entry = storage.create_checkpoint(workbook_path, before_label)
    current_path = storage.versions_dir(workbook_path) / current_entry["checkpoint"]
    try:
        storage.atomic_replace_from(checkpoint_path, workbook_path)
    except Exception as exc:
        _remove_checkpoint_file(workbook_path, current_entry["checkpoint"])
        raise SheetwrightError(f"Could not restore checkpoint: {exc}") from exc

    history["entries"].pop(index)
    history["entries"].append(current_entry)
    removed = storage.trim_history(workbook_path, history)
    try:
        storage.save_history(workbook_path, history)
    except Exception as exc:
        try:
            storage.atomic_replace_from(current_path, workbook_path)
        except Exception as rollback_exc:
            raise SheetwrightError(
                "The previous version was restored, but its history could not be recorded "
                f"({exc}). Your most recent version is safe at {current_path}. "
                f"Rolling back also failed: {rollback_exc}."
            ) from exc
        _remove_checkpoint_file(workbook_path, current_entry["checkpoint"])
        raise SheetwrightError(
            f"Could not record the restore, so the workbook was left unchanged: {exc}"
        ) from exc

    cleanup = list(removed)
    if all(item.get("checkpoint") != checkpoint_name for item in history["entries"]):
        cleanup.append(checkpoint_name)
    storage.delete_checkpoints(workbook_path, cleanup)
    return entry, current_entry


def undo_last(workbook_path) -> dict:
    """Restore the most recent checkpoint; save the current file first so nothing is lost."""
    workbook_path = _require_xlsx(workbook_path, "Workbook")
    history = storage.load_history(workbook_path)
    if not history["entries"]:
        raise SheetwrightError("Nothing to undo for this workbook.")
    storage.ensure_not_locked(workbook_path)

    entry, current_entry = _restore_history_entry(
        workbook_path, history, len(history["entries"]) - 1, "Before undo"
    )
    label = str(entry.get("label") or "previous version")
    return {
        "path": str(workbook_path),
        "restored_checkpoint": entry["checkpoint"],
        "kept_checkpoint": current_entry["checkpoint"],
        "label": label,
        "summary_text": f"Restored previous version ({label}).",
    }


def restore_checkpoint(workbook_path, checkpoint_name: str) -> dict:
    """Restore a chosen saved version, keeping the current workbook as a checkpoint."""
    workbook_path = _require_xlsx(workbook_path, "Workbook")
    if not isinstance(checkpoint_name, str) or not checkpoint_name:
        raise SheetwrightError("Choose a saved version to restore.")
    history = storage.load_history(workbook_path)
    index = next(
        (
            position
            for position, entry in enumerate(history["entries"])
            if entry.get("checkpoint") == checkpoint_name
        ),
        None,
    )
    if index is None:
        raise SheetwrightError(
            f"No saved version named '{checkpoint_name}' found for {workbook_path.name}."
        )
    storage.ensure_not_locked(workbook_path)

    entry, current_entry = _restore_history_entry(workbook_path, history, index, "Before restore")
    label = str(entry.get("label") or "saved version")
    return {
        "path": str(workbook_path),
        "restored_checkpoint": entry["checkpoint"],
        "kept_checkpoint": current_entry["checkpoint"],
        "label": label,
        "saved_at": entry.get("saved_at", ""),
        "summary_text": f"Restored saved version ({label}).",
    }


def list_history(workbook_path) -> list[dict]:
    """Return checkpoint entries for a workbook, oldest first."""
    workbook_path = _require_xlsx(workbook_path, "Workbook")
    return storage.load_history(workbook_path)["entries"]
