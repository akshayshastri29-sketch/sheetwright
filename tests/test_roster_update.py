from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from sheetwright import (
    ConflictError,
    SheetwrightError,
    approve_staging,
    edit_staged_mark,
    get_staged_preview,
    init_gradebook,
    stage_exam,
    stage_roster_update,
    storage,
    undo_last,
)
from sheetwright.cli import main
from sheetwright.desktop import DesktopState


def _roster(write_csv, path, rows):
    return write_csv(path, [["Student ID", "Name"], *rows])


def _make_gradebook(write_csv, tmp_path, roster_rows=None):
    roster_rows = roster_rows or [["S001", "Alice"], ["S002", "Ben"], ["S003", "Chloe"]]
    roster = _roster(write_csv, tmp_path / "class.csv", roster_rows)
    book = tmp_path / "Gradebook.xlsx"
    init_gradebook(roster, book)
    return book


def _marks(write_csv, path, rows):
    return write_csv(path, [["Student", "Exam 1"], *rows])


def _snapshot(book, sheet="Gradebook"):
    wb = load_workbook(book)
    try:
        ws = wb[sheet]
        return {
            "values": [
                [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
                for r in range(1, ws.max_row + 1)
            ],
            "sheets": list(wb.sheetnames),
        }
    finally:
        wb.close()


def _make_existing_book(tmp_path, with_ids=False):
    book = tmp_path / "Class.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Grades"
    headers = (
        ["Student ID", "Student", "Quiz 1", "Quiz 2", "Average"]
        if with_ids
        else [
            "Student",
            "Quiz 1",
            "Quiz 2",
            "Average",
        ]
    )
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2F5597")
    ws.column_dimensions["A"].width = 26
    rows = [("Alice", 85, 90), ("Ben", 72, 68), ("Chloe", 94, 88)]
    for row, (name, quiz1, quiz2) in enumerate(rows, start=2):
        if with_ids:
            ws.cell(row=row, column=1, value=f"C00{row - 1}")
            ws.cell(row=row, column=2, value=name)
            ws.cell(row=row, column=3, value=quiz1)
            ws.cell(row=row, column=4, value=quiz2)
            ws.cell(row=row, column=5, value=f"=AVERAGE(C{row}:D{row})").number_format = "0.00"
        else:
            ws.cell(row=row, column=1, value=name)
            ws.cell(row=row, column=2, value=quiz1)
            ws.cell(row=row, column=3, value=quiz2)
            ws.cell(row=row, column=4, value=f"=AVERAGE(B{row}:C{row})").number_format = "0.00"
    notes = wb.create_sheet("Notes")
    notes["A1"] = "Keep this sheet"
    notes["B2"] = 42
    wb.save(book)
    wb.close()
    return book


def test_roster_update_adds_renames_and_keeps_missing_students(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    exam = _marks(
        write_csv,
        tmp_path / "exam1.csv",
        [["Alice", "80"], ["Ben", "70"], ["Chloe", "90"]],
    )
    first = stage_exam(book, "Exam 1", exam)
    approve_staging(book, first["staging_id"])
    before = book.read_bytes()
    before_snapshot = _snapshot(book)
    updated_roster = _roster(
        write_csv,
        tmp_path / "new-class.csv",
        [["S001", "Alice"], ["S002", "Benjamin"], ["S004", "Dana"]],
    )

    changeset = stage_roster_update(book, updated_roster)

    assert book.read_bytes() == before
    assert changeset["kind"] == "roster"
    assert changeset["sheet"] == "Gradebook"
    assert changeset["summary"] == {
        "students_added": 1,
        "students_updated": 1,
        "students_missing": 1,
        "exams_added": 0,
        "exams_updated": 0,
        "marks_added": 0,
        "marks_changed": 0,
        "marks_deleted": 0,
        "blanks": 0,
    }
    assert changeset["summary_text"] == (
        "Updates class roster: adds 1 student, renames 1 student. "
        "1 student in the workbook is not in the new roster — kept unchanged."
    )
    assert changeset["changes"] == [
        {
            "action": "rename",
            "row": 3,
            "student_id": "S002",
            "old_name": "Ben",
            "new_name": "Benjamin",
        },
        {
            "action": "add",
            "row": 5,
            "student_id": "S004",
            "student_name": "Dana",
        },
    ]
    assert changeset["missing_students"] == [
        {"row": 4, "student_id": "S003", "student_name": "Chloe"}
    ]

    staged = _snapshot(Path(changeset["staging_workbook"]))
    assert staged["values"][0][:4] == ["Student ID", "Student Name", "Exam 1", "Average"]
    assert [row[1] for row in staged["values"][1:]] == ["Alice", "Benjamin", "Chloe", "Dana"]
    assert [row[0] for row in staged["values"][1:]] == ["S001", "S002", "S003", "S004"]
    assert [row[2] for row in staged["values"][1:]] == [80, 70, 90, None]
    assert staged["values"][4][3] == '=IFERROR(AVERAGE(C5:C5),"")'
    wb = load_workbook(Path(changeset["staging_workbook"]))
    try:
        ws = wb["Gradebook"]
        assert ws.column_dimensions["A"].hidden is True
        assert ws["A5"].data_type == "s"
        assert ws["D5"].number_format == "0.00"
        for row in (2, 3, 4):
            assert ws.cell(row=row, column=4).value == before_snapshot["values"][row - 1][3]
    finally:
        wb.close()

    saved = approve_staging(book, changeset["staging_id"])
    assert saved["summary_text"] == changeset["summary_text"]
    after = _snapshot(book)
    assert [row[1] for row in after["values"][1:]] == ["Alice", "Benjamin", "Chloe", "Dana"]
    assert [row[2] for row in after["values"][1:]] == [80, 70, 90, None]
    assert len(storage.load_history(book)["entries"]) == 2

    undo_last(book)
    assert book.read_bytes() == before


def test_roster_without_ids_matches_by_name_and_generates_next_ids(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    roster = write_csv(
        tmp_path / "names-only.csv",
        [["Name"], ["Alice"], ["Ben"], ["Dana"]],
    )
    original = book.read_bytes()

    changeset = stage_roster_update(book, roster)

    assert book.read_bytes() == original
    assert changeset["added_students"] == [{"row": 5, "student_id": "S004", "student_name": "Dana"}]
    assert changeset["renamed_students"] == []
    assert changeset["missing_students"] == [
        {"row": 4, "student_id": "S003", "student_name": "Chloe"}
    ]
    assert changeset["summary_text"] == (
        "Updates class roster: adds 1 student. "
        "1 student in the workbook is not in the new roster — kept unchanged."
    )
    staged = _snapshot(Path(changeset["staging_workbook"]))
    assert [row[0] for row in staged["values"][1:]] == ["S001", "S002", "S003", "S004"]
    assert staged["values"][4][1] == "Dana"
    assert staged["values"][4][2] is None

    approve_staging(book, changeset["staging_id"])
    after = _snapshot(book)
    assert [row[0] for row in after["values"][1:]] == ["S001", "S002", "S003", "S004"]
    assert [row[1] for row in after["values"][1:]] == ["Alice", "Ben", "Chloe", "Dana"]


def test_roster_update_adds_hidden_ids_to_existing_layout_and_keeps_formulas_sheets(
    write_csv, tmp_path
):
    book = _make_existing_book(tmp_path)
    original = book.read_bytes()
    before = _snapshot(book, "Grades")
    roster = _roster(
        write_csv,
        tmp_path / "roster.csv",
        [["C001", "Alice"], ["C002", "Ben"], ["C004", "Dana"]],
    )

    changeset = stage_roster_update(book, roster)

    assert book.read_bytes() == original
    assert changeset["sheet"] == "Grades"
    assert changeset["summary"]["students_added"] == 1
    assert changeset["summary"]["students_missing"] == 1
    staged = _snapshot(Path(changeset["staging_workbook"]), "Grades")
    assert staged["values"][0] == [
        "Student",
        "Quiz 1",
        "Quiz 2",
        "Average",
        "Student ID",
    ]
    assert [row[0] for row in staged["values"][1:]] == ["Alice", "Ben", "Chloe", "Dana"]
    assert [row[4] for row in staged["values"][1:]] == ["C001", "C002", "S001", "C004"]
    assert [row[1] for row in staged["values"][1:]] == [85, 72, 94, None]
    assert staged["values"][4][3] == "=AVERAGE(B5:C5)"
    for row in (2, 3, 4):
        assert staged["values"][row - 1][3] == before["values"][row - 1][3]
    assert staged["sheets"] == ["Grades", "Notes"]
    wb = load_workbook(Path(changeset["staging_workbook"]))
    try:
        ws = wb["Grades"]
        assert ws.column_dimensions["E"].hidden is True
        assert ws["A1"].fill.fill_type == "solid"
        assert ws.column_dimensions["A"].width == 26
        assert ws["E5"].number_format == "@"
        assert wb["Notes"]["A1"].value == "Keep this sheet"
        assert wb["Notes"]["B2"].value == 42
    finally:
        wb.close()

    approve_staging(book, changeset["staging_id"])
    after = _snapshot(book, "Grades")
    assert [row[4] for row in after["values"][1:]] == ["C001", "C002", "S001", "C004"]
    assert after["sheets"] == ["Grades", "Notes"]

    undo_last(book)
    assert book.read_bytes() == original


def test_roster_without_ids_adds_hidden_ids_to_existing_layout(write_csv, tmp_path):
    book = _make_existing_book(tmp_path)
    roster = write_csv(
        tmp_path / "names.csv",
        [["Student"], ["Alice"], ["Ben"], ["Dana"]],
    )

    changeset = stage_roster_update(book, roster)

    assert changeset["added_students"] == [{"row": 5, "student_id": "S004", "student_name": "Dana"}]
    assert changeset["missing_students"] == [
        {"row": 4, "student_id": "S003", "student_name": "Chloe"}
    ]
    staged = _snapshot(Path(changeset["staging_workbook"]), "Grades")
    assert [row[4] for row in staged["values"][1:]] == ["S001", "S002", "S003", "S004"]
    assert staged["values"][4][0] == "Dana"
    assert staged["values"][4][3] == "=AVERAGE(B5:C5)"

    approve_staging(book, changeset["staging_id"])
    after = _snapshot(book, "Grades")
    assert [row[0] for row in after["values"][1:]] == ["Alice", "Ben", "Chloe", "Dana"]
    assert after["values"][4][4] == "S004"


def test_roster_with_ids_updates_existing_layout_that_already_has_ids(write_csv, tmp_path):
    book = _make_existing_book(tmp_path, with_ids=True)
    original = book.read_bytes()
    roster = _roster(
        write_csv,
        tmp_path / "roster.csv",
        [["C001", "Alicia"], ["C002", "Ben"], ["C004", "Dana"]],
    )

    changeset = stage_roster_update(book, roster)

    assert book.read_bytes() == original
    assert changeset["renamed_students"] == [
        {"row": 2, "student_id": "C001", "old_name": "Alice", "new_name": "Alicia"}
    ]
    assert changeset["added_students"] == [{"row": 5, "student_id": "C004", "student_name": "Dana"}]
    staged = _snapshot(Path(changeset["staging_workbook"]), "Grades")
    assert [row[0] for row in staged["values"][1:]] == ["C001", "C002", "C003", "C004"]
    assert [row[1] for row in staged["values"][1:]] == ["Alicia", "Ben", "Chloe", "Dana"]
    assert staged["values"][1][2:4] == [85, 90]
    assert staged["values"][4][4] == "=AVERAGE(C5:D5)"

    approve_staging(book, changeset["staging_id"])
    after = _snapshot(book, "Grades")
    assert [row[1] for row in after["values"][1:]] == ["Alicia", "Ben", "Chloe", "Dana"]


def test_roster_refuses_no_changes_no_overlap_ambiguous_names_and_bad_average(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    same = _roster(
        write_csv,
        tmp_path / "same.csv",
        [["S001", "Alice"], ["S002", "Ben"], ["S003", "Chloe"]],
    )
    original = book.read_bytes()
    with pytest.raises(ConflictError) as excinfo:
        stage_roster_update(book, same)
    assert "No roster changes needed" in str(excinfo.value)
    assert book.read_bytes() == original
    assert not storage.staging_root(book).exists()

    unrelated = _roster(write_csv, tmp_path / "other.csv", [["S900", "Zara"]])
    with pytest.raises(ConflictError) as excinfo:
        stage_roster_update(book, unrelated)
    assert "no students in common" in str(excinfo.value)
    assert not storage.staging_root(book).exists()

    dup_dir = tmp_path / "dup"
    dup_dir.mkdir()
    duplicate_book = _make_gradebook(
        write_csv,
        dup_dir,
        [["S001", "Chen"], ["S002", "Chen"], ["S003", "Dev"]],
    )
    duplicate_roster = write_csv(
        tmp_path / "chen.csv",
        [["Name"], ["Chen"], ["Dev"]],
    )
    with pytest.raises(ConflictError) as excinfo:
        stage_roster_update(duplicate_book, duplicate_roster)
    assert "matches more than one student" in str(excinfo.value)
    assert not storage.staging_root(duplicate_book).exists()


def test_roster_update_refuses_custom_average_and_content_below_rows(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    exam = _marks(write_csv, tmp_path / "exam1.csv", [["Alice", "80"], ["Ben", "70"]])
    first = stage_exam(book, "Exam 1", exam)
    approve_staging(book, first["staging_id"])
    roster = _roster(write_csv, tmp_path / "roster.csv", [["S001", "Alice"], ["S004", "Dana"]])

    wb = load_workbook(book)
    wb["Gradebook"]["D4"] = "=1+1"
    wb.save(book)
    wb.close()
    original = book.read_bytes()
    with pytest.raises(SheetwrightError) as excinfo:
        stage_roster_update(book, roster)
    assert "simple AVERAGE" in str(excinfo.value)
    assert book.read_bytes() == original
    assert not storage.staging_root(book).exists()

    wb = load_workbook(book)
    wb["Gradebook"]["D4"] = '=IFERROR(AVERAGE(C4:C4),"")'
    wb["Gradebook"]["C5"] = 55
    wb.save(book)
    wb.close()
    with pytest.raises(SheetwrightError) as excinfo:
        stage_roster_update(book, roster)
    assert "already has content" in str(excinfo.value)
    assert not storage.staging_root(book).exists()


def test_roster_preview_cannot_edit_marks_and_detects_tampering(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    roster = _roster(write_csv, tmp_path / "roster.csv", [["S001", "Alice"], ["S004", "Dana"]])

    changeset = stage_roster_update(book, roster)

    preview = get_staged_preview(book, changeset["staging_id"])
    assert preview["kind"] == "roster"
    assert preview["summary_text"] == changeset["summary_text"]
    with pytest.raises(SheetwrightError) as excinfo:
        edit_staged_mark(book, changeset["staging_id"], "S001", "90")
    assert "roster update" in str(excinfo.value)

    staged = Path(changeset["staging_workbook"])
    with open(staged, "ab") as handle:
        handle.write(b"tampered")
    with pytest.raises(SheetwrightError) as excinfo:
        approve_staging(book, changeset["staging_id"])
    assert "modified after the preview" in str(excinfo.value)
    assert not storage.load_history(book)["entries"]


def test_desktop_state_prepares_roster_preview_and_saves(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    roster = _roster(write_csv, tmp_path / "roster.csv", [["S001", "Alice"], ["S004", "Dana"]])
    state = DesktopState()

    with pytest.raises(SheetwrightError) as excinfo:
        state.prepare_roster_preview(roster)
    assert "Choose a gradebook" in str(excinfo.value)

    state.choose_workbook(book)
    assert state.classify(roster)["kind"] == "roster"
    changeset = state.prepare_roster_preview(roster)
    assert state.changeset is changeset
    assert changeset["summary"]["students_added"] == 1
    with pytest.raises(SheetwrightError) as excinfo:
        state.prepare_roster_preview(roster)
    assert "preview is already open" in str(excinfo.value)
    with pytest.raises(SheetwrightError) as excinfo:
        state.edit_mark("S001", "90")
    assert "roster update" in str(excinfo.value)

    saved = state.approve()
    assert saved["summary_text"] == changeset["summary_text"]
    assert state.last_result["kind"] == "saved"
    assert state.changeset is None
    assert state.inspection["student_count"] == 4
    assert [student["id"] for student in state.inspection["students"]] == [
        "S001",
        "S002",
        "S003",
        "S004",
    ]


def test_cli_update_roster_preview_and_approve(write_csv, tmp_path, capsys):
    book = _make_gradebook(write_csv, tmp_path)
    roster = _roster(
        write_csv,
        tmp_path / "roster.csv",
        [["S001", "Alice"], ["S002", "Benjamin"], ["S004", "Dana"]],
    )
    capsys.readouterr()

    code = main(["update-roster", "--workbook", str(book), "--roster", str(roster)])

    assert code == 0
    output = capsys.readouterr().out
    assert "Staged: Updates class roster: adds 1 student, renames 1 student." in output
    assert "Sheet: Gradebook — class roster update" in output
    assert "Students to add (1):" in output
    assert "Dana — Student ID S004 (row 5)" in output
    assert "Students to rename (1):" in output
    assert "Ben → Benjamin — Student ID S002 (row 3)" in output
    assert "In the workbook but not the new roster (1) — kept unchanged:" in output
    assert "Chloe — Student ID S003 (row 4)" in output
    assert "Original untouched:" in output
    assert "Approve with: sheetwright approve" in output
