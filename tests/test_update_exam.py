from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from sheetwright import (
    ConflictError,
    SheetwrightError,
    approve_staging,
    edit_staged_mark,
    init_gradebook,
    stage_exam,
    storage,
    undo_last,
)
from sheetwright.cli import main


def _make_gradebook(write_csv, tmp_path):
    roster = write_csv(
        tmp_path / "class.csv",
        [
            ["Student ID", "Name"],
            ["S001", "Alice"],
            ["S002", "Ben"],
            ["S003", "Chloe"],
        ],
    )
    book = tmp_path / "Gradebook.xlsx"
    init_gradebook(roster, book)
    return book


def _marks(write_csv, tmp_path, rows, name="marks.csv"):
    return write_csv(tmp_path / name, rows)


def _snapshot(book, sheet="Gradebook") -> dict:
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


def _make_existing_book(tmp_path):
    book = tmp_path / "Class.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Grades"
    ws.column_dimensions["A"].width = 26
    for col, header in enumerate(["Student", "Quiz 1", "Quiz 2", "Average"], start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2F5597")
    rows = [("Alice", 85, 90), ("Ben", 72, 68), ("Chloe", 94, 88)]
    for row, (name, quiz1, quiz2) in enumerate(rows, start=2):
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


def test_update_existing_exam_changes_adds_and_preserves_other_exams(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    first = stage_exam(
        book,
        "Exam 1",
        _marks(
            write_csv,
            tmp_path,
            [["Student", "Exam 1"], ["Alice", "88"], ["Ben", "79"], ["Chloe", ""]],
            "exam1.csv",
        ),
    )
    approve_staging(book, first["staging_id"])
    second = stage_exam(
        book,
        "Exam 2",
        _marks(
            write_csv,
            tmp_path,
            [["Student", "Exam 2"], ["Alice", "70"], ["Ben", "65"], ["Chloe", "80"]],
            "exam2.csv",
        ),
    )
    approve_staging(book, second["staging_id"])
    before = book.read_bytes()
    before_snapshot = _snapshot(book)

    corrected = _marks(
        write_csv,
        tmp_path,
        [
            ["Student", "Exam 1"],
            ["Alice", "95"],
            ["Ben", "79"],
            ["Chloe", "92"],
            ["Alice", "95"],
        ],
        "exam1-fixed.csv",
    )
    changeset = stage_exam(book, "exam 1", corrected)

    assert book.read_bytes() == before
    assert changeset["exam_action"] == "update"
    assert changeset["exam"] == "Exam 1"
    assert changeset["exam_column"] == "C"
    assert changeset["summary"] == {
        "students_added": 0,
        "exams_added": 0,
        "exams_updated": 1,
        "marks_added": 1,
        "marks_changed": 1,
        "marks_deleted": 0,
        "blanks": 0,
    }
    assert changeset["summary_text"] == (
        "Updates Exam 1: adds 1 mark, changes 1 mark, deletes nothing."
    )
    assert [(c["student_name"], c["old"], c["new"]) for c in changeset["changes"]] == [
        ("Alice", 88, 95),
        ("Chloe", None, 92),
    ]
    assert changeset["preview_marks"] == {"S001": 95, "S002": 79, "S003": 92}
    assert changeset["original_marks"] == {"S001": 88, "S002": 79, "S003": None}
    assert any("duplicate mark 95 ignored" in warning for warning in changeset["warnings"])

    staged = _snapshot(Path(changeset["staging_workbook"]))
    assert [row[2] for row in staged["values"][1:]] == [95, 79, 92]
    assert [row[3] for row in staged["values"][1:]] == [70, 65, 80]
    assert staged["values"][1][4].startswith("=IFERROR(AVERAGE(")

    saved = approve_staging(book, changeset["staging_id"])
    assert saved["summary_text"] == changeset["summary_text"]
    after = _snapshot(book)
    assert [row[2] for row in after["values"][1:]] == [95, 79, 92]
    assert [row[3] for row in after["values"][1:]] == [70, 65, 80]
    for row_index in (1, 2, 3):
        assert after["values"][row_index][4] == before_snapshot["values"][row_index][4]

    undo_last(book)
    assert book.read_bytes() == before


def test_update_existing_book_preserves_layout_formulas_hidden_ids_and_sheets(write_csv, tmp_path):
    book = _make_existing_book(tmp_path)
    original = book.read_bytes()
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student", "Quiz 1"], ["Alice", "90"], ["Ben", "65"], ["Chloe", "94"]],
    )

    changeset = stage_exam(book, "quiz 1", marks)

    assert book.read_bytes() == original
    assert changeset["exam_action"] == "update"
    assert changeset["exam_column"] == "B"
    assert changeset["summary"]["marks_added"] == 0
    assert changeset["summary"]["marks_changed"] == 2
    assert changeset["summary"]["marks_deleted"] == 0
    assert [(c["student_name"], c["old"], c["new"]) for c in changeset["changes"]] == [
        ("Alice", 85, 90),
        ("Ben", 72, 65),
    ]
    assert changeset["preview_marks"] == {"S001": 90, "S002": 65, "S003": 94}
    assert changeset["average_column"] == "D"

    wb = load_workbook(Path(changeset["staging_workbook"]))
    try:
        ws = wb["Grades"]
        assert [ws.cell(row=1, column=c).value for c in range(1, 6)] == [
            "Student",
            "Quiz 1",
            "Quiz 2",
            "Average",
            "Student ID",
        ]
        assert [ws.cell(row=r, column=2).value for r in (2, 3, 4)] == [90, 65, 94]
        assert [ws.cell(row=r, column=3).value for r in (2, 3, 4)] == [90, 68, 88]
        assert [ws.cell(row=r, column=4).value for r in (2, 3, 4)] == [
            "=AVERAGE(B2:C2)",
            "=AVERAGE(B3:C3)",
            "=AVERAGE(B4:C4)",
        ]
        assert [ws.cell(row=r, column=5).value for r in (2, 3, 4)] == ["S001", "S002", "S003"]
        assert ws.column_dimensions["E"].hidden is True
        assert ws["A1"].fill.fill_type == "solid"
        assert ws.column_dimensions["A"].width == 26
        assert wb["Notes"]["A1"].value == "Keep this sheet"
        assert wb["Notes"]["B2"].value == 42
    finally:
        wb.close()

    approve_staging(book, changeset["staging_id"])
    after = _snapshot(book, "Grades")
    assert [row[1] for row in after["values"][1:]] == [90, 65, 94]
    assert after["sheets"] == ["Grades", "Notes"]
    assert len(storage.load_history(book)["entries"]) == 1

    undo_last(book)
    assert book.read_bytes() == original


def test_update_existing_exam_reports_no_changes_or_no_marks(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student", "Exam 1"], ["Alice", "88"], ["Ben", "79"]],
        "exam1.csv",
    )
    first = stage_exam(book, "Exam 1", marks)
    approve_staging(book, first["staging_id"])
    original = book.read_bytes()

    same = _marks(
        write_csv,
        tmp_path,
        [["Student", "Exam 1"], ["Alice", "88"]],
        "same.csv",
    )
    with pytest.raises(ConflictError) as excinfo:
        stage_exam(book, "Exam 1", same)
    assert "No changes needed for 'Exam 1'" in str(excinfo.value)
    assert book.read_bytes() == original
    assert not storage.staging_root(book).exists()

    blanks = _marks(
        write_csv,
        tmp_path,
        [["Student", "Exam 1"], ["Alice", ""], ["Ben", ""]],
        "blanks.csv",
    )
    with pytest.raises(ConflictError) as excinfo:
        stage_exam(book, "Exam 1", blanks)
    assert "no marks to update for 'Exam 1'" in str(excinfo.value)
    assert not storage.staging_root(book).exists()


def test_update_existing_exam_keeps_unmentioned_marks_and_warns_about_blanks(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    first = stage_exam(
        book,
        "Exam 1",
        _marks(
            write_csv,
            tmp_path,
            [["Student", "Exam 1"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
            "exam1.csv",
        ),
    )
    approve_staging(book, first["staging_id"])
    original = book.read_bytes()
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student", "Exam 1"], ["Alice", "90"], ["Ben", ""]],
        "partial.csv",
    )

    changeset = stage_exam(book, "Exam 1", marks)

    assert book.read_bytes() == original
    assert changeset["summary"]["marks_added"] == 0
    assert changeset["summary"]["marks_changed"] == 1
    assert changeset["summary"]["marks_deleted"] == 0
    assert changeset["summary"]["blanks"] == 1
    assert "1 blank mark(s) left unchanged." in changeset["summary_text"]
    assert any("Ben): no mark — left unchanged." in w for w in changeset["warnings"])
    assert changeset["preview_marks"] == {"S001": 90, "S002": 79, "S003": 92}

    approve_staging(book, changeset["staging_id"])
    values = _snapshot(book)["values"]
    assert [row[2] for row in values[1:]] == [90, 79, 92]


def test_update_existing_exam_preview_can_clear_and_restore_marks(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    first = stage_exam(
        book,
        "Exam 1",
        _marks(
            write_csv,
            tmp_path,
            [["Student", "Exam 1"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
            "exam1.csv",
        ),
    )
    approve_staging(book, first["staging_id"])
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student", "Exam 1"], ["Alice", "95"]],
        "corrected.csv",
    )
    changeset = stage_exam(book, "Exam 1", marks)

    cleared = edit_staged_mark(book, changeset["staging_id"], "S002", "")
    assert cleared["summary"]["marks_changed"] == 1
    assert cleared["summary"]["marks_deleted"] == 1
    assert cleared["summary_text"] == (
        "Updates Exam 1: adds 0 marks, changes 1 mark, deletes 1 mark."
    )
    assert cleared["preview_marks"] == {"S001": 95, "S002": None, "S003": 92}
    assert cleared["original_marks"]["S002"] == 79
    assert _snapshot(Path(cleared["staging_workbook"]))["values"][2][2] is None

    filled = edit_staged_mark(book, cleared["staging_id"], "S002", "79")
    assert filled["summary"]["marks_deleted"] == 0
    assert filled["preview_marks"]["S002"] == 79

    cleared = edit_staged_mark(book, cleared["staging_id"], "S002", "")
    approve_staging(book, cleared["staging_id"])
    values = _snapshot(book)["values"]
    assert [row[2] for row in values[1:]] == [95, None, 92]
    average = values[1][3]
    assert average.startswith("=IFERROR(AVERAGE(")


def test_update_existing_exam_refuses_formulas_and_non_numeric_marks(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    first = stage_exam(
        book,
        "Exam 1",
        _marks(
            write_csv,
            tmp_path,
            [["Student", "Exam 1"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
            "exam1.csv",
        ),
    )
    approve_staging(book, first["staging_id"])
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student", "Exam 1"], ["Alice", "95"]],
        "corrected.csv",
    )

    wb = load_workbook(book)
    wb["Gradebook"]["C2"] = "=1+1"
    wb.save(book)
    wb.close()
    original = book.read_bytes()
    with pytest.raises(SheetwrightError) as excinfo:
        stage_exam(book, "Exam 1", marks)
    assert "has a formula" in str(excinfo.value)
    assert book.read_bytes() == original
    assert not storage.staging_root(book).exists()

    wb = load_workbook(book)
    wb["Gradebook"]["C2"] = "absent"
    wb.save(book)
    wb.close()
    with pytest.raises(SheetwrightError) as excinfo:
        stage_exam(book, "Exam 1", marks)
    assert "non-numeric value" in str(excinfo.value)
    assert not storage.staging_root(book).exists()


def test_cli_update_exam_preview_wording(write_csv, tmp_path, capsys):
    book = _make_gradebook(write_csv, tmp_path)
    first = stage_exam(
        book,
        "Exam 1",
        _marks(
            write_csv,
            tmp_path,
            [["Student", "Exam 1"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
            "exam1.csv",
        ),
    )
    approve_staging(book, first["staging_id"])
    corrected = _marks(
        write_csv,
        tmp_path,
        [["Student", "Exam 1"], ["Alice", "95"], ["Ben", "79"]],
        "corrected.csv",
    )
    capsys.readouterr()

    code = main(["add", "--workbook", str(book), "--exam", "exam 1", "--marks", str(corrected)])

    assert code == 0
    output = capsys.readouterr().out
    assert "Staged: Updates Exam 1: adds 0 marks, changes 1 mark, deletes nothing." in output
    assert "updating existing exam 'Exam 1' in column C" in output
    assert "Average column: D (formulas stay unchanged)" in output
    assert "Marks to change (1):" in output
    assert "Alice — 88 → 95 (cell C2)" in output
    assert "Original untouched:" in output
