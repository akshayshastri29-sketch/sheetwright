import re
import shutil
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from sheetwright import (
    SheetwrightError,
    get_staged_preview,
    init_gradebook,
    stage_exam,
    storage,
)
from sheetwright.cli import main


def _existing_book(
    tmp_path,
    *,
    sheet_title="Grades",
    with_id=False,
    with_average=True,
    name="Class.xlsx",
):
    path = tmp_path / name
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title
    headers = []
    if with_id:
        headers.append("Student ID")
    headers.extend(["Student", "Quiz 1", "Quiz 2"])
    if with_average:
        headers.append("Average")
    for col, header in enumerate(headers, start=1):
        ws.cell(row=1, column=col, value=header)
    quiz_start = 3 if with_id else 2
    quiz_end = quiz_start + 1
    avg_col = quiz_end + 1
    rows = [("C001", "Alice", 85, 90), ("C002", "Ben", 72, 68), ("C003", "Chloe", 94, 88)]
    for excel_row, (student_id, name_value, quiz1, quiz2) in enumerate(rows, start=2):
        col = 1
        if with_id:
            ws.cell(row=excel_row, column=1, value=student_id)
            col = 2
        ws.cell(row=excel_row, column=col, value=name_value)
        ws.cell(row=excel_row, column=quiz_start, value=quiz1)
        ws.cell(row=excel_row, column=quiz_end, value=quiz2)
        if with_average:
            ws.cell(
                row=excel_row,
                column=avg_col,
                value=f"=AVERAGE({chr(64 + quiz_start)}{excel_row}:"
                f"{chr(64 + quiz_end)}{excel_row})",
            )
    wb.save(path)
    wb.close()
    return path


def _marks(write_csv, tmp_path, rows, name="marks.csv"):
    return write_csv(tmp_path / name, rows)


def test_inspect_generated_gradebook_shows_layout_and_students(roster, tmp_path, capsys):
    book = tmp_path / "Gradebook.xlsx"
    init_gradebook(roster, book)
    original = book.read_bytes()

    assert main(["inspect", "--workbook", str(book)]) == 0

    out = capsys.readouterr().out
    assert "Workbook: Gradebook.xlsx" in out
    assert "Sheet: Gradebook" in out
    assert "Layout: Sheetwright gradebook" in out
    assert "Students: 3 (Alice, Ben, Chloe)" in out
    assert "Existing exams: none yet" in out
    assert "Average column: C (simple AVERAGE formula)" in out
    assert "Student ID column: A (hidden)" in out
    assert book.read_bytes() == original


def test_inspect_existing_gradebook_without_ids_explains_id_will_be_added(tmp_path, capsys):
    book = _existing_book(tmp_path)
    original = book.read_bytes()

    assert main(["inspect", "--workbook", str(book)]) == 0

    out = capsys.readouterr().out
    assert "Sheet: Grades" in out
    assert "Layout: existing gradebook" in out
    assert "Students: 3 (Alice, Ben, Chloe)" in out
    assert "Existing exams: Quiz 1 (column B), Quiz 2 (column C)" in out
    assert "Average column: D (simple AVERAGE formula)" in out
    assert "Student ID column: none yet" in out
    assert "hidden one will be added" in out
    assert book.read_bytes() == original


def test_inspect_existing_gradebook_with_visible_ids_and_no_average(tmp_path, capsys):
    book = _existing_book(tmp_path, with_id=True, with_average=False, name="Ids.xlsx")

    assert main(["inspect", "--workbook", str(book)]) == 0

    out = capsys.readouterr().out
    assert "Existing exams: Quiz 1 (column C), Quiz 2 (column D)" in out
    assert "Average column: none" in out
    assert "Student ID column: A (visible)" in out


def test_inspect_chooses_sheet_when_several_look_like_gradebooks(tmp_path, capsys):
    book = _existing_book(tmp_path, sheet_title="Class A")
    wb = load_workbook(book)
    other = wb.create_sheet("Class B")
    other["A1"] = "Student"
    other["B1"] = "Quiz 1"
    other["A2"] = "Dev"
    other["B2"] = 61
    wb.save(book)
    wb.close()

    code = main(["inspect", "--workbook", str(book)])
    assert code == 1
    err = capsys.readouterr().err
    assert "several sheets" in err
    assert "Class A" in err and "Class B" in err

    assert main(["inspect", "--workbook", str(book), "--sheet", "Class B"]) == 0
    out = capsys.readouterr().out
    assert "Sheet: Class B" in out
    assert "Students: 1 (Dev)" in out
    assert "Existing exams: Quiz 1 (column B)" in out


def test_add_prints_plain_english_preview_with_each_mark(tmp_path, write_csv, capsys):
    book = _existing_book(tmp_path)
    original = book.read_bytes()
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )

    assert main(["add", "--workbook", str(book), "--exam", "Exam 3", "--marks", str(marks)]) == 0

    out = capsys.readouterr().out
    assert "Staged: Adds 1 exam (Exam 3) and 3 marks." in out
    assert "Sheet: Grades — new exam 'Exam 3' in column F" in out
    assert "Average column: D (formulas will include Exam 3)" in out
    assert "Marks to add (3):" in out
    assert "  Alice — 88 (cell F2)" in out
    assert "  Ben — 79 (cell F3)" in out
    assert "  Chloe — 92 (cell F4)" in out
    assert "Original untouched:" in out
    assert "Working copy:" in out
    match = re.search(r"--staging (\S+)", out)
    assert match is not None
    assert book.read_bytes() == original


def test_preview_command_resdisplays_staged_change_without_touching_files(
    tmp_path, write_csv, capsys
):
    book = _existing_book(tmp_path)
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )
    assert main(["add", "--workbook", str(book), "--exam", "Exam 3", "--marks", str(marks)]) == 0
    add_out = capsys.readouterr().out
    staging_id = re.search(r"--staging (\S+)", add_out).group(1)
    original = book.read_bytes()
    staged = Path(storage.staging_dir(book, staging_id) / "workbook.xlsx")
    staged_bytes = staged.read_bytes()

    assert main(["preview", "--workbook", str(book), "--staging", staging_id]) == 0

    out = capsys.readouterr().out
    assert "Preview: Adds 1 exam (Exam 3) and 3 marks." in out
    assert "Sheet: Grades — new exam 'Exam 3' in column F" in out
    assert "Marks to add (3):" in out
    assert "  Alice — 88 (cell F2)" in out
    assert f"Approve with: sheetwright approve --workbook {book} --staging {staging_id}" in out
    assert book.read_bytes() == original
    assert staged.read_bytes() == staged_bytes


def test_preview_shows_notes_for_blank_and_ignored_duplicates(tmp_path, write_csv, capsys):
    book = _existing_book(tmp_path)
    marks = _marks(
        write_csv,
        tmp_path,
        [
            ["Student", "Exam 3"],
            ["Alice", ""],
            ["Alice", "88"],
            ["Ben", "79"],
            ["Ben", "79"],
            ["Chloe", ""],
        ],
    )

    assert main(["add", "--workbook", str(book), "--exam", "Exam 3", "--marks", str(marks)]) == 0

    out = capsys.readouterr().out
    assert "1 blank mark(s) left empty." in out
    assert "Notes:" in out
    assert "earlier blank entry ignored" in out
    assert "duplicate mark 79 ignored" in out
    assert "Chloe): no mark — left blank." in out
    assert "  Alice — 88 (cell F2)" in out


def test_preview_rejects_missing_or_wrong_workbook_staging(tmp_path, write_csv, capsys):
    book = _existing_book(tmp_path)
    other = _existing_book(tmp_path, name="Other.xlsx")
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )
    changeset = stage_exam(book, "Exam 3", marks)

    code = main(["preview", "--workbook", str(book), "--staging", "missing-id"])
    assert code == 1
    assert "No staged change 'missing-id'" in capsys.readouterr().err

    shutil.copytree(
        storage.staging_dir(book, changeset["staging_id"]),
        storage.staging_dir(other, changeset["staging_id"]),
    )
    code = main(["preview", "--workbook", str(other), "--staging", changeset["staging_id"]])
    assert code == 1
    assert "different workbook" in capsys.readouterr().err


def test_inspect_refuses_unsupported_average_formula(tmp_path, capsys):
    book = _existing_book(tmp_path)
    wb = load_workbook(book)
    wb["Grades"]["D2"] = "=B2*0.6+C2*0.4"
    wb.save(book)
    wb.close()

    code = main(["inspect", "--workbook", str(book)])

    assert code == 1
    assert "simple AVERAGE" in capsys.readouterr().err


def test_get_staged_preview_includes_average_column_metadata(tmp_path, write_csv):
    book = _existing_book(tmp_path)
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )
    changeset = stage_exam(book, "Exam 3", marks)

    preview = get_staged_preview(book, changeset["staging_id"])

    assert preview["sheet"] == "Grades"
    assert preview["exam_column"] == "F"
    assert preview["average_column"] == "D"
    assert [change["student_name"] for change in preview["changes"]] == ["Alice", "Ben", "Chloe"]
    assert Path(preview["staging_workbook"]).exists()
    with pytest.raises(SheetwrightError) as excinfo:
        get_staged_preview(book, "missing-id")
    assert "No staged change" in str(excinfo.value)
