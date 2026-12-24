import re
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from sheetwright import (
    SheetwrightError,
    approve_staging,
    list_history,
    stage_exam,
    storage,
    undo_last,
)
from sheetwright.cli import main


def _style_header(cell) -> None:
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="2F5597")


def _make_existing_gradebook(path, sheet_title="Grades", include_average=True):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title
    headers = ["Student", "Quiz 1", "Quiz 2"]
    if include_average:
        headers.append("Average")
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=header)
        _style_header(cell)
    ws.column_dimensions["A"].width = 26
    rows = [("Alice", 85, 90), ("Ben", 72, 68), ("Chloe", 94, 88)]
    for excel_row, (name, quiz1, quiz2) in enumerate(rows, start=2):
        ws.cell(row=excel_row, column=1, value=name)
        ws.cell(row=excel_row, column=2, value=quiz1)
        ws.cell(row=excel_row, column=3, value=quiz2)
        if include_average:
            ws.cell(
                row=excel_row,
                column=4,
                value=f"=AVERAGE(B{excel_row}:C{excel_row})",
            ).number_format = "0.00"
    notes = wb.create_sheet("Notes")
    notes["A1"] = "Keep this sheet"
    notes["A2"] = f"={sheet_title}!B2"
    notes["B2"] = 42
    wb.save(path)
    wb.close()
    return path


def _marks(write_csv, path, rows):
    return write_csv(path, rows)


def test_add_exam_to_existing_gradebook_preserves_layout_and_other_sheets(write_csv, tmp_path):
    book = _make_existing_gradebook(tmp_path / "Class.xlsx")
    original = book.read_bytes()
    marks = _marks(
        write_csv,
        tmp_path / "exam3.csv",
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )

    changeset = stage_exam(book, "Exam 3", marks)

    assert book.read_bytes() == original
    assert changeset["sheet"] == "Grades"
    assert changeset["exam_column"] == "F"
    assert "Adds 1 exam (Exam 3) and 3 marks" in changeset["summary_text"]

    staged = Path(changeset["staging_workbook"])
    wb = load_workbook(staged)
    try:
        ws = wb["Grades"]
        assert [ws.cell(row=1, column=c).value for c in range(1, 7)] == [
            "Student",
            "Quiz 1",
            "Quiz 2",
            "Average",
            "Student ID",
            "Exam 3",
        ]
        assert ws["A1"].font.bold is True
        assert ws["A1"].fill.fill_type == "solid"
        assert ws.column_dimensions["A"].width == 26
        assert ws["B2"].value == 85
        assert ws["C2"].value == 90
        assert ws["D2"].value == "=AVERAGE(B2:C2,F2)"
        assert ws["D2"].number_format == "0.00"
        assert ws["E1"].value == "Student ID"
        assert ws.column_dimensions["E"].hidden is True
        assert [ws.cell(row=r, column=5).value for r in (2, 3, 4)] == ["S001", "S002", "S003"]
        assert [ws.cell(row=r, column=6).value for r in (2, 3, 4)] == [88, 79, 92]
        assert ws["F1"].font.bold is True
        assert ws["F1"].fill.fill_type == "solid"

        notes = wb["Notes"]
        assert notes["A1"].value == "Keep this sheet"
        assert notes["A2"].value == "=Grades!B2"
        assert notes["B2"].value == 42
    finally:
        wb.close()

    approve_staging(book, changeset["staging_id"])
    assert book.read_bytes() != original
    entries = list_history(book)
    assert len(entries) == 1
    assert (book.parent / "Versions" / entries[0]["checkpoint"]).read_bytes() == original

    undo_last(book)
    assert book.read_bytes() == original


def test_second_exam_on_existing_gradebook_keeps_existing_columns_and_ids(write_csv, tmp_path):
    book = _make_existing_gradebook(tmp_path / "Class.xlsx")
    first_marks = _marks(
        write_csv,
        tmp_path / "exam3.csv",
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )
    first = stage_exam(book, "Exam 3", first_marks)
    approve_staging(book, first["staging_id"])

    second_marks = _marks(
        write_csv,
        tmp_path / "exam4.csv",
        [["Student", "Exam 4"], ["Alice", "90"], ["Ben", "80"], ["Chloe", "95"]],
    )
    second = stage_exam(book, "Exam 4", second_marks)

    assert second["exam_column"] == "G"
    wb = load_workbook(Path(second["staging_workbook"]))
    try:
        ws = wb["Grades"]
        assert [ws.cell(row=1, column=c).value for c in range(1, 8)] == [
            "Student",
            "Quiz 1",
            "Quiz 2",
            "Average",
            "Student ID",
            "Exam 3",
            "Exam 4",
        ]
        assert ws["A2"].value == "Alice"
        assert ws["B2"].value == 85
        assert ws["C2"].value == 90
        assert ws["D2"].value == "=AVERAGE(B2:C2,F2,G2)"
        assert [ws.cell(row=r, column=5).value for r in (2, 3, 4)] == ["S001", "S002", "S003"]
        assert [ws.cell(row=r, column=6).value for r in (2, 3, 4)] == [88, 79, 92]
        assert [ws.cell(row=r, column=7).value for r in (2, 3, 4)] == [90, 80, 95]
        assert ws.column_dimensions["E"].hidden is True
    finally:
        wb.close()

    approve_staging(book, second["staging_id"])
    wb = load_workbook(book)
    try:
        ws = wb["Grades"]
        assert ws["D4"].value == "=AVERAGE(B4:C4,F4,G4)"
        assert ws["G3"].value == 80
    finally:
        wb.close()


def test_existing_gradebook_with_student_ids_matches_by_id_and_keeps_iferror_formula(
    write_csv, tmp_path
):
    book = tmp_path / "WithIds.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Grades"
    for col, header in enumerate(["Student ID", "Student", "Exam 1", "Average"], start=1):
        ws.cell(row=1, column=col, value=header)
    rows = [("C001", "Alice", 70), ("C002", "Ben", 80)]
    for excel_row, (student_id, name, mark) in enumerate(rows, start=2):
        ws.cell(row=excel_row, column=1, value=student_id)
        ws.cell(row=excel_row, column=2, value=name)
        ws.cell(row=excel_row, column=3, value=mark)
        ws.cell(
            row=excel_row,
            column=4,
            value=f'=IFERROR(AVERAGE(C{excel_row}:C{excel_row}),"")',
        )
    wb.save(book)
    wb.close()

    marks = _marks(
        write_csv,
        tmp_path / "exam2.csv",
        [["Student ID", "Exam 2"], ["C001", "77"], ["C002", "88"]],
    )
    changeset = stage_exam(book, "Exam 2", marks)

    assert changeset["exam_column"] == "E"
    wb = load_workbook(Path(changeset["staging_workbook"]))
    try:
        ws = wb["Grades"]
        assert [ws.cell(row=1, column=c).value for c in range(1, 6)] == [
            "Student ID",
            "Student",
            "Exam 1",
            "Average",
            "Exam 2",
        ]
        assert ws["D2"].value == '=IFERROR(AVERAGE(C2:C2,E2),"")'
        assert [ws.cell(row=r, column=5).value for r in (2, 3)] == [77, 88]
        assert [ws.cell(row=r, column=1).value for r in (2, 3)] == ["C001", "C002"]
    finally:
        wb.close()

    approve_staging(book, changeset["staging_id"])


def test_existing_gradebook_without_average_column_still_adds_exam(write_csv, tmp_path):
    book = _make_existing_gradebook(tmp_path / "NoAverage.xlsx", include_average=False)
    marks = _marks(
        write_csv,
        tmp_path / "exam3.csv",
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )

    changeset = stage_exam(book, "Exam 3", marks)
    approve_staging(book, changeset["staging_id"])

    wb = load_workbook(book)
    try:
        ws = wb["Grades"]
        assert [ws.cell(row=1, column=c).value for c in range(1, 6)] == [
            "Student",
            "Quiz 1",
            "Quiz 2",
            "Student ID",
            "Exam 3",
        ]
        assert [ws.cell(row=r, column=5).value for r in (2, 3, 4)] == [88, 79, 92]
        assert ws.column_dimensions["D"].hidden is True
    finally:
        wb.close()


def test_existing_custom_or_partial_average_formula_is_refused(write_csv, tmp_path):
    book = _make_existing_gradebook(tmp_path / "Custom.xlsx")
    wb = load_workbook(book)
    wb["Grades"]["D2"] = "=B2*0.6+C2*0.4"
    wb.save(book)
    wb.close()
    original = book.read_bytes()
    marks = _marks(
        write_csv,
        tmp_path / "exam3.csv",
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )

    with pytest.raises(SheetwrightError) as excinfo:
        stage_exam(book, "Exam 3", marks)

    assert "simple AVERAGE" in str(excinfo.value)
    assert "will not guess" in str(excinfo.value)
    assert book.read_bytes() == original
    assert not storage.staging_root(book).exists()

    wb = load_workbook(book)
    wb["Grades"]["D2"] = "=AVERAGE(B2:B2)"
    wb.save(book)
    wb.close()
    with pytest.raises(SheetwrightError) as excinfo:
        stage_exam(book, "Exam 3", marks)
    assert "simple AVERAGE" in str(excinfo.value)


def test_existing_non_numeric_extra_column_is_refused(write_csv, tmp_path):
    book = _make_existing_gradebook(tmp_path / "NotesColumn.xlsx")
    wb = load_workbook(book)
    ws = wb["Grades"]
    ws["C1"] = "Notes"
    ws["C2"] = "needs help"
    ws["D2"] = "=AVERAGE(B2:B2)"
    ws["C3"] = None
    ws["C4"] = None
    wb.save(book)
    wb.close()
    marks = _marks(
        write_csv,
        tmp_path / "exam3.csv",
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )

    with pytest.raises(SheetwrightError) as excinfo:
        stage_exam(book, "Exam 3", marks)

    assert "non-numeric value" in str(excinfo.value)
    assert "Notes" in str(excinfo.value)


def test_multiple_candidate_sheets_need_sheet_choice(write_csv, tmp_path, capsys):
    book = _make_existing_gradebook(tmp_path / "TwoClasses.xlsx", sheet_title="Class A")
    wb = load_workbook(book)
    other = wb.create_sheet("Class B")
    for col, header in enumerate(["Student", "Quiz 1", "Average"], start=1):
        other.cell(row=1, column=col, value=header)
    for excel_row, (name, quiz1) in enumerate([("Dev", 61), ("Eva", 79)], start=2):
        other.cell(row=excel_row, column=1, value=name)
        other.cell(row=excel_row, column=2, value=quiz1)
        other.cell(row=excel_row, column=3, value=f"=AVERAGE(B{excel_row}:B{excel_row})")
    wb.save(book)
    wb.close()
    original = book.read_bytes()
    marks = _marks(
        write_csv,
        tmp_path / "exam3.csv",
        [["Student", "Exam 3"], ["Dev", "70"], ["Eva", "81"]],
    )

    with pytest.raises(SheetwrightError) as excinfo:
        stage_exam(book, "Exam 3", marks)
    assert "several sheets" in str(excinfo.value)
    assert "Class A" in str(excinfo.value) and "Class B" in str(excinfo.value)
    assert book.read_bytes() == original

    code = main(
        [
            "add",
            "--workbook",
            str(book),
            "--exam",
            "Exam 3",
            "--marks",
            str(marks),
            "--sheet",
            "Class B",
        ]
    )
    assert code == 0
    output = capsys.readouterr().out
    match = re.search(r"--staging (\S+)", output)
    assert match is not None
    staging_id = match.group(1)
    changeset_folder = storage.staging_dir(book, staging_id)
    staged = changeset_folder / "workbook.xlsx"
    assert book.read_bytes() == original
    wb = load_workbook(staged)
    try:
        ws = wb["Class B"]
        assert [ws.cell(row=1, column=c).value for c in range(1, 6)] == [
            "Student",
            "Quiz 1",
            "Average",
            "Student ID",
            "Exam 3",
        ]
        assert [ws.cell(row=r, column=5).value for r in (2, 3)] == [70, 81]
        class_a = wb["Class A"]
        assert [class_a.cell(row=1, column=c).value for c in range(1, 5)] == [
            "Student",
            "Quiz 1",
            "Quiz 2",
            "Average",
        ]
    finally:
        wb.close()

    assert main(["approve", "--workbook", str(book), "--staging", staging_id]) == 0
    capsys.readouterr()


def test_existing_workbook_without_ids_requires_names_in_marks_file(write_csv, tmp_path):
    book = _make_existing_gradebook(tmp_path / "Class.xlsx")
    original = book.read_bytes()
    marks = _marks(
        write_csv,
        tmp_path / "by_id_only.csv",
        [["Student ID", "Exam 3"], ["S001", "88"], ["S002", "79"]],
    )

    with pytest.raises(SheetwrightError) as excinfo:
        stage_exam(book, "Exam 3", marks)

    assert "no Student ID column yet" in str(excinfo.value)
    assert "Student/Name" in str(excinfo.value)
    assert book.read_bytes() == original
    assert not storage.staging_root(book).exists()


def test_formula_like_exam_title_on_existing_workbook_stays_text(write_csv, tmp_path):
    book = _make_existing_gradebook(tmp_path / "Class.xlsx")
    marks = _marks(
        write_csv,
        tmp_path / "marks.csv",
        [["Student", "Marks"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )
    changeset = stage_exam(book, "=1+1", marks)
    approve_staging(book, changeset["staging_id"])

    wb = load_workbook(book)
    try:
        ws = wb["Grades"]
        assert ws["F1"].value == "=1+1"
        assert ws["F1"].data_type == "s"
        assert ws["F2"].value == 88
    finally:
        wb.close()
