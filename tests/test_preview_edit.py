import pytest
from openpyxl import load_workbook

from sheetwright import (
    SheetwrightError,
    approve_staging,
    edit_staged_mark,
    init_gradebook,
    stage_exam,
)
from sheetwright.desktop import DesktopState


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
    out = tmp_path / "Gradebook.xlsx"
    init_gradebook(roster, out)
    return out


def _marks(write_csv, tmp_path, rows, name="exam3.csv"):
    return write_csv(tmp_path / name, rows)


def _cell(book, cell_ref, sheet="Gradebook"):
    wb = load_workbook(book)
    try:
        return wb[sheet][cell_ref].value
    finally:
        wb.close()


def test_edit_imported_mark_updates_staging_summary_and_saves(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )
    original = book.read_bytes()
    changeset = stage_exam(book, "Exam 3", marks)

    updated = edit_staged_mark(book, changeset["staging_id"], "S001", "95")

    assert book.read_bytes() == original
    assert updated["summary"]["marks_added"] == 3
    assert updated["summary"]["marks_changed"] == 1
    assert updated["summary"]["marks_deleted"] == 0
    assert "Adds 1 exam (Exam 3) and 3 marks." in updated["summary_text"]
    assert "Changes 1 mark" in updated["summary_text"]
    assert [(change["student_name"], change["new"]) for change in updated["changes"]] == [
        ("Alice", 95),
        ("Ben", 79),
        ("Chloe", 92),
    ]
    assert updated["preview_marks"] == {"S001": 95, "S002": 79, "S003": 92}
    assert _cell(book, "C2") is None
    assert _cell(updated["staging_workbook"], "C2") == 95

    saved = approve_staging(book, changeset["staging_id"])

    assert "Changes 1 mark" in saved["summary_text"]
    assert _cell(book, "C2") == 95
    assert _cell(book, "C3") == 79
    assert _cell(book, "C4") == 92


def test_edit_adds_mark_for_student_missing_from_marks_file(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"]],
    )
    changeset = stage_exam(book, "Exam 3", marks)
    assert changeset["preview_marks"] == {"S001": 88, "S002": 79, "S003": None}

    updated = edit_staged_mark(book, changeset["staging_id"], "S003", "92")

    assert updated["summary"]["marks_added"] == 3
    assert updated["summary"]["marks_changed"] == 0
    assert updated["preview_marks"] == {"S001": 88, "S002": 79, "S003": 92}
    assert [(change["student_name"], change["new"]) for change in updated["changes"]] == [
        ("Alice", 88),
        ("Ben", 79),
        ("Chloe", 92),
    ]
    assert _cell(updated["staging_workbook"], "C4") == 92

    approve_staging(book, changeset["staging_id"])

    assert _cell(book, "C4") == 92
    assert _cell(book, "D4") == '=IFERROR(AVERAGE(C4:C4),"")'


def test_edit_clears_imported_mark_and_saves_blank_cell(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )
    original = book.read_bytes()
    changeset = stage_exam(book, "Exam 3", marks)

    updated = edit_staged_mark(book, changeset["staging_id"], "S002", "")

    assert book.read_bytes() == original
    assert updated["summary"]["marks_added"] == 2
    assert updated["summary"]["marks_changed"] == 0
    assert updated["summary"]["marks_deleted"] == 1
    assert "Changes 0 marks, deletes 1 mark." in updated["summary_text"]
    assert updated["preview_marks"] == {"S001": 88, "S002": None, "S003": 92}
    assert [change["student_name"] for change in updated["changes"]] == ["Alice", "Chloe"]
    assert _cell(updated["staging_workbook"], "C3") is None

    approve_staging(book, changeset["staging_id"])

    assert _cell(book, "C3") is None
    assert _cell(book, "C2") == 88
    assert _cell(book, "C4") == 92


def test_edit_fills_blank_input_sorting_out_blanks_note(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    marks = _marks(
        write_csv,
        tmp_path,
        [
            ["Student ID", "Marks"],
            ["S001", "82"],
            ["S002", ""],
            ["S003", "91"],
        ],
    )
    changeset = stage_exam(book, "Exam 2", marks)
    assert changeset["summary"]["blanks"] == 1
    assert "1 blank mark(s) left empty" in changeset["summary_text"]

    updated = edit_staged_mark(book, changeset["staging_id"], "S002", "75")

    assert updated["summary"]["blanks"] == 0
    assert updated["summary"]["marks_added"] == 3
    assert updated["summary"]["marks_changed"] == 0
    assert "blank mark(s)" not in updated["summary_text"]
    assert updated["preview_marks"] == {"S001": 82, "S002": 75, "S003": 91}


def test_edit_refuses_bad_values_last_mark_unknown_student_and_tampering(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    marks = _marks(write_csv, tmp_path, [["Student", "Exam 3"], ["Alice", "88"]])
    changeset = stage_exam(book, "Exam 3", marks)
    original = book.read_bytes()
    staged = changeset["staging_workbook"]
    staged_before = open(staged, "rb").read()

    for bad in ("abc", "-4", "4/5?"):
        with pytest.raises(SheetwrightError) as excinfo:
            edit_staged_mark(book, changeset["staging_id"], "S001", bad)
        assert "not a valid mark" in str(excinfo.value)

    with pytest.raises(SheetwrightError) as excinfo:
        edit_staged_mark(book, changeset["staging_id"], "S001", "")
    assert "Keep at least one mark" in str(excinfo.value)

    with pytest.raises(SheetwrightError) as excinfo:
        edit_staged_mark(book, changeset["staging_id"], "S999", "90")
    assert "is not in this preview" in str(excinfo.value)

    assert book.read_bytes() == original
    assert open(staged, "rb").read() == staged_before

    with open(staged, "ab") as handle:
        handle.write(b"tampered")
    with pytest.raises(SheetwrightError) as excinfo:
        edit_staged_mark(book, changeset["staging_id"], "S001", "90")
    assert "modified after the preview" in str(excinfo.value)
    assert book.read_bytes() == original


def test_desktop_state_edit_mark_requires_open_preview(write_csv, tmp_path):
    book = _make_gradebook(write_csv, tmp_path)
    marks = _marks(write_csv, tmp_path, [["Student", "Exam 3"], ["Alice", "88"]])
    state = DesktopState()
    state.choose_workbook(book)
    state.choose_marks(marks)

    with pytest.raises(SheetwrightError) as excinfo:
        state.edit_mark("S001", "95")
    assert "no preview to edit" in str(excinfo.value)

    state.prepare_preview("Exam 3")
    updated = state.edit_mark("S001", "95")
    assert updated["preview_marks"]["S001"] == 95
    assert state.changeset is updated
    state.discard()
    assert _cell(book, "C2") is None
