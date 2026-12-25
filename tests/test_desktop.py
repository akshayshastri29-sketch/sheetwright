import pytest
from openpyxl import Workbook, load_workbook

from sheetwright import (
    SheetwrightError,
    approve_staging,
    discard_staging,
    init_gradebook,
    list_history,
    list_visible_sheets,
    restore_checkpoint,
    stage_exam,
    storage,
    undo_last,
)
from sheetwright.cli import main
from sheetwright.desktop import DesktopState, suggested_exam_name


def _existing_book(tmp_path, name="Class.xlsx", sheet_title="Grades"):
    path = tmp_path / name
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title
    for col, header in enumerate(["Student", "Quiz 1", "Quiz 2", "Average"], start=1):
        ws.cell(row=1, column=col, value=header)
    rows = [("Alice", 85, 90), ("Ben", 72, 68), ("Chloe", 94, 88)]
    for excel_row, (student_name, quiz1, quiz2) in enumerate(rows, start=2):
        ws.cell(row=excel_row, column=1, value=student_name)
        ws.cell(row=excel_row, column=2, value=quiz1)
        ws.cell(row=excel_row, column=3, value=quiz2)
        ws.cell(
            row=excel_row,
            column=4,
            value=f"=AVERAGE(B{excel_row}:C{excel_row})",
        )
    wb.save(path)
    wb.close()
    return path


def _marks(write_csv, tmp_path, name="exam3.csv"):
    return write_csv(
        tmp_path / name,
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )


def test_suggested_exam_name_from_file_name():
    assert suggested_exam_name("exam_3-final.csv") == "exam 3 final"
    assert suggested_exam_name("Midterm.xlsx") == "Midterm"
    assert suggested_exam_name("exam_3-final.docx") == "exam 3 final"
    assert suggested_exam_name("Exam 3.pdf") == "Exam 3"


def test_desktop_state_preview_discard_leaves_workbook_untouched(write_csv, tmp_path):
    book = _existing_book(tmp_path)
    marks = _marks(write_csv, tmp_path)
    original = book.read_bytes()
    state = DesktopState()

    inspection = state.choose_workbook(book)
    assert inspection["sheet"] == "Grades"
    assert state.visible_sheets == ["Grades"]
    assert state.history == []
    assert not state.can_undo

    assert state.choose_marks(marks) == "exam3"
    state.exam_name = "Exam 3"
    changeset = state.prepare_preview()
    assert changeset["exam"] == "Exam 3"
    assert state.has_open_preview
    assert not state.can_undo
    assert book.read_bytes() == original
    staging_folder = storage.staging_dir(book, changeset["staging_id"])
    assert staging_folder.exists()

    result = state.discard()
    assert "Preview discarded" in result["summary_text"]
    assert state.changeset is None
    assert state.last_result["kind"] == "discarded"
    assert not staging_folder.exists()
    assert not storage.staging_root(book).exists()
    assert book.read_bytes() == original


def test_desktop_state_preview_approve_undo_refreshes_inspection_and_history(write_csv, tmp_path):
    book = _existing_book(tmp_path)
    marks = _marks(write_csv, tmp_path)
    original = book.read_bytes()
    state = DesktopState()
    state.choose_workbook(book)
    state.choose_marks(marks)
    state.prepare_preview("Exam 3")

    saved = state.approve()

    assert "Adds 1 exam (Exam 3)" in saved["summary_text"]
    assert state.changeset is None
    assert state.last_result["kind"] == "saved"
    assert state.last_result["checkpoint"] == saved["checkpoint"]
    assert book.read_bytes() != original
    assert len(state.history) == 1
    assert state.can_undo
    assert [exam["name"] for exam in state.inspection["exam_columns"]] == [
        "Quiz 1",
        "Quiz 2",
        "Exam 3",
    ]
    assert state.inspection["id_column"] == "E"
    assert state.inspection["id_hidden"] is True
    assert not storage.staging_root(book).exists()

    undone = state.undo()

    assert "Restored previous version" in undone["summary_text"]
    assert state.last_result["kind"] == "undone"
    assert book.read_bytes() == original
    assert [exam["name"] for exam in state.inspection["exam_columns"]] == [
        "Quiz 1",
        "Quiz 2",
    ]
    assert state.inspection["id_column"] is None
    assert state.history  # the undo keeps the current version as a checkpoint


def test_desktop_state_requires_inputs_and_refuses_actions_with_open_preview(write_csv, tmp_path):
    book = _existing_book(tmp_path)
    marks = _marks(write_csv, tmp_path)
    state = DesktopState()

    with pytest.raises(SheetwrightError) as excinfo:
        state.prepare_preview("Exam 3")
    assert "Choose a gradebook first" in str(excinfo.value)

    state.choose_workbook(book)
    with pytest.raises(SheetwrightError) as excinfo:
        state.prepare_preview("Exam 3")
    assert "Choose a marks file first" in str(excinfo.value)

    state.choose_marks(marks)
    with pytest.raises(SheetwrightError) as excinfo:
        state.prepare_preview("   ")
    assert "Enter an exam name" in str(excinfo.value)
    assert state.changeset is None

    with pytest.raises(SheetwrightError) as excinfo:
        state.approve()
    assert "no preview to save" in str(excinfo.value)

    state.prepare_preview("Exam 3")
    with pytest.raises(SheetwrightError) as excinfo:
        state.prepare_preview("Exam 4")
    assert "already open" in str(excinfo.value)
    with pytest.raises(SheetwrightError) as excinfo:
        state.choose_workbook(book)
    assert "already open" in str(excinfo.value)
    with pytest.raises(SheetwrightError) as excinfo:
        state.choose_marks(marks)
    assert "already open" in str(excinfo.value)
    with pytest.raises(SheetwrightError) as excinfo:
        state.undo()
    assert "already open" in str(excinfo.value)
    state.discard()
    with pytest.raises(SheetwrightError) as excinfo:
        state.discard()
    assert "no preview to discard" in str(excinfo.value)


def test_desktop_state_sheet_choice_for_multiple_candidate_sheets(tmp_path):
    book = _existing_book(tmp_path, sheet_title="Class A")
    wb = load_workbook(book)
    other = wb.create_sheet("Class B")
    for col, header in enumerate(["Student", "Quiz 1", "Average"], start=1):
        other.cell(row=1, column=col, value=header)
    for excel_row, (name, quiz1) in enumerate([("Dev", 61), ("Eva", 79)], start=2):
        other.cell(row=excel_row, column=1, value=name)
        other.cell(row=excel_row, column=2, value=quiz1)
        other.cell(row=excel_row, column=3, value=f"=AVERAGE(B{excel_row}:B{excel_row})")
    hidden = wb.create_sheet("Hidden")
    hidden.sheet_state = "hidden"
    wb.save(book)
    wb.close()
    state = DesktopState()

    with pytest.raises(SheetwrightError) as excinfo:
        state.choose_workbook(book)
    assert "several sheets" in str(excinfo.value)
    assert state.inspection is None
    assert state.visible_sheets == ["Class A", "Class B"]

    inspection = state.choose_workbook(book, "Class B")
    assert inspection["sheet"] == "Class B"
    assert inspection["student_count"] == 2
    assert state.sheet_name == "Class B"


def test_restore_checkpoint_older_version_keeps_current_and_undoes(write_csv, tmp_path):
    book = _existing_book(tmp_path)
    marks = _marks(write_csv, tmp_path)
    original = book.read_bytes()
    first = stage_exam(book, "Exam 3", marks)
    approve_staging(book, first["staging_id"])
    second = stage_exam(book, "Exam 4", marks)
    approve_staging(book, second["staging_id"])
    after_second = book.read_bytes()
    entries = list_history(book)
    assert [entry["label"] for entry in entries] == [
        "Before Exam 3 marks were added",
        "Before Exam 4 marks were added",
    ]
    older_checkpoint = entries[0]["checkpoint"]
    older_file = storage.versions_dir(book) / older_checkpoint

    result = restore_checkpoint(book, older_checkpoint)

    assert book.read_bytes() == original
    assert result["restored_checkpoint"] == older_checkpoint
    assert "Restored saved version (Before Exam 3 marks were added)" in result["summary_text"]
    assert not older_file.exists()
    new_entries = list_history(book)
    assert [entry["label"] for entry in new_entries] == [
        "Before Exam 4 marks were added",
        "Before restore",
    ]
    kept_file = storage.versions_dir(book) / new_entries[-1]["checkpoint"]
    assert new_entries[-1]["checkpoint"] == result["kept_checkpoint"]
    assert kept_file.read_bytes() == after_second

    undo_last(book)
    assert book.read_bytes() == after_second


def test_restore_checkpoint_latest_version_acts_like_undo(write_csv, tmp_path):
    book = _existing_book(tmp_path)
    marks = _marks(write_csv, tmp_path)
    original = book.read_bytes()
    changeset = stage_exam(book, "Exam 3", marks)
    approve_staging(book, changeset["staging_id"])
    saved = book.read_bytes()
    [entry] = list_history(book)

    restore_checkpoint(book, entry["checkpoint"])

    assert book.read_bytes() == original
    entries = list_history(book)
    assert len(entries) == 1
    assert entries[0]["label"] == "Before restore"
    kept = storage.versions_dir(book) / entries[0]["checkpoint"]
    assert kept.read_bytes() == saved


def test_restore_checkpoint_refuses_missing_tampered_and_unknown(write_csv, tmp_path):
    book = _existing_book(tmp_path)
    marks = _marks(write_csv, tmp_path)
    changeset = stage_exam(book, "Exam 3", marks)
    approve_staging(book, changeset["staging_id"])
    saved = book.read_bytes()
    [entry] = list_history(book)
    checkpoint_name = entry["checkpoint"]
    checkpoint_file = storage.versions_dir(book) / checkpoint_name

    with pytest.raises(SheetwrightError) as excinfo:
        restore_checkpoint(book, "missing.xlsx")
    assert "No saved version" in str(excinfo.value)

    checkpoint_file.write_bytes(checkpoint_file.read_bytes() + b"tampered")
    with pytest.raises(SheetwrightError) as excinfo:
        restore_checkpoint(book, checkpoint_name)
    assert "has changed; refusing to restore it" in str(excinfo.value)
    assert book.read_bytes() == saved

    checkpoint_file.unlink()
    with pytest.raises(SheetwrightError) as excinfo:
        restore_checkpoint(book, checkpoint_name)
    assert "Checkpoint file is missing" in str(excinfo.value)
    assert book.read_bytes() == saved


def test_desktop_state_restores_older_history_version(write_csv, tmp_path):
    book = _existing_book(tmp_path)
    marks = _marks(write_csv, tmp_path)
    original = book.read_bytes()
    state = DesktopState()
    state.choose_workbook(book)
    state.choose_marks(marks)
    state.prepare_preview("Exam 3")
    state.approve()
    state.prepare_preview("Exam 4")
    state.approve()
    assert len(state.history) == 2
    older_checkpoint = state.history[0]["checkpoint"]

    state.restore(older_checkpoint)

    assert book.read_bytes() == original
    assert state.last_result["kind"] == "restored"
    assert state.changeset is None
    assert [exam["name"] for exam in state.inspection["exam_columns"]] == ["Quiz 1", "Quiz 2"]
    assert state.inspection["id_column"] is None
    assert [entry["label"] for entry in state.history] == [
        "Before Exam 4 marks were added",
        "Before restore",
    ]
    assert state.can_undo


def test_desktop_state_refuses_restore_with_open_preview_and_missing_name(write_csv, tmp_path):
    book = _existing_book(tmp_path)
    marks = _marks(write_csv, tmp_path)
    state = DesktopState()
    state.choose_workbook(book)
    state.choose_marks(marks)
    with pytest.raises(SheetwrightError) as excinfo:
        state.restore("anything.xlsx")
    assert "No saved version" in str(excinfo.value)
    state.prepare_preview("Exam 3")
    with pytest.raises(SheetwrightError) as excinfo:
        state.restore("anything.xlsx")
    assert "already open" in str(excinfo.value)


def test_list_visible_sheets_hides_private_sheets(roster, tmp_path):
    book = tmp_path / "Gradebook.xlsx"
    init_gradebook(roster, book)

    assert list_visible_sheets(book) == ["Gradebook"]


def test_discard_staging_unknown_id_and_original_untouched(write_csv, tmp_path):
    book = _existing_book(tmp_path)
    marks = _marks(write_csv, tmp_path)
    changeset = stage_exam(book, "Exam 3", marks)
    original = book.read_bytes()

    with pytest.raises(SheetwrightError) as excinfo:
        discard_staging(book, "missing-id")
    assert "No staged change" in str(excinfo.value)

    result = discard_staging(book, changeset["staging_id"])
    assert result["summary_text"] == "Preview discarded. Original workbook unchanged."
    assert book.read_bytes() == original
    assert not storage.staging_dir(book, changeset["staging_id"]).exists()
    assert not storage.staging_root(book).exists()


def test_cli_app_command_calls_desktop_runner(monkeypatch, capsys):
    called = []
    monkeypatch.setattr("sheetwright.app.run_app", lambda: called.append(True))

    assert main(["app"]) == 0
    assert called == [True]
    assert capsys.readouterr().out == ""


def test_cli_help_lists_app_command(capsys):
    with pytest.raises(SystemExit) as excinfo:
        main(["--help"])
    assert excinfo.value.code == 0
    assert "app" in capsys.readouterr().out
