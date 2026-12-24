import re
from pathlib import Path

from openpyxl import load_workbook

from sheetwright import (
    approve_staging,
    init_gradebook,
    list_history,
    stage_exam,
    storage,
    undo_last,
)
from sheetwright.cli import main


def test_init_creates_gradebook_with_hidden_student_ids(roster, tmp_path):
    out = tmp_path / "Gradebook.xlsx"
    result = init_gradebook(roster, out)

    assert result["students"] == 3
    assert out.exists()

    wb = load_workbook(out)
    try:
        assert wb.sheetnames[0] == "Gradebook"
        ws = wb["Gradebook"]
        assert [ws.cell(row=1, column=c).value for c in (1, 2, 3)] == [
            "Student ID",
            "Student Name",
            "Average",
        ]
        assert ws.column_dimensions["A"].hidden is True
        assert [ws.cell(row=r, column=1).value for r in (2, 3, 4)] == [
            "S001",
            "S002",
            "S003",
        ]
        assert [ws.cell(row=r, column=2).value for r in (2, 3, 4)] == [
            "Alice",
            "Ben",
            "Chloe",
        ]
        assert ws.freeze_panes == "C2"
        assert wb["_meta"].sheet_state == "hidden"
    finally:
        wb.close()


def test_init_auto_generates_ids_when_roster_has_only_names(write_csv, tmp_path):
    roster = write_csv(tmp_path / "names.csv", [["Name"], ["Alice"], ["Ben"]])
    out = tmp_path / "Gradebook.xlsx"
    init_gradebook(roster, out)

    wb = load_workbook(out)
    try:
        ws = wb["Gradebook"]
        assert [ws.cell(row=r, column=1).value for r in (2, 3)] == ["S001", "S002"]
        assert [ws.cell(row=r, column=2).value for r in (2, 3)] == ["Alice", "Ben"]
    finally:
        wb.close()


def test_init_refuses_to_overwrite_an_existing_file(roster, tmp_path):
    out = tmp_path / "Gradebook.xlsx"
    init_gradebook(roster, out)
    original = out.read_bytes()

    try:
        init_gradebook(roster, out)
    except Exception as exc:  # noqa: BLE001
        assert "already exists" in str(exc)
    else:
        raise AssertionError("expected init to refuse overwriting an existing workbook")

    assert out.read_bytes() == original


def test_add_exam_stages_working_copy_and_leaves_original_untouched(roster, write_csv, tmp_path):
    out = tmp_path / "Gradebook.xlsx"
    init_gradebook(roster, out)
    original = out.read_bytes()

    marks = write_csv(
        tmp_path / "exam2.csv",
        [["Student ID", "Marks"], ["S001", "82"], ["S002", "35"], ["S003", "91"]],
    )
    changeset = stage_exam(out, "Exam 2", marks)

    assert out.read_bytes() == original
    assert changeset["summary"]["exams_added"] == 1
    assert changeset["summary"]["marks_added"] == 3
    assert changeset["summary"]["marks_changed"] == 0
    assert "Adds 1 exam (Exam 2) and 3 marks" in changeset["summary_text"]
    assert changeset["base_sha256"] == storage.sha256_file(out)

    staged = Path(changeset["staging_workbook"])
    assert staged.exists()
    wb = load_workbook(staged)
    try:
        ws = wb["Gradebook"]
        assert [ws.cell(row=1, column=c).value for c in (1, 2, 3, 4)] == [
            "Student ID",
            "Student Name",
            "Exam 2",
            "Average",
        ]
        assert [ws.cell(row=r, column=3).value for r in (2, 3, 4)] == [82, 35, 91]
        assert ws["D2"].value == '=IFERROR(AVERAGE(C2:C2),"")'
    finally:
        wb.close()


def test_approve_saves_with_checkpoint_and_removes_staging(roster, write_csv, tmp_path):
    out = tmp_path / "Gradebook.xlsx"
    init_gradebook(roster, out)
    original = out.read_bytes()
    marks = write_csv(
        tmp_path / "exam2.csv",
        [["Student ID", "Marks"], ["S001", "82"], ["S002", "35"], ["S003", "91"]],
    )
    changeset = stage_exam(out, "Exam 2", marks)
    staging_folder = storage.staging_dir(out, changeset["staging_id"])
    assert staging_folder.exists()

    result = approve_staging(out, changeset["staging_id"])

    assert out.read_bytes() != original
    assert not staging_folder.exists()
    entries = list_history(out)
    assert len(entries) == 1
    assert entries[0]["label"] == "Before Exam 2 marks were added"
    checkpoint = out.parent / "Versions" / entries[0]["checkpoint"]
    assert checkpoint.read_bytes() == original
    assert result["checkpoint"] == entries[0]["checkpoint"]

    wb = load_workbook(out)
    try:
        ws = wb["Gradebook"]
        assert [ws.cell(row=r, column=3).value for r in (2, 3, 4)] == [82, 35, 91]
        assert ws["D2"].value == '=IFERROR(AVERAGE(C2:C2),"")'
    finally:
        wb.close()


def test_undo_restores_original_and_keeps_new_version_as_checkpoint(roster, write_csv, tmp_path):
    out = tmp_path / "Gradebook.xlsx"
    init_gradebook(roster, out)
    original = out.read_bytes()
    marks = write_csv(
        tmp_path / "exam2.csv",
        [["Student ID", "Marks"], ["S001", "82"], ["S002", "35"], ["S003", "91"]],
    )
    changeset = stage_exam(out, "Exam 2", marks)
    approve_staging(out, changeset["staging_id"])
    saved = out.read_bytes()

    result = undo_last(out)

    assert out.read_bytes() == original
    assert "Restored previous version" in result["summary_text"]
    entries = list_history(out)
    assert len(entries) == 1
    assert entries[0]["label"] == "Before undo"
    kept = out.parent / "Versions" / entries[0]["checkpoint"]
    assert kept.read_bytes() == saved


def test_second_exam_by_name_links_students_and_keeps_first_marks(roster, write_csv, tmp_path):
    out = tmp_path / "Gradebook.xlsx"
    init_gradebook(roster, out)

    exam1 = write_csv(
        tmp_path / "exam1.csv",
        [["Student ID", "Marks"], ["S001", "70"], ["S002", "80"], ["S003", "90"]],
    )
    first = stage_exam(out, "Exam 1", exam1)
    approve_staging(out, first["staging_id"])

    exam2 = write_csv(
        tmp_path / "exam2.csv",
        [["Student", "Marks"], ["  alice ", "82"], ["Ben", "35"], ["CHLOE", "91"]],
    )
    second = stage_exam(out, "Exam 2", exam2)
    approve_staging(out, second["staging_id"])

    wb = load_workbook(out)
    try:
        ws = wb["Gradebook"]
        assert [ws.cell(row=1, column=c).value for c in (1, 2, 3, 4, 5)] == [
            "Student ID",
            "Student Name",
            "Exam 1",
            "Exam 2",
            "Average",
        ]
        assert [ws.cell(row=r, column=3).value for r in (2, 3, 4)] == [70, 80, 90]
        assert [ws.cell(row=r, column=4).value for r in (2, 3, 4)] == [82, 35, 91]
        assert ws["E2"].value == '=IFERROR(AVERAGE(C2:D2),"")'
        assert ws["E4"].value == '=IFERROR(AVERAGE(C4:D4),"")'
    finally:
        wb.close()


def test_marks_file_with_several_columns_uses_column_named_for_exam(roster, write_csv, tmp_path):
    out = tmp_path / "Gradebook.xlsx"
    init_gradebook(roster, out)
    marks = write_csv(
        tmp_path / "marks.csv",
        [
            ["Student ID", "Marks", "Exam 2"],
            ["S001", "1", "82"],
            ["S002", "2", "35"],
            ["S003", "3", "91"],
        ],
    )
    changeset = stage_exam(out, "Exam 2", marks)
    approve_staging(out, changeset["staging_id"])

    wb = load_workbook(out)
    try:
        ws = wb["Gradebook"]
        assert [ws.cell(row=r, column=3).value for r in (2, 3, 4)] == [82, 35, 91]
    finally:
        wb.close()


def test_cli_end_to_end(roster, write_csv, tmp_path, capsys):
    out = tmp_path / "Gradebook.xlsx"
    marks = write_csv(
        tmp_path / "marks.csv",
        [["Student ID", "Marks"], ["S001", "82"], ["S002", "35"], ["S003", "91"]],
    )

    assert main(["init", "--roster", str(roster), "--out", str(out)]) == 0
    assert "Created Gradebook.xlsx with 3 students." in capsys.readouterr().out
    original = out.read_bytes()

    assert main(["add", "--workbook", str(out), "--exam", "Quiz 1", "--marks", str(marks)]) == 0
    add_out = capsys.readouterr().out
    assert "Staged: Adds 1 exam (Quiz 1) and 3 marks." in add_out
    match = re.search(r"--staging (\S+)", add_out)
    assert match is not None
    staging_id = match.group(1)
    assert out.read_bytes() == original

    assert main(["approve", "--workbook", str(out), "--staging", staging_id]) == 0
    assert "Saved: Adds 1 exam (Quiz 1)" in capsys.readouterr().out
    assert out.read_bytes() != original

    assert main(["history", "--workbook", str(out)]) == 0
    history_out = capsys.readouterr().out
    assert "Before Quiz 1 marks were added" in history_out

    assert main(["undo", "--workbook", str(out)]) == 0
    assert "Restored previous version" in capsys.readouterr().out
    assert out.read_bytes() == original


def test_cli_conflict_exits_with_code_two(roster, write_csv, tmp_path, capsys):
    out = tmp_path / "Gradebook.xlsx"
    init_gradebook(roster, out)
    marks = write_csv(
        tmp_path / "marks.csv",
        [["Student ID", "Marks"], ["S001", "82"], ["S999", "70"]],
    )

    code = main(["add", "--workbook", str(out), "--exam", "Exam 2", "--marks", str(marks)])

    captured = capsys.readouterr()
    assert code == 2
    assert "Conflict:" in captured.err
    assert "S999" in captured.err
