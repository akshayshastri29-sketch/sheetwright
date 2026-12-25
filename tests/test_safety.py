import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from sheetwright import (
    ConflictError,
    SheetwrightError,
    approve_staging,
    init_gradebook,
    list_history,
    stage_exam,
    storage,
    undo_last,
)


def _make_gradebook(write_csv, tmp_path, roster_rows=None):
    roster = tmp_path / "class.csv"
    write_csv(
        roster,
        roster_rows
        or [
            ["Student ID", "Name"],
            ["S001", "Alice"],
            ["S002", "Ben"],
            ["S003", "Chloe"],
        ],
    )
    out = tmp_path / "Gradebook.xlsx"
    init_gradebook(roster, out)
    return out


def _marks(write_csv, tmp_path, rows, name="marks.csv"):
    return write_csv(tmp_path / name, rows)


def _staging_items(out):
    root = storage.staging_root(out)
    return list(root.glob("*")) if root.exists() else []


def test_add_reports_unknown_student_and_creates_no_staging(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)
    original = out.read_bytes()
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student ID", "Marks"], ["S001", "82"], ["S999", "77"]],
    )

    with pytest.raises(ConflictError) as excinfo:
        stage_exam(out, "Exam 2", marks)

    assert "S999" in str(excinfo.value)
    assert "not in the roster" in str(excinfo.value)
    assert out.read_bytes() == original
    assert _staging_items(out) == []


def test_add_reports_conflicting_duplicate_marks(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student ID", "Marks"], ["S001", "78"], ["S001", "87"]],
    )

    with pytest.raises(ConflictError) as excinfo:
        stage_exam(out, "Exam 2", marks)

    message = str(excinfo.value)
    assert "two different marks" in message
    assert "78" in message and "87" in message
    assert _staging_items(out) == []


def test_add_ignores_identical_duplicate_marks(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student ID", "Marks"], ["S001", "78"], ["S001", "78"], ["S002", "87"]],
    )

    changeset = stage_exam(out, "Exam 2", marks)

    assert changeset["summary"]["marks_added"] == 2
    assert any("duplicate mark 78 ignored" in warning for warning in changeset["warnings"])


def test_add_reports_ambiguous_name(write_csv, tmp_path):
    out = _make_gradebook(
        write_csv,
        tmp_path,
        [
            ["Student ID", "Name"],
            ["S001", "Chen"],
            ["S002", "Chen"],
            ["S003", "Dev"],
        ],
    )
    marks = _marks(write_csv, tmp_path, [["Student", "Marks"], ["Chen", "80"]])

    with pytest.raises(ConflictError) as excinfo:
        stage_exam(out, "Exam 2", marks)

    assert "matches more than one student" in str(excinfo.value)
    assert _staging_items(out) == []


def test_add_reports_non_numeric_and_negative_marks(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student ID", "Marks"], ["S001", "abc"], ["S002", "-5"], ["S003", "70"]],
    )

    with pytest.raises(ConflictError) as excinfo:
        stage_exam(out, "Exam 2", marks)

    message = str(excinfo.value)
    assert "'abc' is not a valid mark" in message
    assert "'-5' is not a valid mark" in message
    assert _staging_items(out) == []


def test_repeating_existing_exam_with_same_marks_reports_no_changes(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student ID", "Marks"], ["S001", "82"], ["S002", "35"], ["S003", "91"]],
    )
    first = stage_exam(out, "Exam 1", marks)
    approve_staging(out, first["staging_id"])
    original = out.read_bytes()

    with pytest.raises(ConflictError) as excinfo:
        stage_exam(out, "exam 1", marks)

    assert "No changes needed for 'Exam 1'" in str(excinfo.value)
    assert out.read_bytes() == original
    assert _staging_items(out) == []


def test_add_multi_column_marks_requires_matching_exam_column(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)
    marks = _marks(
        write_csv,
        tmp_path,
        [
            ["Student ID", "Marks", "Quiz 9"],
            ["S001", "1", "60"],
            ["S002", "2", "70"],
            ["S003", "3", "80"],
        ],
    )

    with pytest.raises(ConflictError) as excinfo:
        stage_exam(out, "Exam 2", marks)

    assert "several value columns" in str(excinfo.value)


def test_add_reports_student_id_name_mismatch(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student ID", "Name", "Marks"], ["S001", "Zoe", "82"]],
    )

    with pytest.raises(ConflictError) as excinfo:
        stage_exam(out, "Exam 2", marks)

    assert "in the workbook but 'Zoe' in the file" in str(excinfo.value)


def test_approve_refuses_if_original_changed_by_hand(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student ID", "Marks"], ["S001", "82"], ["S002", "35"], ["S003", "91"]],
    )
    changeset = stage_exam(out, "Exam 2", marks)

    wb = load_workbook(out)
    wb["Gradebook"]["F1"] = "Edited by hand"
    wb.save(out)
    wb.close()
    hand_edited = out.read_bytes()

    with pytest.raises(SheetwrightError) as excinfo:
        approve_staging(out, changeset["staging_id"])

    assert "changed since this preview" in str(excinfo.value)
    assert out.read_bytes() == hand_edited
    assert _staging_items(out) != []
    assert not (out.parent / "Versions").exists()


def test_approve_refuses_when_workbook_looks_open_in_excel(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)
    original = out.read_bytes()
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student ID", "Marks"], ["S001", "82"], ["S002", "35"], ["S003", "91"]],
    )
    changeset = stage_exam(out, "Exam 2", marks)
    lock_file = out.with_name("~$" + out.name)
    lock_file.write_text("lock", encoding="utf-8")

    with pytest.raises(SheetwrightError) as excinfo:
        approve_staging(out, changeset["staging_id"])

    assert "open in Excel" in str(excinfo.value)
    assert out.read_bytes() == original
    assert _staging_items(out) != []

    lock_file.unlink()
    result = approve_staging(out, changeset["staging_id"])
    assert result["staging_id"] == changeset["staging_id"]
    assert out.read_bytes() != original


def test_approve_refuses_tampered_staging_workbook(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)
    original = out.read_bytes()
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student ID", "Marks"], ["S001", "82"], ["S002", "35"], ["S003", "91"]],
    )
    changeset = stage_exam(out, "Exam 2", marks)
    staged = Path(changeset["staging_workbook"])
    staged.write_bytes(staged.read_bytes() + b"tampered")

    with pytest.raises(SheetwrightError) as excinfo:
        approve_staging(out, changeset["staging_id"])

    assert "modified after the preview" in str(excinfo.value)
    assert out.read_bytes() == original
    assert list_history(out) == []


def test_approve_unknown_staging_id_errors(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)

    with pytest.raises(SheetwrightError) as excinfo:
        approve_staging(out, "does-not-exist")

    assert "No staged change" in str(excinfo.value)


def test_approve_rejects_path_traversal_staging_id(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)

    with pytest.raises(SheetwrightError) as excinfo:
        approve_staging(out, "../elsewhere")

    assert "Invalid staging id" in str(excinfo.value)


def test_undo_without_history_fails(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)

    with pytest.raises(SheetwrightError) as excinfo:
        undo_last(out)

    assert "Nothing to undo" in str(excinfo.value)


def test_trim_history_keeps_last_ten_checkpoints(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)
    versions = out.parent / "Versions"
    versions.mkdir()
    entries = []
    for index in range(12):
        name = f"checkpoint-{index}.xlsx"
        (versions / name).write_bytes(b"x")
        entries.append({"checkpoint": name, "label": f"save {index}"})

    history = {"entries": entries}
    removed = storage.trim_history(out, history)
    storage.delete_checkpoints(out, removed)

    assert len(history["entries"]) == 10
    assert history["entries"][0]["label"] == "save 2"
    assert history["entries"][-1]["label"] == "save 11"
    assert removed == ["checkpoint-0.xlsx", "checkpoint-1.xlsx"]
    assert not (versions / "checkpoint-0.xlsx").exists()
    assert not (versions / "checkpoint-1.xlsx").exists()
    assert (versions / "checkpoint-2.xlsx").exists()


def test_two_workbooks_in_same_folder_keep_separate_history_and_undo(write_csv, tmp_path):
    roster = tmp_path / "class.csv"
    write_csv(
        roster,
        [["Student ID", "Name"], ["S001", "Alice"], ["S002", "Ben"]],
    )
    out_a = tmp_path / "Class A.xlsx"
    out_b = tmp_path / "Class B.xlsx"
    init_gradebook(roster, out_a)
    init_gradebook(roster, out_b)
    original_a = out_a.read_bytes()
    original_b = out_b.read_bytes()
    marks_a = _marks(
        write_csv, tmp_path, [["Student ID", "Marks"], ["S001", "82"], ["S002", "35"]], "a.csv"
    )
    marks_b = _marks(
        write_csv, tmp_path, [["Student ID", "Marks"], ["S001", "70"], ["S002", "60"]], "b.csv"
    )

    first = stage_exam(out_a, "Exam 2", marks_a)
    second = stage_exam(out_b, "Exam 2", marks_b)
    approve_staging(out_a, first["staging_id"])
    approve_staging(out_b, second["staging_id"])
    saved_a = out_a.read_bytes()
    saved_b = out_b.read_bytes()

    assert saved_a != original_a
    assert saved_b != original_b
    assert len(list_history(out_a)) == 1
    assert len(list_history(out_b)) == 1

    undo_last(out_b)

    assert out_b.read_bytes() == original_b
    assert out_a.read_bytes() == saved_a
    assert len(list_history(out_a)) == 1
    assert list_history(out_b)[0]["label"] == "Before undo"


def test_formula_like_names_and_exam_titles_are_stored_as_text(write_csv, tmp_path):
    roster = write_csv(
        tmp_path / "class.csv",
        [["Student ID", "Name"], ["001", "=2+2"], ["002", "Ben"]],
    )
    out = tmp_path / "Gradebook.xlsx"
    init_gradebook(roster, out)

    wb = load_workbook(out)
    try:
        ws = wb["Gradebook"]
        assert ws["A2"].value == "001"
        assert ws["A2"].data_type == "s"
        assert ws["B2"].value == "=2+2"
        assert ws["B2"].data_type == "s"
    finally:
        wb.close()

    marks = _marks(write_csv, tmp_path, [["Student ID", "Marks"], ["001", "82"], ["002", "35"]])
    changeset = stage_exam(out, "=1+1", marks)
    approve_staging(out, changeset["staging_id"])

    wb = load_workbook(out)
    try:
        ws = wb["Gradebook"]
        assert ws["C1"].value == "=1+1"
        assert ws["C1"].data_type == "s"
        assert ws["B2"].value == "=2+2"
        assert ws["B2"].data_type == "s"
        assert ws["C2"].value == 82
    finally:
        wb.close()


def test_blank_marks_are_left_blank_and_duplicates_are_reported(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)
    marks = _marks(
        write_csv,
        tmp_path,
        [
            ["Student ID", "Marks"],
            ["S001", ""],
            ["S001", "82"],
            ["S002", ""],
            ["S002", ""],
            ["S003", "91"],
        ],
    )

    changeset = stage_exam(out, "Exam 2", marks)

    assert changeset["summary"]["marks_added"] == 2
    assert changeset["summary"]["blanks"] == 1
    assert "1 blank mark(s) left empty" in changeset["summary_text"]
    warnings = "\n".join(changeset["warnings"])
    assert "earlier blank entry ignored — mark 82 used" in warnings
    assert "duplicate blank entry ignored" in warnings
    assert "no mark — left blank" in warnings

    approve_staging(out, changeset["staging_id"])
    wb = load_workbook(out)
    try:
        ws = wb["Gradebook"]
        assert ws["C2"].value == 82
        assert ws["C3"].value is None
        assert ws["C4"].value == 91
    finally:
        wb.close()


def test_corrupt_history_is_refused_before_any_change(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)
    original = out.read_bytes()
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student ID", "Marks"], ["S001", "82"], ["S002", "35"], ["S003", "91"]],
    )
    changeset = stage_exam(out, "Exam 2", marks)
    history_file = storage.history_path(out)
    history_file.parent.mkdir(parents=True, exist_ok=True)
    history_file.write_text("{not valid json", encoding="utf-8")

    with pytest.raises(SheetwrightError) as excinfo:
        approve_staging(out, changeset["staging_id"])

    assert "Could not read history file" in str(excinfo.value)
    assert out.read_bytes() == original
    assert not (out.parent / "Versions").exists()
    assert _staging_items(out) != []


def test_approve_refuses_changeset_from_another_workbook(write_csv, tmp_path):
    out_a = _make_gradebook(write_csv, tmp_path)
    out_b = tmp_path / "Other.xlsx"
    init_gradebook(tmp_path / "class.csv", out_b)
    original = out_a.read_bytes()
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student ID", "Marks"], ["S001", "82"], ["S002", "35"], ["S003", "91"]],
    )
    changeset = stage_exam(out_a, "Exam 2", marks)
    changeset_path = storage.staging_dir(out_a, changeset["staging_id"]) / "changeset.json"
    data = json.loads(changeset_path.read_text(encoding="utf-8"))
    data["workbook"] = str(out_b.resolve())
    changeset_path.write_text(json.dumps(data), encoding="utf-8")

    with pytest.raises(SheetwrightError) as excinfo:
        approve_staging(out_a, changeset["staging_id"])

    assert "belongs to a different workbook" in str(excinfo.value)
    assert out_a.read_bytes() == original
    assert list_history(out_a) == []
    assert not (out_a.parent / "Versions").exists()


def test_approve_refuses_staged_workbook_that_does_not_match_preview(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)
    original = out.read_bytes()
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student ID", "Marks"], ["S001", "82"], ["S002", "35"], ["S003", "91"]],
    )
    changeset = stage_exam(out, "Exam 2", marks)
    staged = Path(changeset["staging_workbook"])
    wb = load_workbook(staged)
    wb["Gradebook"]["C2"] = 99
    wb.save(staged)
    wb.close()
    changeset_path = storage.staging_dir(out, changeset["staging_id"]) / "changeset.json"
    data = json.loads(changeset_path.read_text(encoding="utf-8"))
    data["staged_sha256"] = storage.sha256_file(staged)
    changeset_path.write_text(json.dumps(data), encoding="utf-8")

    with pytest.raises(SheetwrightError) as excinfo:
        approve_staging(out, changeset["staging_id"])

    assert "does not match the preview at cell C2" in str(excinfo.value)
    assert out.read_bytes() == original
    assert list_history(out) == []
    assert not (out.parent / "Versions").exists()


def test_non_xlsx_workbooks_are_refused(write_csv, tmp_path):
    roster = write_csv(
        tmp_path / "class.csv",
        [["Student ID", "Name"], ["S001", "Alice"], ["S002", "Ben"]],
    )
    bad_out = tmp_path / "Gradebook.csv"
    with pytest.raises(SheetwrightError) as excinfo:
        init_gradebook(roster, bad_out)
    assert "must be saved as an .xlsx file" in str(excinfo.value)
    assert not bad_out.exists()

    out = _make_gradebook(write_csv, tmp_path)
    xlsm = tmp_path / "Gradebook.xlsm"
    xlsm.write_bytes(out.read_bytes())
    marks = _marks(
        write_csv,
        tmp_path,
        [["Student ID", "Marks"], ["S001", "82"], ["S002", "35"], ["S003", "91"]],
    )
    with pytest.raises(SheetwrightError) as excinfo:
        stage_exam(xlsm, "Exam 2", marks)
    assert "must be an .xlsx file" in str(excinfo.value)


def test_history_with_unsafe_checkpoint_name_is_rejected(write_csv, tmp_path):
    out = _make_gradebook(write_csv, tmp_path)
    history_file = storage.history_path(out)
    history_file.parent.mkdir(parents=True, exist_ok=True)
    history_file.write_text(
        json.dumps({"entries": [{"checkpoint": "../outside.xlsx", "label": "Bad"}]}),
        encoding="utf-8",
    )

    with pytest.raises(SheetwrightError) as excinfo:
        list_history(out)

    assert "invalid checkpoint entry" in str(excinfo.value)
