import pytest
from docx import Document
from openpyxl import Workbook, load_workbook

from sheetwright import SheetwrightError, classify_input, init_gradebook
from sheetwright.desktop import DesktopState


def _existing_book(tmp_path, name="Class.xlsx", sheet_title="Grades"):
    path = tmp_path / name
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title
    for col, header in enumerate(["Student", "Quiz 1", "Quiz 2", "Average"], start=1):
        ws.cell(row=1, column=col, value=header)
    for excel_row, (student, quiz1, quiz2) in enumerate(
        [("Alice", 85, 90), ("Ben", 72, 68), ("Chloe", 94, 88)], start=2
    ):
        ws.cell(row=excel_row, column=1, value=student)
        ws.cell(row=excel_row, column=2, value=quiz1)
        ws.cell(row=excel_row, column=3, value=quiz2)
        ws.cell(row=excel_row, column=4, value=f"=AVERAGE(B{excel_row}:C{excel_row})")
    wb.save(path)
    wb.close()
    return path


def _simple_marks_book(tmp_path, name="exam3.xlsx"):
    path = tmp_path / name
    wb = Workbook()
    ws = wb.active
    ws.title = "Marks"
    ws.append(["Student", "Exam 3"])
    ws.append(["Alice", 88])
    ws.append(["Ben", 79])
    ws.append(["Chloe", 92])
    wb.save(path)
    wb.close()
    return path


def _roster_xlsx(tmp_path, name="roster.xlsx"):
    path = tmp_path / name
    wb = Workbook()
    ws = wb.active
    ws.append(["Student ID", "Name", "Email"])
    ws.append(["S001", "Alice", "alice@example.test"])
    ws.append(["S002", "Ben", "ben@example.test"])
    ws.append(["S003", "Chloe", "chloe@example.test"])
    wb.save(path)
    wb.close()
    return path


def _write_docx_table(path, headers, rows):
    document = Document()
    table = document.add_table(rows=1, cols=len(headers))
    for cell, header in zip(table.rows[0].cells, headers, strict=True):
        cell.text = str(header)
    for row in rows:
        cells = table.add_row().cells
        for cell, value in zip(cells, row, strict=True):
            cell.text = str(value)
    document.save(path)
    return path


def _write_docx_lines(path, lines):
    document = Document()
    for line in lines:
        document.add_paragraph(line)
    document.save(path)
    return path


def _pdf_escape(text: str) -> str:
    return text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")


def _write_pdf(path, lines):
    stream_lines = ["BT", "/F1 12 Tf", "72 720 Td", "16 TL"]
    for line in lines:
        stream_lines.append(f"({_pdf_escape(line)}) Tj")
        stream_lines.append("T*")
    stream_lines.append("ET")
    stream = "\n".join(stream_lines).encode("latin-1")
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        (
            b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
            b"/Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>"
        ),
        (f"<< /Length {len(stream)} >>\nstream\n".encode("ascii") + stream + b"\nendstream"),
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ]
    data = bytearray(b"%PDF-1.4\n")
    offsets = []
    for index, obj in enumerate(objects, start=1):
        offsets.append(len(data))
        data.extend(f"{index} 0 obj\n".encode("ascii"))
        data.extend(obj)
        data.extend(b"\nendobj\n")
    xref_offset = len(data)
    data.extend(f"xref\n0 {len(objects) + 1}\n".encode("ascii"))
    data.extend(b"0000000000 65535 f \n")
    for offset in offsets:
        data.extend(f"{offset:010d} 00000 n \n".encode("ascii"))
    data.extend(
        f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\n"
        f"startxref\n{xref_offset}\n%%EOF\n".encode("ascii")
    )
    path.write_bytes(data)
    return path


def test_classify_input_recognizes_gradebooks(tmp_path, roster):
    book = _existing_book(tmp_path)
    info = classify_input(book)
    assert info["kind"] == "gradebook"
    assert info["sheet"] == "Grades"
    assert info["student_count"] == 3
    assert info["single_exam_sheet"] is False
    assert info["needs_sheet_choice"] is False

    generated = tmp_path / "Generated.xlsx"
    init_gradebook(roster, generated)
    generated_info = classify_input(generated)
    assert generated_info["kind"] == "gradebook"
    assert generated_info["sheet"] == "Gradebook"
    assert generated_info["single_exam_sheet"] is False

    multi = _existing_book(tmp_path, name="Multi.xlsx", sheet_title="Class A")
    wb = load_workbook(multi)
    other = wb.create_sheet("Class B")
    other.append(["Student", "Quiz 1"])
    other.append(["Dev", 61])
    wb.save(multi)
    wb.close()
    multi_info = classify_input(multi)
    assert multi_info["kind"] == "gradebook"
    assert multi_info["needs_sheet_choice"] is True
    assert multi_info["visible_sheets"] == ["Class A", "Class B"]

    simple = _simple_marks_book(tmp_path)
    simple_info = classify_input(simple)
    assert simple_info["kind"] == "gradebook"
    assert simple_info["single_exam_sheet"] is True


def test_classify_input_recognizes_marks_documents(write_csv, tmp_path):
    csv_marks = write_csv(
        tmp_path / "exam3.csv",
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )
    assert classify_input(csv_marks)["kind"] == "marks"

    table_doc = _write_docx_table(
        tmp_path / "table.docx",
        ["Student", "Mark"],
        [["Alice", "88"], ["Ben", "79"]],
    )
    table_info = classify_input(table_doc)
    assert table_info["kind"] == "marks"
    assert table_info["row_count"] == 2

    line_doc = _write_docx_lines(tmp_path / "lines.docx", ["Alice 88", "Ben 79"])
    assert classify_input(line_doc)["kind"] == "marks"

    pdf = _write_pdf(tmp_path / "marks.pdf", ["Alice 88", "Ben 79/100"])
    assert classify_input(pdf)["kind"] == "marks"


def test_classify_input_recognizes_rosters(write_csv, tmp_path, roster):
    info = classify_input(roster)
    assert info["kind"] == "roster"
    assert info["student_count"] == 3

    with_extras = write_csv(
        tmp_path / "roster_email.csv",
        [
            ["Name", "Email"],
            ["Alice", "alice@example.test"],
            ["Ben", "ben@example.test"],
        ],
    )
    extras_info = classify_input(with_extras)
    assert extras_info["kind"] == "roster"
    assert extras_info["student_count"] == 2

    xlsx_roster = _roster_xlsx(tmp_path)
    xlsx_info = classify_input(xlsx_roster)
    assert xlsx_info["kind"] == "roster"
    assert xlsx_info["student_count"] == 3

    doc_roster = _write_docx_table(
        tmp_path / "roster.docx",
        ["Student ID", "Name", "Email"],
        [
            ["S001", "Alice", "alice@example.test"],
            ["S002", "Ben", "ben@example.test"],
        ],
    )
    doc_info = classify_input(doc_roster)
    assert doc_info["kind"] == "roster"
    assert doc_info["student_count"] == 2


def test_classify_input_refuses_unsupported_missing_and_corrupt(tmp_path):
    text_file = tmp_path / "notes.txt"
    text_file.write_text("Alice 88", encoding="utf-8")
    with pytest.raises(SheetwrightError) as excinfo:
        classify_input(text_file)
    assert "Unsupported file type" in str(excinfo.value)

    with pytest.raises(SheetwrightError) as excinfo:
        classify_input(tmp_path / "missing.csv")
    assert "File not found" in str(excinfo.value)

    corrupt = tmp_path / "broken.xlsx"
    corrupt.write_bytes(b"not a workbook")
    with pytest.raises(SheetwrightError) as excinfo:
        classify_input(corrupt)
    assert "Could not open workbook" in str(excinfo.value)

    strange = tmp_path / "strange.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append(["Foo", "Bar"])
    ws.append(["x", "y"])
    wb.save(strange)
    wb.close()
    with pytest.raises(SheetwrightError) as excinfo:
        classify_input(strange)
    assert "not a gradebook or class roster" in str(excinfo.value)

    empty = tmp_path / "empty.csv"
    empty.write_text("", encoding="utf-8")
    with pytest.raises(SheetwrightError) as excinfo:
        classify_input(empty)
    assert "is empty" in str(excinfo.value)


def test_desktop_state_classify_uses_open_workbook_for_simple_excel_marks(write_csv, tmp_path):
    book = _existing_book(tmp_path)
    simple = _simple_marks_book(tmp_path)
    state = DesktopState()

    assert state.classify(simple)["kind"] == "gradebook"

    state.choose_workbook(book)
    info = state.classify(simple)
    assert info["kind"] == "marks"
    assert "marks sheet" in info["message"]

    state.choose_marks(info["path"])
    changeset = state.prepare_preview("Exam 3")
    assert changeset["summary"]["marks_added"] == 3
    assert [change["student_name"] for change in changeset["changes"]] == [
        "Alice",
        "Ben",
        "Chloe",
    ]
    state.discard()
    assert state.classify(book)["kind"] == "gradebook"


def test_desktop_state_classify_refuses_while_preview_open(write_csv, tmp_path):
    book = _existing_book(tmp_path)
    marks = write_csv(
        tmp_path / "exam3.csv",
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )
    state = DesktopState()
    state.choose_workbook(book)
    state.choose_marks(marks)
    state.prepare_preview("Exam 3")

    with pytest.raises(SheetwrightError) as excinfo:
        state.classify(marks)
    assert "already open" in str(excinfo.value)


def test_create_gradebook_from_roster_loads_it_and_keeps_selected_marks(
    write_csv, tmp_path, roster
):
    marks = write_csv(
        tmp_path / "exam3.csv",
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )
    roster_before = roster.read_bytes()
    out = tmp_path / "New Gradebook.xlsx"
    state = DesktopState()

    state.choose_marks(marks)
    result = state.create_gradebook(roster, out)

    assert out.exists()
    assert result["students"] == 3
    assert "Created New Gradebook.xlsx with 3 students." == result["summary_text"]
    assert roster.read_bytes() == roster_before
    assert state.workbook_path == out
    assert state.marks_path == marks
    assert state.inspection["kind"] == "generated"
    assert state.inspection["student_count"] == 3
    assert state.visible_sheets == ["Gradebook"]
    assert state.history == []
    assert not state.can_undo
    assert state.last_result["kind"] == "created"

    changeset = state.prepare_preview("Exam 3")
    assert changeset["summary"]["marks_added"] == 3
    state.approve()
    assert [exam["name"] for exam in state.inspection["exam_columns"]] == ["Exam 3"]

    wb = load_workbook(out)
    try:
        ws = wb["Gradebook"]
        assert [ws.cell(row=1, column=col).value for col in (1, 2, 3, 4)] == [
            "Student ID",
            "Student Name",
            "Exam 3",
            "Average",
        ]
        assert ws.cell(row=2, column=3).value == 88
        assert ws.cell(row=2, column=4).value == '=IFERROR(AVERAGE(C2:C2),"")'
    finally:
        wb.close()


def test_create_gradebook_refuses_overwrite_bad_roster_and_open_preview(
    write_csv, tmp_path, roster
):
    state = DesktopState()
    existing = tmp_path / "Existing.xlsx"
    existing.write_bytes(b"keep me")
    with pytest.raises(SheetwrightError) as excinfo:
        state.create_gradebook(roster, existing)
    assert "already exists" in str(excinfo.value)
    assert existing.read_bytes() == b"keep me"
    assert state.workbook_path is None

    bad_roster = write_csv(
        tmp_path / "bad.csv",
        [["Student ID", "Email"], ["S001", "alice@example.test"]],
    )
    with pytest.raises(SheetwrightError) as excinfo:
        state.create_gradebook(bad_roster, tmp_path / "Bad.xlsx")
    assert "needs a 'Name' or 'Student Name' column" in str(excinfo.value)
    assert not (tmp_path / "Bad.xlsx").exists()

    book = _existing_book(tmp_path)
    marks = write_csv(
        tmp_path / "exam3.csv",
        [["Student", "Exam 3"], ["Alice", "88"], ["Ben", "79"], ["Chloe", "92"]],
    )
    state.choose_workbook(book)
    state.choose_marks(marks)
    state.prepare_preview("Exam 3")
    blocked_out = tmp_path / "Blocked.xlsx"
    with pytest.raises(SheetwrightError) as excinfo:
        state.create_gradebook(roster, blocked_out)
    assert "already open" in str(excinfo.value)
    assert not blocked_out.exists()
