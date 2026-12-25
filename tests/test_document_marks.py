import csv

import pytest
from docx import Document
from openpyxl import Workbook

from sheetwright import ConflictError, SheetwrightError, init_gradebook, stage_exam, storage
from sheetwright.cli import main


def _gradebook(tmp_path, name="Class.xlsx"):
    path = tmp_path / name
    wb = Workbook()
    ws = wb.active
    ws.title = "Grades"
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


def _write_docx_table(path, headers, rows, title="Exam 3"):
    document = Document()
    if title:
        document.add_heading(title, level=1)
    table = document.add_table(rows=1, cols=len(headers))
    for cell, header in zip(table.rows[0].cells, headers, strict=True):
        cell.text = str(header)
    for row in rows:
        cells = table.add_row().cells
        for cell, value in zip(cells, row, strict=True):
            cell.text = str(value)
    document.save(path)
    return path


def _write_docx_lines(path, lines, title=None):
    document = Document()
    if title:
        document.add_heading(title, level=1)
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
        (
            f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\n"
            f"startxref\n{xref_offset}\n%%EOF\n"
        ).encode("ascii")
    )
    path.write_bytes(bytes(data))
    return path


def test_word_table_marks_stage_into_existing_gradebook(tmp_path):
    book = _gradebook(tmp_path)
    original = book.read_bytes()
    marks = _write_docx_table(
        tmp_path / "exam3.docx",
        ["Student", "Exam 3"],
        [("Alice", 88), ("Ben", 79), ("Chloe", 92)],
    )

    changeset = stage_exam(book, "Exam 3", marks)

    assert changeset["exam"] == "Exam 3"
    assert changeset["summary"]["marks_added"] == 3
    assert [(change["student_name"], change["new"]) for change in changeset["changes"]] == [
        ("Alice", 88),
        ("Ben", 79),
        ("Chloe", 92),
    ]
    assert book.read_bytes() == original
    assert storage.staging_dir(book, changeset["staging_id"]).exists()


def test_word_line_list_marks_and_label_lines(tmp_path):
    book = _gradebook(tmp_path)
    marks = _write_docx_lines(
        tmp_path / "exam3.docx",
        [
            "Exam 3",
            "• Alice — 88",
            "Ben: 79",
            "Chloe\t92",
            "Class average 86",
            "Page 1",
        ],
        title="Gradebook",
    )

    changeset = stage_exam(book, "Exam 3", marks)

    assert [(change["student_name"], change["new"]) for change in changeset["changes"]] == [
        ("Alice", 88),
        ("Ben", 79),
        ("Chloe", 92),
    ]


def test_pdf_line_list_marks_are_imported(tmp_path):
    book = _gradebook(tmp_path)
    marks = _write_pdf(
        tmp_path / "exam_3.pdf",
        ["Exam 3", "Student Mark", "Alice 85/100", "Ben   79", "Chloe: 92.5"],
    )

    changeset = stage_exam(book, "Exam 3", marks)

    assert [(change["student_name"], change["new"]) for change in changeset["changes"]] == [
        ("Alice", 85),
        ("Ben", 79),
        ("Chloe", 92.5),
    ]


def test_document_marks_conflict_on_unknown_student(tmp_path):
    book = _gradebook(tmp_path)
    marks = _write_docx_lines(tmp_path / "exam3.docx", ["Alice 88", "Nobody 70"])

    with pytest.raises(ConflictError) as excinfo:
        stage_exam(book, "Exam 3", marks)

    assert "Nobody" in str(excinfo.value)
    assert "not in the roster" in str(excinfo.value)
    assert not storage.staging_root(book).exists()


def test_document_with_no_marks_gives_plain_english_error(tmp_path):
    book = _gradebook(tmp_path)
    marks = _write_docx_lines(tmp_path / "notes.docx", ["No marks were recorded today."])
    pdf = _write_pdf(tmp_path / "notes.pdf", ["No marks were recorded today."])

    for path in (marks, pdf):
        with pytest.raises(SheetwrightError) as excinfo:
            stage_exam(book, "Exam 3", path)
        message = str(excinfo.value)
        assert "Could not find student marks" in message
        assert path.name in message
        assert "'Alice 88'" in message


def test_word_document_with_several_marks_tables_is_refused(tmp_path):
    document = Document()
    for _ in range(2):
        table = document.add_table(rows=1, cols=2)
        table.rows[0].cells[0].text = "Student"
        table.rows[0].cells[1].text = "Mark"
        row = table.add_row().cells
        row[0].text = "Alice"
        row[1].text = "88"
    path = tmp_path / "tables.docx"
    document.save(path)
    book = _gradebook(tmp_path)

    with pytest.raises(SheetwrightError) as excinfo:
        stage_exam(book, "Exam 3", path)

    assert "several tables" in str(excinfo.value)


def test_word_table_roster_can_create_gradebook(tmp_path):
    roster = _write_docx_table(
        tmp_path / "roster.docx",
        ["Student ID", "Name"],
        [("S001", "Alice"), ("S002", "Ben"), ("S003", "Chloe")],
        title="",
    )
    out = tmp_path / "Gradebook.xlsx"

    result = init_gradebook(roster, out)

    assert result["students"] == 3
    assert out.exists()


def test_corrupt_word_and_pdf_files_give_plain_errors(tmp_path):
    book = _gradebook(tmp_path)
    for name in ("broken.docx", "broken.pdf"):
        path = tmp_path / name
        path.write_bytes(b"not a real document")
        with pytest.raises(SheetwrightError) as excinfo:
            stage_exam(book, "Exam 3", path)
        message = str(excinfo.value)
        if name.endswith(".docx"):
            assert "Could not open Word document" in message
        else:
            assert "Could not open PDF" in message


def test_negative_line_mark_is_reported_not_reinterpreted(tmp_path):
    book = _gradebook(tmp_path)
    marks = _write_docx_lines(tmp_path / "exam3.docx", ["Alice 88", "Ben -5"])

    with pytest.raises(ConflictError) as excinfo:
        stage_exam(book, "Exam 3", marks)

    assert "Ben" in str(excinfo.value)
    assert "not a valid mark" in str(excinfo.value)


def test_cli_add_reads_word_marks(tmp_path, capsys):
    book = _gradebook(tmp_path)
    marks = _write_docx_table(
        tmp_path / "exam3.docx",
        ["Student", "Exam 3"],
        [("Alice", 88), ("Ben", 79), ("Chloe", 92)],
    )

    code = main(
        [
            "add",
            "--workbook",
            str(book),
            "--exam",
            "Exam 3",
            "--marks",
            str(marks),
        ]
    )

    assert code == 0
    output = capsys.readouterr().out
    assert "Staged: Adds 1 exam (Exam 3) and 3 marks." in output
    assert "Alice — 88 (cell F2)" in output


def test_unsupported_marks_file_message_lists_document_types(tmp_path):
    book = _gradebook(tmp_path)
    csv_path = tmp_path / "marks.csv"
    with open(csv_path, "w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Student", "Exam 3"])
        writer.writerow(["Alice", "88"])
    assert stage_exam(book, "Exam 3", csv_path)["summary"]["marks_added"] == 1

    old_doc = tmp_path / "marks.doc"
    old_doc.write_text("Alice 88", encoding="utf-8")
    with pytest.raises(SheetwrightError) as excinfo:
        stage_exam(book, "Exam 4", old_doc)
    message = str(excinfo.value)
    assert "Unsupported file type" in message
    assert ".docx" in message
    assert ".pdf" in message
