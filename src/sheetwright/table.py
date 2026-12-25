"""Reading CSV/XLSX/DOCX/PDF tables and normalising cell values."""

from __future__ import annotations

import csv
import io
import math
import re
from pathlib import Path

from openpyxl import load_workbook

from .errors import SheetwrightError

_LINE_MARK_RE = re.compile(
    r"^(?P<name>.+?)(?:(?:\s*[,;:=]\s*)|(?:\s+[-–—]\s+)|(?:\s+))"
    r"(?P<mark>-?\d+(?:\.\d+)?)(?:\s*/\s*\d+(?:\.\d+)?)?$"
)
_IGNORED_LINE_PREFIXES = (
    "exam",
    "quiz",
    "test",
    "midterm",
    "final",
    "assignment",
    "marks",
    "page",
    "total",
    "average",
    "class average",
    "overall average",
    "mean",
    "median",
    "highest",
    "lowest",
    "date",
    "semester",
    "term",
    "section",
    "subject",
    "report",
    "sheetwright",
)

ID_HEADER_ALIASES = frozenset(
    {
        "student id",
        "student_id",
        "studentid",
        "id",
        "roll no",
        "roll number",
        "rollno",
        "roll_no",
    }
)
NAME_HEADER_ALIASES = frozenset(
    {
        "student name",
        "student_name",
        "studentname",
        "name",
        "student",
        "full name",
    }
)


def norm_header(value: object) -> str:
    """Normalise a header or label for case/whitespace-insensitive comparison."""
    return " ".join(str(value or "").strip().casefold().split())


def clean_text(value: object) -> str:
    """Trim and collapse whitespace; empty string for None."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return " ".join(str(value).split())


def clean_id(value: object) -> str:
    """Keep IDs as trimmed text; 101.0 becomes '101' but '001' stays '001'."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def normalize_name(value: object) -> str:
    return clean_text(value).casefold()


def parse_mark(value: object) -> int | float | None:
    """Return a non-negative number, or None for a blank. Raise ValueError if invalid."""
    if value is None:
        return None
    if isinstance(value, bool):
        raise ValueError(f"not a number: {value!r}")
    if isinstance(value, (int, float)):
        number: int | float = value
    elif isinstance(value, str):
        text = value.strip().replace(",", "")
        if not text:
            return None
        try:
            number = int(text)
        except ValueError:
            try:
                number = float(text)
            except ValueError as exc:
                raise ValueError(f"not a number: {value!r}") from exc
    else:
        raise ValueError(f"not a number: {value!r}")
    if isinstance(number, float):
        if not math.isfinite(number):
            raise ValueError("not a finite number")
        if number.is_integer():
            number = int(number)
    if number < 0:
        raise ValueError("mark cannot be negative")
    return number


def _clean_cell(value: object) -> object:
    if isinstance(value, str):
        text = value.replace("\ufeff", "").strip()
        return text if text else None
    return value


def _read_csv(path: Path) -> list[list[object]]:
    text: str | None = None
    last_error: Exception | None = None
    for encoding in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = path.read_text(encoding=encoding)
            break
        except UnicodeDecodeError as exc:
            last_error = exc
    if text is None:
        raise SheetwrightError(f"Could not read {path.name} as text: {last_error}")
    try:
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    return [list(row) for row in csv.reader(io.StringIO(text), dialect)]


def _is_ignored_line_name(name: str) -> bool:
    key = norm_header(name)
    for prefix in _IGNORED_LINE_PREFIXES:
        if key == prefix or key.startswith(prefix + " "):
            return True
    return False


def _parse_mark_lines(lines: list[str]) -> list[list[object]]:
    rows: list[list[object]] = []
    for raw_line in lines:
        line = raw_line.strip()
        line = re.sub(r"^[\u2022\u2023\u25e6*]\s+", "", line)
        line = re.sub(r"^[-\u2013\u2014]\s+", "", line)
        if not line:
            continue
        match = _LINE_MARK_RE.match(line)
        if match is None:
            continue
        name = clean_text(match.group("name")).strip(" ,;:-–—")
        mark = match.group("mark")
        if not name or _is_ignored_line_name(name):
            continue
        rows.append([name, mark])
    return rows


def _document_marks_error(path: Path) -> SheetwrightError:
    return SheetwrightError(
        f"Could not find student marks in {path.name}. Use a table with a Student/Name "
        "column and a mark column, or one line per student like 'Alice 88'."
    )


def _lines_to_rows(path: Path, lines: list[str]) -> list[list[object]]:
    rows = _parse_mark_lines(lines)
    if not rows:
        raise _document_marks_error(path)
    return [["Student", "Mark"], *rows]


def _docx_table_rows(table) -> list[list[object]]:
    rows: list[list[object]] = []
    for row in table.rows:
        cells: list[object] = []
        for cell in row.cells:
            text = clean_text(cell.text)
            cells.append(text if text else None)
        while cells and cells[-1] is None:
            cells.pop()
        if any(cell is not None for cell in cells):
            rows.append(cells)
    return rows


def _read_docx(path: Path) -> list[list[object]]:
    try:
        from docx import Document
    except Exception as exc:  # noqa: BLE001
        raise SheetwrightError("Word document reading is not available.") from exc
    try:
        document = Document(str(path))
    except Exception as exc:  # noqa: BLE001
        raise SheetwrightError(f"Could not open Word document {path.name}: {exc}") from exc

    tables = [_docx_table_rows(table) for table in document.tables]
    tables = [rows for rows in tables if rows]
    candidates: list[list[list[object]]] = []
    for rows in tables:
        if len(rows) < 2:
            continue
        headers = [clean_text(value) for value in rows[0]]
        id_idx, name_idx = find_identity_columns(headers)
        if id_idx is not None or name_idx is not None:
            candidates.append(rows)
    if len(candidates) > 1:
        raise SheetwrightError(
            f"{path.name} has several tables that look like marks tables. "
            "Keep one marks table and try again."
        )
    if candidates:
        return candidates[0]
    usable = [rows for rows in tables if len(rows) >= 2 and len(rows[0]) >= 2]
    if len(usable) == 1:
        return usable[0]
    if len(usable) > 1:
        raise SheetwrightError(
            f"{path.name} has several tables, and none has a Student/Name header. "
            "Keep one marks table or add a Student/Name column."
        )
    lines = [clean_text(paragraph.text) for paragraph in document.paragraphs]
    return _lines_to_rows(path, [line for line in lines if line])


def _read_pdf(path: Path) -> list[list[object]]:
    try:
        from pypdf import PdfReader
    except Exception as exc:  # noqa: BLE001
        raise SheetwrightError("PDF reading is not available.") from exc
    try:
        reader = PdfReader(str(path))
        if reader.is_encrypted:
            unlocked = False
            try:
                unlocked = bool(reader.decrypt(""))
            except Exception:  # noqa: BLE001
                unlocked = False
            if not unlocked:
                raise SheetwrightError(
                    f"{path.name} is password-protected. Save an unlocked copy and try again."
                )
        page_count = len(reader.pages)
    except SheetwrightError:
        raise
    except Exception as exc:  # noqa: BLE001
        raise SheetwrightError(f"Could not open PDF {path.name}: {exc}") from exc

    for layout in (True, False):
        lines: list[str] = []
        for page_index in range(page_count):
            try:
                page = reader.pages[page_index]
                if layout:
                    try:
                        text = page.extract_text(extraction_mode="layout") or ""
                    except Exception:  # noqa: BLE001
                        text = ""
                else:
                    text = page.extract_text() or ""
            except Exception:  # noqa: BLE001
                text = ""
            lines.extend(text.splitlines())
        rows = _parse_mark_lines(lines)
        if rows:
            return [["Student", "Mark"], *rows]
    raise _document_marks_error(path)


def read_table(path: Path) -> tuple[list[str], list[list[object]]]:
    """Read the first sheet (or CSV/Word/PDF table) into headers plus data rows."""
    path = Path(path)
    if not path.exists():
        raise SheetwrightError(f"File not found: {path}")
    suffix = path.suffix.lower()
    if suffix == ".csv":
        raw = _read_csv(path)
    elif suffix in {".xlsx", ".xlsm"}:
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
        except Exception as exc:  # noqa: BLE001
            raise SheetwrightError(f"Could not open spreadsheet {path.name}: {exc}") from exc
        try:
            ws = wb.worksheets[0]
            raw = [list(row) for row in ws.iter_rows(values_only=True)]
        finally:
            wb.close()
    elif suffix == ".docx":
        raw = _read_docx(path)
    elif suffix == ".pdf":
        raw = _read_pdf(path)
    else:
        raise SheetwrightError(
            f"Unsupported file type '{suffix or '(none)'}'. Use .csv, .xlsx, .docx, or .pdf."
        )

    rows: list[list[object]] = []
    for raw_row in raw:
        cleaned = [_clean_cell(value) for value in raw_row]
        while cleaned and cleaned[-1] is None:
            cleaned.pop()
        if any(value is not None for value in cleaned):
            rows.append(cleaned)
    if not rows:
        raise SheetwrightError(f"{path.name} is empty.")

    headers = [clean_text(value) for value in rows[0]]
    if not headers:
        raise SheetwrightError(f"{path.name} has no header row.")
    for index, header in enumerate(headers, start=1):
        if not header:
            raise SheetwrightError(
                f"{path.name}: column {index} has an empty header. Fill it in and try again."
            )
    seen: set[str] = set()
    for header in headers:
        key = norm_header(header)
        if key in seen:
            raise SheetwrightError(f"{path.name}: duplicate column header '{header}'.")
        seen.add(key)

    data_rows: list[list[object]] = []
    for raw_row in rows[1:]:
        row = list(raw_row[: len(headers)])
        row += [None] * (len(headers) - len(row))
        if any(value is not None for value in raw_row[len(headers) :]):
            raise SheetwrightError(
                f"{path.name}: a row has more values than there are column headers."
            )
        data_rows.append(row)
    if not data_rows:
        raise SheetwrightError(f"{path.name} has headers but no data rows.")
    return headers, data_rows


def find_identity_columns(headers: list[str]) -> tuple[int | None, int | None]:
    """Return (id column index, name column index), each maybe None."""
    id_index = None
    name_index = None
    for index, header in enumerate(headers):
        key = norm_header(header)
        if key in ID_HEADER_ALIASES and id_index is None:
            id_index = index
        if key in NAME_HEADER_ALIASES and name_index is None:
            name_index = index
    return id_index, name_index
