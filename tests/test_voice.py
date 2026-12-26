import csv
import io
import threading

import pytest
from openpyxl import load_workbook

from sheetwright import (
    SheetwrightError,
    VoiceDraft,
    init_gradebook,
    parse_command,
    parse_mark_phrase,
    parse_spoken_number,
)
from sheetwright import voice as voice_module
from sheetwright.desktop import DesktopState

STUDENTS = [
    {"row": 2, "id": "S001", "name": "Alice"},
    {"row": 3, "id": "S002", "name": "Ben"},
    {"row": 4, "id": "S003", "name": "Chloe"},
]


def _draft(students=None):
    return VoiceDraft(students if students is not None else STUDENTS)


def test_parse_mark_phrase_accepts_spoken_formats():
    assert parse_mark_phrase("Alice 88") == ("Alice", 88)
    assert parse_mark_phrase("  Alice,   88. ") == ("Alice", 88)
    assert parse_mark_phrase("Alice: 88") == ("Alice", 88)
    assert parse_mark_phrase("Alice - 88") == ("Alice", 88)
    assert parse_mark_phrase("Alice 88 out of 100") == ("Alice", 88)
    assert parse_mark_phrase("Alice 88 percent") == ("Alice", 88)
    assert parse_mark_phrase("Alice got 88") == ("Alice", 88)
    assert parse_mark_phrase("Mary Jane 92") == ("Mary Jane", 92)
    assert parse_mark_phrase("Alice eighty eight") == ("Alice", 88)
    assert parse_mark_phrase("Alice eighty-eight") == ("Alice", 88)
    assert parse_mark_phrase("Ben seventy nine point five") == ("Ben", 79.5)
    assert parse_mark_phrase("Alice one hundred") == ("Alice", 100)
    assert parse_spoken_number("twenty one") == 21
    assert parse_spoken_number("80") == 80
    assert parse_spoken_number("88.5") == 88.5


def test_parse_mark_phrase_and_command_refuse_unclear_input():
    assert parse_command("Undo!") == "undo"
    assert parse_command("undo last entry") == "undo"
    assert parse_command("read back") == "read_back"
    assert parse_command("read that back") == "read_back"
    assert parse_command("Alice 88") is None

    for text in ("", "Alice", "Alice notanumber"):
        with pytest.raises(ValueError):
            parse_mark_phrase(text)
    with pytest.raises(ValueError) as excinfo:
        parse_mark_phrase("Alice -5")
    assert "negative" in str(excinfo.value)
    with pytest.raises(ValueError):
        parse_spoken_number("eighty banana")


def test_voice_draft_fills_rows_reads_back_and_undoes():
    draft = _draft()
    assert draft.count == 0
    assert draft.total == 0
    assert [row["mark"] for row in draft.rows()] == [None, None, None]

    first = draft.apply_transcript("Alice 88")
    assert first["status"] == "applied"
    assert first["action"] == "added"
    assert first["student_id"] == "S001"
    assert first["message"] == "Alice: 88"
    assert draft.rows()[0]["mark"] == 88
    assert draft.rows()[0]["status"] == "added"

    assert draft.apply_transcript("Ben 79")["action"] == "added"
    assert draft.apply_transcript("Chloe ninety two")["mark"] == 92
    assert draft.count == 3
    assert draft.total == 259
    assert [row["mark"] for row in draft.rows()] == [88, 79, 92]

    read_back = draft.apply_transcript("read back")
    assert read_back["status"] == "info"
    assert read_back["count"] == 3
    assert read_back["total"] == 259
    assert read_back["message"] == "3 marks, total 259."
    assert read_back["speak_text"] == "3 marks, total 259."

    update = draft.apply_transcript("Alice 90")
    assert update["action"] == "changed"
    assert update["old"] == 88
    assert "88 → 90" in update["message"]
    assert draft.total == 261

    undone = draft.apply_transcript("undo")
    assert undone["action"] == "undo"
    assert "back to 88" in undone["message"]
    assert draft.rows()[0]["mark"] == 88
    assert draft.total == 259

    undone = draft.apply_transcript("undo")
    assert "Removed last entry: Chloe 92." in undone["message"]
    assert draft.rows()[2]["mark"] is None
    assert draft.count == 2
    assert draft.total == 167

    assert draft.apply_transcript("undo")["action"] == "undo"
    assert draft.apply_transcript("undo")["action"] == "undo"
    assert draft.count == 0
    empty_undo = draft.apply_transcript("undo")
    assert empty_undo["status"] == "rejected"
    assert "Nothing to undo" in empty_undo["message"]
    assert draft.apply_transcript("read back")["message"].startswith("No marks yet.")


def test_voice_draft_refuses_unknown_ambiguous_and_bad_phrases():
    draft = _draft()
    applied = draft.apply_transcript("Alice 88")
    assert applied["status"] == "applied"

    unknown = draft.apply_transcript("Zara 88")
    assert unknown["status"] == "rejected"
    assert "not in this gradebook" in unknown["message"]
    assert draft.count == 1

    blank = draft.apply_transcript("   ")
    assert blank["status"] == "rejected"
    assert "did not hear" in blank["message"]

    no_mark = draft.apply_transcript("Alice")
    assert no_mark["status"] == "rejected"
    assert "Could not find a mark" in no_mark["message"]

    negative = draft.apply_transcript("Ben -5")
    assert negative["status"] == "rejected"
    assert "negative" in negative["message"]
    assert draft.count == 1
    assert len(draft.history) == 1

    duplicate_students = [
        {"row": 2, "id": "S001", "name": "Chen"},
        {"row": 3, "id": "S002", "name": "Chen"},
        {"row": 4, "id": "S003", "name": "Dev"},
    ]
    duplicate = _draft(duplicate_students)
    ambiguous = duplicate.apply_transcript("Chen 88")
    assert ambiguous["status"] == "rejected"
    assert "matches more than one student" in ambiguous["message"]
    assert duplicate.count == 0

    by_id = duplicate.apply_transcript("S002 88")
    assert by_id["status"] == "applied"
    assert by_id["student_id"] == "S002"
    assert duplicate.rows()[1]["mark"] == 88
    assert duplicate.rows()[0]["mark"] is None


def test_voice_draft_exports_marks_csv_for_normal_preview_flow(write_csv, tmp_path, roster):
    book = tmp_path / "Gradebook.xlsx"
    init_gradebook(roster, book)
    original = book.read_bytes()
    state = DesktopState()
    inspection = state.choose_workbook(book)
    draft = VoiceDraft(inspection["students"])

    with pytest.raises(SheetwrightError) as excinfo:
        draft.export_csv(tmp_path / "empty.csv")
    assert "No spoken marks" in str(excinfo.value)

    assert draft.apply_transcript("Alice 88")["status"] == "applied"
    assert draft.apply_transcript("Ben seventy nine")["status"] == "applied"
    assert draft.apply_transcript("Chloe 92")["status"] == "applied"

    marks_path = draft.export_csv(tmp_path / "spoken.csv")
    rows = list(csv.reader(io.StringIO(marks_path.read_text(encoding="utf-8"))))
    assert rows == [
        ["Student ID", "Student", "Mark"],
        ["S001", "Alice", "88"],
        ["S002", "Ben", "79"],
        ["S003", "Chloe", "92"],
    ]

    state.choose_marks(marks_path)
    changeset = state.prepare_preview("Exam 3")
    assert book.read_bytes() == original
    assert changeset["summary"]["marks_added"] == 3
    assert changeset["exam"] == "Exam 3"

    state.approve()
    wb = load_workbook(book)
    try:
        ws = wb["Gradebook"]
        assert [ws.cell(row=row, column=3).value for row in (2, 3, 4)] == [88, 79, 92]
        assert ws.cell(row=2, column=4).value == '=IFERROR(AVERAGE(C2:C2),"")'
    finally:
        wb.close()


def test_speech_listener_falls_back_when_unavailable(monkeypatch):
    monkeypatch.setattr(voice_module.sys, "platform", "linux")
    assert "only available on Windows" in voice_module.voice_unavailable_reason()
    monkeypatch.setattr(voice_module, "speak_text", lambda _text: False)

    events = []
    listener = voice_module.SpeechListener(
        on_text=lambda text: events.append(("text", text)),
        on_error=lambda message: events.append(("error", message)),
        on_stopped=lambda: events.append(("stopped", None)),
    )
    listener.start()
    assert events[0][0] == "error"
    assert "only available on Windows" in events[0][1]
    assert events[-1][0] == "stopped"

    monkeypatch.setattr(voice_module.sys, "platform", "win32")
    monkeypatch.setattr(voice_module, "powershell_executable", lambda: None)
    reason = voice_module.voice_unavailable_reason()
    assert "Windows PowerShell" in reason
    assert voice_module.speak_text("hello") is False


def test_speech_listener_reports_start_failure_and_streams_protocol(monkeypatch):
    monkeypatch.setattr(voice_module.sys, "platform", "win32")
    monkeypatch.setattr(voice_module, "powershell_executable", lambda: "powershell.exe")

    def broken_popen(*_args, **_kwargs):
        raise OSError("boom")

    monkeypatch.setattr(voice_module.subprocess, "Popen", broken_popen)
    events = []
    done = threading.Event()

    def on_stopped():
        events.append(("stopped", None))
        done.set()

    listener = voice_module.SpeechListener(
        on_text=lambda text: events.append(("text", text)),
        on_error=lambda message: events.append(("error", message)),
        on_stopped=on_stopped,
    )
    listener.start()
    assert done.wait(timeout=3)
    error_messages = [payload for kind, payload in events if kind == "error"]
    assert error_messages
    assert "Could not start voice recognition" in error_messages[0]
    assert "boom" in error_messages[0]

    class FakeProcess:
        def __init__(self):
            self.stdout = io.StringIO("VOICE_READY\nVOICE_TEXT:Alice 88\nVOICE_TEXT:read back\n")
            self.stderr = io.StringIO("")
            self._terminated = False

        def poll(self):
            return 0 if self._terminated else None

        def terminate(self):
            self._terminated = True

        def wait(self):
            return 0

    streamed = []
    stopped = threading.Event()
    stream_listener = None

    def on_text(text):
        streamed.append(text)
        if stream_listener is not None:
            stream_listener.stop()

    stream_listener = voice_module.SpeechListener(
        on_text=on_text,
        on_error=lambda message: streamed.append(("error", message)),
        on_ready=lambda: streamed.append("ready"),
        on_stopped=stopped.set,
    )
    monkeypatch.setattr(voice_module.subprocess, "Popen", lambda *a, **k: FakeProcess())
    stream_listener.start()
    assert stopped.wait(timeout=3)
    assert streamed == ["ready", "Alice 88", "read back"]
