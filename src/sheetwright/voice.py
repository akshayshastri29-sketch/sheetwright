"""Offline voice entry: spoken-mark parsing, draft state, and local speech helpers."""

from __future__ import annotations

import base64
import csv
import os
import re
import shutil
import subprocess
import sys
import threading
from collections import defaultdict
from pathlib import Path

from .errors import SheetwrightError
from .table import clean_id, clean_text, normalize_name, parse_mark

_UNITS = {
    "zero": 0,
    "one": 1,
    "two": 2,
    "three": 3,
    "four": 4,
    "five": 5,
    "six": 6,
    "seven": 7,
    "eight": 8,
    "nine": 9,
}
_TEENS = {
    "ten": 10,
    "eleven": 11,
    "twelve": 12,
    "thirteen": 13,
    "fourteen": 14,
    "fifteen": 15,
    "sixteen": 16,
    "seventeen": 17,
    "eighteen": 18,
    "nineteen": 19,
}
_TENS = {
    "twenty": 20,
    "thirty": 30,
    "forty": 40,
    "fifty": 50,
    "sixty": 60,
    "seventy": 70,
    "eighty": 80,
    "ninety": 90,
}
_NUMBER_WORDS = (
    frozenset(_UNITS) | frozenset(_TEENS) | frozenset(_TENS) | {"hundred", "and", "point"}
)
_NAME_FILLERS = frozenset({"got", "scored", "has", "have", "is", "for", "score", "mark", "marks"})
_NUMERIC_MARK_RE = re.compile(
    r"^(?P<name>.+?)(?:(?:\s*[,;:=]\s*)|(?:\s+[-\u2013\u2014]\s+)|(?:\s+))"
    r"(?P<mark>-?\d+(?:\.\d+)?)$"
)
_FRACTION_SUFFIX_RE = re.compile(
    r"\s*(?:out\s+of|over|/)\s*\d+(?:\.\d+)?\s*$",
    re.IGNORECASE,
)
_UNIT_SUFFIX_RE = re.compile(r"\s+(?:percent|points?|marks?)\s*$", re.IGNORECASE)

# Runs locally with Windows PowerShell 5.1 and System.Speech. No network calls.
LISTENER_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
try {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    Add-Type -AssemblyName System.Speech
    $engine = New-Object System.Speech.Recognition.SpeechRecognitionEngine
    $engine.LoadGrammar((New-Object System.Speech.Recognition.DictationGrammar))
    $engine.SetInputToDefaultAudioDevice()
    $engine.InitialSilenceTimeout = [TimeSpan]::FromSeconds(20)
    $engine.BabbleTimeout = [TimeSpan]::FromSeconds(0)
} catch {
    [Console]::Error.WriteLine("VOICE_ERROR:" + $_.Exception.Message)
    exit 2
}
[Console]::Out.WriteLine("VOICE_READY")
[Console]::Out.Flush()
while ($true) {
    try {
        $result = $engine.Recognize()
        if ($result -ne $null -and $result.Text) {
            [Console]::Out.WriteLine("VOICE_TEXT:" + $result.Text)
            [Console]::Out.Flush()
        }
    } catch {
        [Console]::Error.WriteLine("VOICE_ERROR:" + $_.Exception.Message)
        exit 3
    }
}
"""

TTS_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
try {
    Add-Type -AssemblyName System.Speech
    $synthesizer = New-Object System.Speech.Synthesis.SpeechSynthesizer
    $synthesizer.Speak($env:SHEETWRIGHT_SPEAK_TEXT)
} catch {
    exit 1
}
"""


def _normalize_phrase(text: object) -> str:
    return " ".join(str(text or "").strip().split())


def _command_key(text: str) -> str:
    return " ".join(re.sub(r"[\W_]+", " ", text.casefold()).split())


def parse_command(text: object) -> str | None:
    """Recognize quick spoken commands; return 'undo', 'read_back', or None."""
    key = _command_key(_normalize_phrase(text))
    if key in {"undo", "undo that", "undo last", "undo last entry", "remove last entry"}:
        return "undo"
    if key in {
        "read back",
        "readback",
        "read that back",
        "read it back",
        "read out",
        "read out loud",
    }:
        return "read_back"
    return None


def _word_digits(tokens: list[str]) -> str:
    digits: list[str] = []
    for token in tokens:
        if token in _UNITS:
            digits.append(str(_UNITS[token]))
        elif len(token) == 1 and token.isdigit():
            digits.append(token)
        else:
            raise ValueError(f"not a digit word: {token!r}")
    if not digits:
        raise ValueError("missing decimal digits")
    return "".join(digits)


def _parse_integer_words(tokens: list[str]) -> int:
    if not tokens:
        raise ValueError("missing number")
    total = 0
    current = 0
    seen = False
    for token in tokens:
        if token == "and":
            continue
        if token in _UNITS:
            current += _UNITS[token]
            seen = True
        elif token in _TEENS:
            current += _TEENS[token]
            seen = True
        elif token in _TENS:
            current += _TENS[token]
            seen = True
        elif token == "hundred":
            if current == 0:
                current = 1
            total += current * 100
            current = 0
            seen = True
        else:
            raise ValueError(f"not a number word: {token!r}")
    if not seen:
        raise ValueError("missing number")
    return total + current


def parse_spoken_number(text: object) -> int | float:
    """Parse a numeric string or simple English number words such as 'eighty eight'."""
    phrase = _normalize_phrase(text).strip(" .,!?;:")
    if not phrase:
        raise ValueError("missing mark")
    if re.fullmatch(r"-?\d+(?:\.\d+)?", phrase):
        number = float(phrase) if "." in phrase else int(phrase)
        return int(number) if isinstance(number, float) and number.is_integer() else number
    tokens = [token for token in re.split(r"[\s-]+", phrase.casefold()) if token]
    if not tokens or any(token not in _NUMBER_WORDS for token in tokens):
        raise ValueError("not a spoken number")
    if "point" in tokens:
        point_index = tokens.index("point")
        if tokens.count("point") > 1:
            raise ValueError("too many decimal points")
        whole_tokens = tokens[:point_index]
        fractional_tokens = tokens[point_index + 1 :]
        if not fractional_tokens:
            raise ValueError("missing decimal digits")
        whole = _parse_integer_words(whole_tokens)
        fraction = _word_digits(fractional_tokens)
        return float(f"{whole}.{fraction}")
    return _parse_integer_words(tokens)


def _strip_mark_suffix(text: str) -> str:
    cleaned = _FRACTION_SUFFIX_RE.sub("", text).strip()
    return _UNIT_SUFFIX_RE.sub("", cleaned).strip()


def _clean_name_tokens(tokens: list[str]) -> str:
    name_tokens = [token.strip(" ,;:") for token in tokens if token.strip(" ,;:")]
    while name_tokens and name_tokens[-1].casefold() in _NAME_FILLERS:
        name_tokens.pop()
    return clean_text(" ".join(name_tokens)).strip(" ,;:-")


def _validated_mark(value: int | float) -> int | float:
    validated = parse_mark(value)
    assert validated is not None
    return validated


def parse_mark_phrase(text: object) -> tuple[str, int | float]:
    """Split a spoken phrase like 'Alice 88' into a name and mark."""
    cleaned = _normalize_phrase(text).strip(" .,!?;:")
    if not cleaned:
        raise ValueError("Say a student name and a mark, like 'Alice 88'.")
    cleaned = _strip_mark_suffix(cleaned)
    numeric = _NUMERIC_MARK_RE.fullmatch(cleaned)
    if numeric is not None:
        name = _clean_name_tokens(numeric.group("name").split())
        mark = parse_spoken_number(numeric.group("mark"))
        if not name:
            raise ValueError("Say a student name and a mark, like 'Alice 88'.")
        return name, _validated_mark(mark)

    tokens = [token.strip(" ,;:") for token in cleaned.split()]
    for index in range(1, len(tokens)):
        candidate = tokens[index:]
        candidate_words = re.split(r"[\s-]+", " ".join(candidate).casefold())
        if not candidate_words or any(word not in _NUMBER_WORDS for word in candidate_words):
            continue
        try:
            mark = parse_spoken_number(" ".join(candidate))
        except ValueError:
            continue
        name = _clean_name_tokens(tokens[:index])
        if name:
            return name, _validated_mark(mark)
    raise ValueError(
        f"Could not find a mark in '{cleaned}'. Say a name and number, like 'Alice 88'."
    )


def _format_mark(value: int | float) -> str:
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


class VoiceDraft:
    """Mutable draft of spoken marks against one gradebook roster."""

    def __init__(self, students: list[dict]) -> None:
        self.students: list[dict] = []
        self._by_id: dict[str, dict] = {}
        self._by_name: dict[str, list[dict]] = defaultdict(list)
        for student in students:
            student_id = clean_id(student.get("id"))
            name = clean_text(student.get("name"))
            if not name:
                continue
            entry = {
                "row": student.get("row"),
                "id": student_id,
                "id_key": student_id.casefold(),
                "name": name,
                "name_key": normalize_name(name),
            }
            self.students.append(entry)
            if entry["id_key"]:
                self._by_id[entry["id_key"]] = entry
            self._by_name[entry["name_key"]].append(entry)
        self.marks: dict[str, int | float] = {}
        self.statuses: dict[str, str] = {}
        self.history: list[dict] = []

    @property
    def count(self) -> int:
        return len(self.marks)

    @property
    def total(self) -> int | float:
        total = sum(self.marks.values())
        if isinstance(total, float) and total.is_integer():
            return int(total)
        return total

    def rows(self) -> list[dict]:
        return [
            {
                "student_id": student["id"],
                "student_name": student["name"],
                "row": student["row"],
                "mark": self.marks.get(student["id_key"]),
                "status": self.statuses.get(student["id_key"], ""),
            }
            for student in self.students
        ]

    def marked_rows(self) -> list[dict]:
        return [row for row in self.rows() if row["mark"] is not None]

    def _match_student(self, name: str) -> tuple[dict | None, str | None]:
        key = name.casefold()
        by_id = self._by_id.get(key)
        if by_id is not None:
            return by_id, None
        matches = self._by_name.get(normalize_name(name), [])
        if not matches:
            return None, f"'{name}' is not in this gradebook roster."
        if len(matches) > 1:
            return (
                None,
                f"'{name}' matches more than one student — say a Student ID or edit the "
                "mark in the preview.",
            )
        return matches[0], None

    def apply_transcript(self, text: object) -> dict:
        """Apply one recognized phrase: mark, undo, or read back."""
        cleaned = _normalize_phrase(text)
        if not cleaned:
            return self._rejected(
                "", "I did not hear anything. Say a name and mark, like 'Alice 88'."
            )
        command = parse_command(cleaned)
        if command == "undo":
            return self.undo()
        if command == "read_back":
            return self.read_back()
        try:
            name, mark = parse_mark_phrase(cleaned)
        except ValueError as exc:
            return self._rejected(cleaned, str(exc))
        student, problem = self._match_student(name)
        if problem is not None:
            return self._rejected(cleaned, problem)
        assert student is not None
        key = student["id_key"]
        old_value = self.marks.get(key)
        self.history.append(
            {
                "student_key": key,
                "student_id": student["id"],
                "student_name": student["name"],
                "old_value": old_value,
                "new_value": mark,
                "text": cleaned,
            }
        )
        self.marks[key] = mark
        if old_value is None:
            self.statuses[key] = "added"
            action = "added"
            message = f"{student['name']}: {_format_mark(mark)}"
        else:
            self.statuses[key] = "updated"
            action = "changed"
            message = (
                f"{student['name']}: {_format_mark(old_value)} → {_format_mark(mark)} (updated)"
            )
        return {
            "status": "applied",
            "action": action,
            "transcript": cleaned,
            "student_id": student["id"],
            "student_name": student["name"],
            "mark": mark,
            "old": old_value,
            "message": message,
            "speak_text": None,
        }

    def undo(self) -> dict:
        """Remove the most recent spoken entry, restoring any mark it replaced."""
        if not self.history:
            return {
                "status": "rejected",
                "action": "undo",
                "transcript": "undo",
                "message": "Nothing to undo — no spoken marks yet.",
                "speak_text": None,
            }
        entry = self.history.pop()
        key = entry["student_key"]
        old_value = entry["old_value"]
        if old_value is None:
            self.marks.pop(key, None)
            self.statuses.pop(key, None)
            message = (
                f"Removed last entry: {entry['student_name']} {_format_mark(entry['new_value'])}."
            )
        else:
            self.marks[key] = old_value
            self.statuses[key] = "updated"
            message = (
                f"Undid last entry: {entry['student_name']} is back to {_format_mark(old_value)}."
            )
        return {
            "status": "applied",
            "action": "undo",
            "transcript": "undo",
            "student_id": entry["student_id"],
            "student_name": entry["student_name"],
            "mark": self.marks.get(key),
            "old": entry["new_value"],
            "message": message,
            "speak_text": None,
        }

    def read_back(self) -> dict:
        """Return the current count and total, with text for local read-aloud."""
        if not self.marks:
            message = "No marks yet. Say a student name and a mark, like 'Alice 88'."
            return {
                "status": "info",
                "action": "read_back",
                "transcript": "read back",
                "count": 0,
                "total": 0,
                "message": message,
                "speak_text": message,
            }
        noun = "mark" if self.count == 1 else "marks"
        message = f"{self.count} {noun}, total {_format_mark(self.total)}."
        return {
            "status": "info",
            "action": "read_back",
            "transcript": "read back",
            "count": self.count,
            "total": self.total,
            "message": message,
            "speak_text": message,
        }

    def summary_text(self) -> str:
        noun = "mark" if self.count == 1 else "marks"
        return f"{self.count} spoken {noun}, total {_format_mark(self.total)}"

    def export_csv(self, path) -> Path:
        """Write spoken marks as a marks CSV that the normal preview flow can read."""
        rows = self.marked_rows()
        if not rows:
            raise SheetwrightError("No spoken marks to use yet. Say a student name and mark first.")
        path = Path(path)
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            with open(path, "w", newline="", encoding="utf-8") as handle:
                writer = csv.writer(handle)
                writer.writerow(["Student ID", "Student", "Mark"])
                for row in rows:
                    writer.writerow([row["student_id"], row["student_name"], row["mark"]])
        except OSError as exc:
            raise SheetwrightError(f"Could not save spoken marks for preview: {exc}") from exc
        return path

    def _rejected(self, transcript: str, message: str) -> dict:
        return {
            "status": "rejected",
            "action": "rejected",
            "transcript": transcript,
            "message": message,
            "speak_text": None,
        }


def powershell_executable() -> str | None:
    """Return the Windows PowerShell executable used for local System.Speech."""
    if sys.platform != "win32":
        return None
    return shutil.which("powershell.exe") or shutil.which("powershell")


def voice_unavailable_reason() -> str | None:
    if sys.platform != "win32":
        return (
            "Voice entry uses Windows' built-in speech recognition and is only available on "
            "Windows. You can still choose or drop a marks file."
        )
    if powershell_executable() is None:
        return (
            "Voice entry needs Windows PowerShell and its built-in System.Speech component. "
            "You can still choose or drop a marks file."
        )
    return None


def _encoded_command(script: str) -> str:
    return base64.b64encode(script.encode("utf-16-le")).decode("ascii")


class SpeechListener:
    """Stream locally recognized phrases from Windows System.Speech on a worker thread."""

    def __init__(self, on_text, on_error, on_ready=None, on_stopped=None) -> None:
        self._on_text = on_text
        self._on_error = on_error
        self._on_ready = on_ready or (lambda: None)
        self._on_stopped = on_stopped or (lambda: None)
        self._process = None
        self._thread: threading.Thread | None = None
        self._stop_event = threading.Event()

    def start(self) -> None:
        if self._thread is not None and self._thread.is_alive():
            return
        reason = voice_unavailable_reason()
        if reason:
            self._on_error(reason)
            self._on_stopped()
            return
        self._thread = threading.Thread(target=self._run, name="sheetwright-voice", daemon=True)
        self._thread.start()

    def is_running(self) -> bool:
        return self._thread is not None and self._thread.is_alive()

    def stop(self) -> None:
        self._stop_event.set()
        process = self._process
        if process is not None and process.poll() is None:
            try:
                process.terminate()
            except OSError:
                pass

    def _error_text(self, stderr: str, exit_code: int | None) -> str:
        match = re.search(r"VOICE_ERROR:(.+)", stderr or "")
        if match:
            detail = match.group(1).strip()
        elif stderr and stderr.strip():
            detail = " ".join(stderr.strip().split())
        else:
            detail = f"Voice recognition stopped (exit code {exit_code})."
        return (
            "Voice entry is not available: "
            f"{detail} Check that a microphone and Windows speech recognition are set up, "
            "or choose a marks file instead."
        )

    def _run(self) -> None:
        executable = powershell_executable()
        if executable is None:
            self._on_error(voice_unavailable_reason() or "Voice entry is not available.")
            self._on_stopped()
            return
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if sys.platform == "win32" else 0
        try:
            process = subprocess.Popen(
                [
                    executable,
                    "-NoProfile",
                    "-NonInteractive",
                    "-EncodedCommand",
                    _encoded_command(LISTENER_SCRIPT),
                ],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                encoding="utf-8",
                errors="replace",
                creationflags=creationflags,
            )
        except OSError as exc:
            self._on_error(
                f"Could not start voice recognition: {exc} Check that Windows PowerShell "
                "is available, or choose a marks file instead."
            )
            self._on_stopped()
            return
        self._process = process
        if self._stop_event.is_set():
            try:
                process.terminate()
            except OSError:
                pass
        try:
            if process.stdout is not None:
                for raw_line in process.stdout:
                    line = raw_line.strip()
                    if line == "VOICE_READY":
                        self._on_ready()
                    elif line.startswith("VOICE_TEXT:"):
                        text = line[len("VOICE_TEXT:") :].strip()
                        if text:
                            self._on_text(text)
            stderr = process.stderr.read() if process.stderr is not None else ""
            exit_code = process.wait()
        except Exception as exc:  # noqa: BLE001
            stderr = str(exc)
            exit_code = None
        finally:
            self._process = None
        if not self._stop_event.is_set():
            self._on_error(self._error_text(stderr, exit_code))
        self._on_stopped()


def speak_text(text: object) -> bool:
    """Read text aloud locally with Windows System.Speech; return False if unavailable."""
    message = _normalize_phrase(text)
    if not message or voice_unavailable_reason() is not None:
        return False
    executable = powershell_executable()
    if executable is None:
        return False
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if sys.platform == "win32" else 0
    environment = {**os.environ, "SHEETWRIGHT_SPEAK_TEXT": message}
    try:
        result = subprocess.run(
            [
                executable,
                "-NoProfile",
                "-NonInteractive",
                "-EncodedCommand",
                _encoded_command(TTS_SCRIPT),
            ],
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            env=environment,
            timeout=20,
            creationflags=creationflags,
            check=False,
        )
    except (OSError, subprocess.SubprocessError):
        return False
    return result.returncode == 0


def speak_async(text: object) -> None:
    """Read text aloud without blocking the UI thread."""
    thread = threading.Thread(
        target=speak_text, args=(text,), name="sheetwright-speak", daemon=True
    )
    thread.start()
