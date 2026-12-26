"""UI-independent state for the Sheetwright desktop app."""

from __future__ import annotations

from pathlib import Path

from . import engine
from .errors import SheetwrightError


def suggested_exam_name(marks_path) -> str:
    """Offer a sensible default exam name from the marks file name."""
    stem = Path(marks_path).stem.replace("_", " ").replace("-", " ").strip()
    return " ".join(stem.split())


class DesktopState:
    """Hold the current workbook, marks file, preview, and last result."""

    def __init__(self) -> None:
        self.workbook_path: Path | None = None
        self.marks_path: Path | None = None
        self.sheet_name: str | None = None
        self.exam_name = ""
        self.inspection: dict | None = None
        self.changeset: dict | None = None
        self.history: list[dict] = []
        self.visible_sheets: list[str] = []
        self.last_result: dict | None = None

    @property
    def has_open_preview(self) -> bool:
        return self.changeset is not None

    @property
    def can_undo(self) -> bool:
        return bool(self.workbook_path and self.history and not self.has_open_preview)

    def _refuse_while_preview_open(self, action: str) -> None:
        if self.has_open_preview:
            raise SheetwrightError(
                f"A preview is already open. Save or discard it before you {action}."
            )

    def choose_workbook(self, path, sheet_name: str | None = None) -> dict:
        """Inspect a chosen workbook, keeping its visible sheet list for sheet choice."""
        self._refuse_while_preview_open("change the workbook")
        path = Path(path)
        sheets = engine.list_visible_sheets(path)
        try:
            inspection = engine.inspect_workbook(path, sheet_name)
        except SheetwrightError:
            self.workbook_path = path
            self.visible_sheets = sheets
            self.sheet_name = None
            self.inspection = None
            self.history = []
            self.changeset = None
            self.last_result = None
            raise
        self.workbook_path = path
        self.visible_sheets = sheets
        self.sheet_name = inspection["sheet"]
        self.inspection = inspection
        self.history = engine.list_history(path)
        self.changeset = None
        self.last_result = None
        return inspection

    def choose_marks(self, path) -> str:
        """Remember a marks file and return the current or suggested exam name."""
        self._refuse_while_preview_open("change the marks file")
        path = Path(path)
        self.marks_path = path
        self.changeset = None
        self.last_result = None
        if not self.exam_name.strip():
            self.exam_name = suggested_exam_name(path)
        return self.exam_name

    def classify(self, path) -> dict:
        """Work out what a chosen file is, using the open workbook for Excel marks."""
        self._refuse_while_preview_open("add another file")
        info = engine.classify_input(path)
        if (
            info["kind"] == "gradebook"
            and info.get("single_exam_sheet")
            and self.workbook_path is not None
            and Path(info["path"]).resolve() != self.workbook_path.resolve()
        ):
            info = {
                **info,
                "kind": "marks",
                "message": f"{info['name']} looks like a marks sheet for one exam.",
            }
        return info

    def create_gradebook(self, roster_path, out_path) -> dict:
        """Create a new gradebook from a roster and open it."""
        self._refuse_while_preview_open("create a new gradebook")
        result = engine.init_gradebook(roster_path, out_path)
        self.choose_workbook(result["path"])
        self.last_result = {"kind": "created", **result}
        return result

    def _refresh_after_change(self) -> None:
        if self.workbook_path is None:
            return
        self.visible_sheets = engine.list_visible_sheets(self.workbook_path)
        self.inspection = engine.inspect_workbook(self.workbook_path, self.sheet_name)
        self.sheet_name = self.inspection["sheet"]
        self.history = engine.list_history(self.workbook_path)

    def prepare_preview(self, exam_name: str | None = None) -> dict:
        """Stage the exam change and return its plain-English changeset."""
        if self.workbook_path is None or self.inspection is None:
            raise SheetwrightError("Choose a gradebook first.")
        if self.marks_path is None:
            raise SheetwrightError("Choose a marks file first.")
        self._refuse_while_preview_open("prepare another preview")
        if exam_name is not None:
            self.exam_name = exam_name
        self.exam_name = self.exam_name.strip()
        if not self.exam_name:
            raise SheetwrightError("Enter an exam name, for example Exam 2.")
        changeset = engine.stage_exam(
            self.workbook_path,
            self.exam_name,
            self.marks_path,
            self.sheet_name,
        )
        self.changeset = changeset
        self.last_result = None
        return changeset

    def prepare_roster_preview(self, roster_path) -> dict:
        """Stage adding/renaming students from a roster for the open gradebook."""
        if self.workbook_path is None or self.inspection is None:
            raise SheetwrightError("Choose a gradebook and its sheet first.")
        self._refuse_while_preview_open("prepare another preview")
        changeset = engine.stage_roster_update(self.workbook_path, roster_path, self.sheet_name)
        self.changeset = changeset
        self.last_result = None
        return changeset

    def edit_mark(self, student_id, value) -> dict:
        """Change, add, or clear one mark in the open preview."""
        if self.workbook_path is None or self.changeset is None:
            raise SheetwrightError("There is no preview to edit. Click Preview changes first.")
        updated = engine.edit_staged_mark(
            self.workbook_path, self.changeset["staging_id"], student_id, value
        )
        self.changeset = updated
        self.last_result = None
        return updated

    def approve(self) -> dict:
        """Save the open preview and refresh inspection and history."""
        if self.workbook_path is None:
            raise SheetwrightError("Choose a gradebook first.")
        if self.changeset is None:
            raise SheetwrightError("There is no preview to save. Click Preview changes first.")
        result = engine.approve_staging(self.workbook_path, self.changeset["staging_id"])
        self.changeset = None
        self.last_result = {"kind": "saved", **result}
        self._refresh_after_change()
        return result

    def discard(self) -> dict:
        """Remove the staged working copy without touching the original."""
        if self.workbook_path is None or self.changeset is None:
            raise SheetwrightError("There is no preview to discard.")
        result = engine.discard_staging(self.workbook_path, self.changeset["staging_id"])
        self.changeset = None
        self.last_result = {"kind": "discarded", **result}
        return result

    def undo(self) -> dict:
        """Restore the previous saved version and refresh inspection and history."""
        if self.workbook_path is None:
            raise SheetwrightError("Choose a gradebook first.")
        self._refuse_while_preview_open("undo a saved version")
        result = engine.undo_last(self.workbook_path)
        self.last_result = {"kind": "undone", **result}
        self._refresh_after_change()
        return result

    def restore(self, checkpoint_name: str) -> dict:
        """Restore a chosen saved version and refresh inspection and history."""
        if self.workbook_path is None:
            raise SheetwrightError("Choose a gradebook first.")
        self._refuse_while_preview_open("restore a saved version")
        result = engine.restore_checkpoint(self.workbook_path, checkpoint_name)
        self.last_result = {"kind": "restored", **result}
        self._refresh_after_change()
        return result
