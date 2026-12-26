"""Local Tkinter desktop shell for the Sheetwright core loop."""

from __future__ import annotations

import os
import queue
import sys
import tempfile
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from . import voice
from .desktop import DesktopState
from .errors import ConflictError, SheetwrightError

try:  # Optional drag-and-drop support; the app still works with file pickers.
    from tkinterdnd2 import DND_FILES, TkinterDnD
except Exception:  # noqa: BLE001
    DND_FILES = None
    TkinterDnD = None

PAPER = "#F4F1EA"
CARD = "#FFFDF8"
HEADER = "#173F33"
ACCENT = "#1E5B48"
ACCENT_HOVER = "#174637"
INK = "#22302B"
MUTED = "#5E6B64"
BORDER = "#D8D3C8"
ERROR = "#9B2C2C"
AMBER = "#8A5A14"


def _enable_dpi_awareness() -> None:
    """Keep the window crisp and correctly sized on scaled Windows displays."""
    if sys.platform != "win32":
        return
    try:
        import ctypes

        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:  # noqa: BLE001
            ctypes.windll.user32.SetProcessDPIAware()
    except Exception:  # noqa: BLE001
        pass


def _create_root():
    _enable_dpi_awareness()
    if TkinterDnD is not None:
        try:
            return TkinterDnD.Tk()
        except Exception:  # noqa: BLE001
            pass
    return tk.Tk()


def _format_names(names: list[str], limit: int = 6) -> str:
    if len(names) <= limit:
        return ", ".join(names)
    return f"{', '.join(names[:limit])}, and {len(names) - limit} more"


def _format_saved_at(value: str) -> str:
    try:
        moment = datetime.fromisoformat(value)
    except (TypeError, ValueError):
        return str(value or "")
    return moment.strftime("%d %b %Y, %H:%M")


class VoiceEntryWindow:
    """Local microphone entry dialog backed by the pure-Python voice draft."""

    def __init__(self, root, students, exam_name, on_use, on_close) -> None:
        self.root = root
        self.on_use = on_use
        self.on_close = on_close
        self.draft = voice.VoiceDraft(students)
        self.exam_var = tk.StringVar(value=exam_name or "Exam")
        self._events: queue.Queue = queue.Queue()
        self._listener: voice.SpeechListener | None = None
        self._listening = False
        self._closing = False
        self._unavailable = voice.voice_unavailable_reason()

        self.window = tk.Toplevel(root)
        self.window.title("Sheetwright — Voice entry")
        self.window.configure(bg=PAPER)
        self.window.transient(root)
        self.window.minsize(620, 440)
        self.window.geometry("720x520")
        self._build()
        self._refresh_rows()
        self._poll_id = self.window.after(80, self._poll_events)
        self.window.protocol("WM_DELETE_WINDOW", self.close)
        self.window.update_idletasks()
        x = root.winfo_rootx() + max(0, (root.winfo_width() - 720) // 2)
        y = root.winfo_rooty() + max(0, (root.winfo_height() - 520) // 2)
        self.window.geometry(f"720x520+{x}+{y}")

    def _build(self) -> None:
        header = tk.Frame(self.window, bg=HEADER, padx=20, pady=12)
        header.pack(fill="x")
        ttk.Label(header, text="Voice entry", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text="Local only — uses Windows' built-in speech recognition",
            style="Tagline.TLabel",
        ).pack(anchor="w", pady=(1, 0))

        body = tk.Frame(self.window, bg=PAPER, padx=18, pady=14)
        body.pack(fill="both", expand=True)
        card = tk.Frame(
            body, bg=CARD, padx=14, pady=12, highlightbackground=BORDER, highlightthickness=1
        )
        card.pack(fill="both", expand=True)

        ttk.Label(
            card,
            text=(
                "Press Start listening and say a student name and mark, like “Alice 88” "
                "or “Ben 79”. Say “undo” to remove the last entry, or “read back” to hear "
                "the count and total."
            ),
            style="Body.TLabel",
            wraplength=640,
            justify="left",
        ).pack(anchor="w")

        exam_row = tk.Frame(card, bg=CARD)
        exam_row.pack(fill="x", pady=(8, 0))
        ttk.Label(exam_row, text="Exam name", style="Meta.TLabel").pack(side="left")
        self.exam_entry = ttk.Entry(
            exam_row, textvariable=self.exam_var, width=24, font=("Segoe UI", 10)
        )
        self.exam_entry.pack(side="left", padx=(10, 0))

        self.status_label = tk.Label(
            card,
            text="",
            bg=CARD,
            fg=INK,
            font=("Segoe UI", 10),
            anchor="w",
            justify="left",
            wraplength=640,
        )
        self.status_label.pack(fill="x", pady=(10, 4))
        if self._unavailable:
            self._set_status(self._unavailable, "error")
        else:
            self._set_status(
                "Ready. Rows fill in as phrases are recognized; unknown names and marks "
                "are refused.",
                "info",
            )

        tree_frame = tk.Frame(card, bg=CARD)
        tree_frame.pack(fill="both", expand=True, pady=(6, 0))
        self.tree = ttk.Treeview(
            tree_frame,
            columns=("student", "mark", "state"),
            show="headings",
            height=7,
            selectmode="none",
        )
        self.tree.heading("student", text="Student", anchor="w")
        self.tree.heading("mark", text="Spoken mark", anchor="center")
        self.tree.heading("state", text="Status", anchor="center")
        self.tree.column("student", width=360, anchor="w", stretch=True)
        self.tree.column("mark", width=130, anchor="center", stretch=False)
        self.tree.column("state", width=110, anchor="center", stretch=False)
        scroll = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        buttons = tk.Frame(card, bg=CARD)
        buttons.pack(fill="x", pady=(10, 0))
        self.listen_button = ttk.Button(
            buttons,
            text="Start listening",
            style="Primary.TButton",
            command=self._toggle_listening,
            state="disabled" if self._unavailable else "normal",
        )
        self.listen_button.pack(side="left")
        self.undo_button = ttk.Button(
            buttons,
            text="Undo last",
            style="Secondary.TButton",
            command=self._undo_clicked,
        )
        self.undo_button.pack(side="left", padx=(8, 0))
        self.readback_button = ttk.Button(
            buttons,
            text="Read back",
            style="Secondary.TButton",
            command=self._readback_clicked,
        )
        self.readback_button.pack(side="left", padx=(6, 0))
        self.use_button = ttk.Button(
            buttons,
            text="Use these marks",
            style="Primary.TButton",
            command=self._use_clicked,
            state="disabled",
        )
        self.use_button.pack(side="right")
        self.close_button = ttk.Button(
            buttons,
            text="Close",
            style="Secondary.TButton",
            command=self.close,
        )
        self.close_button.pack(side="right", padx=(0, 6))

        ttk.Label(
            card,
            text=(
                "Speech recognition runs on this PC with Windows System.Speech. "
                "Nothing is sent online. You can still choose a marks file if voice "
                "is unavailable."
            ),
            style="Meta.TLabel",
            wraplength=640,
            justify="left",
        ).pack(anchor="w", pady=(8, 0))

    def _set_status(self, text: str, kind: str = "info") -> None:
        palettes = {"info": INK, "success": ACCENT, "error": ERROR}
        self.status_label.configure(text=text, fg=palettes.get(kind, INK))

    def _refresh_rows(self) -> None:
        self.tree.delete(*self.tree.get_children())
        for index, row in enumerate(self.draft.rows()):
            mark = "" if row["mark"] is None else str(row["mark"])
            status = {"added": "filled", "updated": "changed"}.get(row["status"], "")
            self.tree.insert(
                "",
                "end",
                iid=f"row-{index}",
                values=(row["student_name"], mark if mark else "—", status),
            )
        self.use_button.configure(state="normal" if self.draft.count else "disabled")
        self.undo_button.configure(state="normal" if self.draft.history else "disabled")

    def _queue_event(self, kind: str, payload=None) -> None:
        self._events.put((kind, payload))

    def _poll_events(self) -> None:
        if self._closing:
            return
        try:
            while True:
                kind, payload = self._events.get_nowait()
                self._dispatch_event(kind, payload)
        except queue.Empty:
            pass
        if not self._closing:
            self._poll_id = self.window.after(80, self._poll_events)

    def _dispatch_event(self, kind: str, payload) -> None:
        if kind == "ready":
            if self._listening:
                self.listen_button.configure(text="Stop listening", state="normal")
                self._set_status(
                    "Listening. Say a student name and mark, like “Alice 88”.",
                    "success",
                )
        elif kind == "text":
            if self._listening and not self._closing:
                self._handle_phrase(payload)
        elif kind == "error":
            self._listening = False
            self.listen_button.configure(
                text="Start listening",
                state="disabled" if self._unavailable else "normal",
            )
            self._set_status(str(payload), "error")
        elif kind == "stopped":
            if self._listening:
                self._listening = False
                self.listen_button.configure(text="Start listening", state="normal")
                self._set_status("Stopped listening.", "info")

    def _toggle_listening(self) -> None:
        if self._listening:
            if self._listener is not None:
                self._listener.stop()
            self._listening = False
            self.listen_button.configure(text="Start listening", state="normal")
            self._set_status("Stopped listening.", "info")
            return
        if self._unavailable:
            self._set_status(self._unavailable, "error")
            return
        self._listening = True
        self.listen_button.configure(text="Starting microphone…", state="disabled")
        self._set_status("Starting Windows speech recognition…", "info")
        self._listener = voice.SpeechListener(
            on_text=lambda text: self._queue_event("text", text),
            on_error=lambda message: self._queue_event("error", message),
            on_ready=lambda: self._queue_event("ready"),
            on_stopped=lambda: self._queue_event("stopped"),
        )
        self._listener.start()

    def _handle_phrase(self, text: str) -> dict:
        result = self.draft.apply_transcript(text)
        self._refresh_rows()
        if result["status"] == "rejected":
            self._set_status(f"Heard “{text}”: {result['message']}", "error")
        elif result.get("action") == "read_back":
            self._set_status(f"Read back: {result['message']}", "info")
        else:
            self._set_status(f"Heard “{text}”: {result['message']}", "success")
        if result.get("action") == "read_back" and result.get("speak_text"):
            voice.speak_async(result["speak_text"])
        return result

    def _undo_clicked(self) -> None:
        self._handle_phrase("undo")

    def _readback_clicked(self) -> None:
        self._handle_phrase("read back")

    def _use_clicked(self) -> None:
        exam_name = " ".join(self.exam_var.get().split())
        if not exam_name:
            self._set_status("Enter an exam name before using these spoken marks.", "error")
            return
        if self.draft.count == 0:
            self._set_status(
                "No spoken marks to use yet. Say a student name and mark first.", "error"
            )
            return
        fd, name = tempfile.mkstemp(prefix="sheetwright-voice-", suffix=".csv")
        os.close(fd)
        path = Path(name)
        try:
            self.draft.export_csv(path)
        except (SheetwrightError, OSError) as exc:
            try:
                path.unlink(missing_ok=True)
            except OSError:
                pass
            self._set_status(str(exc), "error")
            return
        count = self.draft.count
        self.close()
        self.on_use(path, exam_name, count)

    def close(self) -> None:
        if self._closing:
            return
        self._closing = True
        if self._listener is not None:
            self._listener.stop()
        try:
            self.window.after_cancel(self._poll_id)
        except (tk.TclError, ValueError):
            pass
        try:
            self.window.destroy()
        except tk.TclError:
            pass
        self.on_close()


class SheetwrightApp:
    def __init__(self, root) -> None:
        self.root = root
        self.state = DesktopState()
        self.dnd_enabled = TkinterDnD is not None and isinstance(root, TkinterDnD.Tk)
        self.exam_var = tk.StringVar(value="")
        self.sheet_var = tk.StringVar(value="")
        self.mark_var = tk.StringVar(value="")
        self._history_window = None
        self._voice_window: VoiceEntryWindow | None = None
        self._preview_rows: dict[str, dict] = {}
        self._preview_values: dict[str, object] = {}
        self._selected_preview_student: str | None = None
        self._build_styles()
        self._build_layout()
        self._enable_drop()
        self.exam_var.trace_add("write", self._exam_changed)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self._refresh_all()

    # ---------- styling ----------

    def _build_styles(self) -> None:
        self.root.configure(bg=PAPER)
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure(
            "Title.TLabel", background=HEADER, foreground="#FFFFFF", font=("Georgia", 19, "bold")
        )
        style.configure(
            "Tagline.TLabel", background=HEADER, foreground="#D7E4DC", font=("Segoe UI", 9)
        )
        style.configure(
            "Local.TLabel", background=HEADER, foreground="#B8CEC3", font=("Segoe UI", 8)
        )
        style.configure(
            "CardTitle.TLabel", background=CARD, foreground=INK, font=("Segoe UI", 10, "bold")
        )
        style.configure("Body.TLabel", background=CARD, foreground=MUTED, font=("Segoe UI", 9))
        style.configure("Path.TLabel", background=CARD, foreground=INK, font=("Segoe UI", 9))
        style.configure("Meta.TLabel", background=CARD, foreground=MUTED, font=("Segoe UI", 8))
        style.configure("Hint.TLabel", background=CARD, foreground=AMBER, font=("Segoe UI", 8))
        style.configure(
            "Summary.TLabel", background=CARD, foreground=INK, font=("Georgia", 13, "bold")
        )
        style.configure(
            "Success.TLabel", background=CARD, foreground=ACCENT, font=("Georgia", 12, "bold")
        )
        style.configure("Footer.TLabel", background=PAPER, foreground=MUTED, font=("Segoe UI", 8))
        style.configure(
            "TCombobox",
            fieldbackground="#FFFFFF",
            background="#EFECE4",
            foreground=INK,
            arrowcolor=INK,
            bordercolor=BORDER,
        )
        style.configure(
            "TEntry",
            fieldbackground="#FFFFFF",
            foreground=INK,
            bordercolor=BORDER,
            lightcolor=BORDER,
            darkcolor=BORDER,
            padding=4,
        )
        style.configure(
            "Primary.TButton",
            background=ACCENT,
            foreground="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            padding=(12, 7),
            borderwidth=0,
            focuscolor=ACCENT,
        )
        style.map(
            "Primary.TButton",
            background=[("active", ACCENT_HOVER), ("disabled", "#C8D2CC")],
            foreground=[("disabled", "#F0F3F1")],
        )
        style.configure(
            "Secondary.TButton",
            background="#EFECE4",
            foreground=INK,
            font=("Segoe UI", 9),
            padding=(10, 7),
            borderwidth=0,
            focuscolor="#EFECE4",
        )
        style.map(
            "Secondary.TButton",
            background=[("active", "#E4DFD3"), ("disabled", "#F1EEE7")],
            foreground=[("disabled", "#A8B0AB")],
        )
        style.configure(
            "Treeview",
            background="#FFFFFF",
            fieldbackground="#FFFFFF",
            foreground=INK,
            font=("Segoe UI", 9),
            rowheight=22,
            bordercolor=BORDER,
            borderwidth=0,
        )
        style.configure(
            "Treeview.Heading",
            background="#EFECE4",
            foreground=MUTED,
            font=("Segoe UI", 8, "bold"),
            relief="flat",
            padding=(5, 4),
        )
        style.map("Treeview", background=[("selected", "#DCEBE3")], foreground=[("selected", INK)])

    def _card(self, parent) -> tk.Frame:
        return tk.Frame(
            parent, bg=CARD, padx=14, pady=10, highlightbackground=BORDER, highlightthickness=1
        )

    # ---------- layout ----------

    def _build_layout(self) -> None:
        header = tk.Frame(self.root, bg=HEADER, padx=24, pady=10)
        header.pack(fill="x")
        brand = tk.Frame(header, bg=HEADER)
        brand.pack(side="left", fill="x", expand=True)
        ttk.Label(brand, text="Sheetwright", style="Title.TLabel").pack(anchor="w")
        ttk.Label(brand, text="Anything written. One tidy sheet.", style="Tagline.TLabel").pack(
            anchor="w", pady=(1, 0)
        )
        ttk.Label(
            header, text="Local only · nothing leaves this laptop", style="Local.TLabel"
        ).pack(side="right", anchor="s")

        footer = tk.Frame(self.root, bg=PAPER, padx=20)
        footer.pack(side="bottom", fill="x", pady=(0, 8))
        ttk.Label(
            footer,
            text="Original workbook stays untouched until you save.",
            style="Footer.TLabel",
        ).pack(side="left")
        self.history_button = ttk.Button(
            footer,
            text="History…",
            style="Secondary.TButton",
            command=self._open_history,
        )
        self.history_button.pack(side="right")
        self.history_label = ttk.Label(footer, text="No saved versions yet.", style="Footer.TLabel")
        self.history_label.pack(side="right", padx=(0, 10))

        body = tk.Frame(self.root, bg=PAPER, padx=20, pady=12)
        body.pack(fill="both", expand=True)

        self.drop_card = self._card(body)
        self.drop_card.pack(fill="x", pady=(0, 10))
        self._build_drop_card()

        top = tk.Frame(body, bg=PAPER)
        top.pack(fill="x")
        top.grid_columnconfigure(0, weight=1, uniform="top")
        top.grid_columnconfigure(1, weight=1, uniform="top")

        self.workbook_card = self._card(top)
        self.workbook_card.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        self.marks_card = self._card(top)
        self.marks_card.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        self._build_workbook_card()
        self._build_marks_card()

        self.review_card = self._card(body)
        self.review_card.pack(fill="both", expand=True, pady=(10, 0))
        self._build_review_card()

    def _build_drop_card(self) -> None:
        card = self.drop_card
        ttk.Label(card, text="1 · Drop anything", style="CardTitle.TLabel").pack(anchor="w")
        hint = (
            "Drop a gradebook (.xlsx), a marks file, or a class roster "
            "(.csv, .xlsx, .docx, .pdf) here — Sheetwright works out what it is."
            if self.dnd_enabled
            else "Choose a gradebook (.xlsx), a marks file, or a class roster "
            "(.csv, .xlsx, .docx, .pdf) — Sheetwright works out what it is."
        )
        self.drop_hint = ttk.Label(
            card, text=hint, style="Body.TLabel", wraplength=900, justify="left"
        )
        self.drop_hint.pack(anchor="w", pady=(2, 0))
        actions = tk.Frame(card, bg=CARD)
        actions.pack(fill="x", pady=(6, 0))
        self.choose_any_button = ttk.Button(
            actions,
            text="Choose any file…",
            style="Primary.TButton",
            command=self._choose_any,
        )
        self.choose_any_button.pack(side="left")
        ttk.Label(
            actions,
            text="Class roster? Updates the open gradebook, or creates a new one when "
            "none is open.",
            style="Meta.TLabel",
        ).pack(side="left", padx=(12, 0))
        self.intake_status_label = ttk.Label(
            card, text="", style="Meta.TLabel", wraplength=900, justify="left"
        )
        self.intake_status_label.pack(anchor="w", pady=(6, 0))

    def _build_workbook_card(self) -> None:
        card = self.workbook_card
        ttk.Label(card, text="2 · Gradebook", style="CardTitle.TLabel").pack(anchor="w")
        hint = (
            "Drop an .xlsx gradebook here, or choose one."
            if self.dnd_enabled
            else "Choose the Excel gradebook to update."
        )
        self.workbook_hint = ttk.Label(
            card, text=hint, style="Body.TLabel", wraplength=360, justify="left"
        )
        self.workbook_hint.pack(anchor="w", pady=(1, 6))
        self.workbook_path_label = ttk.Label(
            card,
            text="No workbook chosen yet.",
            style="Path.TLabel",
            wraplength=380,
            justify="left",
        )
        self.workbook_path_label.pack(anchor="w")
        workbook_actions = tk.Frame(card, bg=CARD)
        workbook_actions.pack(anchor="w", pady=(6, 0))
        self.choose_workbook_button = ttk.Button(
            workbook_actions,
            text="Choose workbook…",
            style="Secondary.TButton",
            command=self._choose_workbook,
        )
        self.choose_workbook_button.pack(side="left")
        self.new_roster_button = ttk.Button(
            workbook_actions,
            text="New from roster…",
            style="Secondary.TButton",
            command=self._choose_roster,
        )
        self.new_roster_button.pack(side="left", padx=(8, 0))
        sheet_row = tk.Frame(card, bg=CARD)
        sheet_row.pack(fill="x", pady=(8, 0))
        ttk.Label(sheet_row, text="Sheet", style="Meta.TLabel").pack(side="left")
        self.sheet_combo = ttk.Combobox(
            sheet_row,
            textvariable=self.sheet_var,
            state="disabled",
            font=("Segoe UI", 9),
            width=24,
        )
        self.sheet_combo.pack(side="left", padx=(10, 0), fill="x", expand=True)
        self.sheet_combo.bind("<<ComboboxSelected>>", self._sheet_selected)
        self.inspect_label = ttk.Label(
            card, text="", style="Meta.TLabel", wraplength=380, justify="left"
        )
        self.inspect_label.pack(anchor="w", pady=(8, 0))

    def _build_marks_card(self) -> None:
        card = self.marks_card
        ttk.Label(card, text="3 · Marks & exam", style="CardTitle.TLabel").pack(anchor="w")
        hint = (
            "Drop a CSV, .xlsx, .docx, or .pdf file here, choose one, or use voice entry."
            if self.dnd_enabled
            else "Choose the marks CSV, Excel, Word, or PDF file, or use voice entry."
        )
        self.marks_hint = ttk.Label(
            card, text=hint, style="Body.TLabel", wraplength=360, justify="left"
        )
        self.marks_hint.pack(anchor="w", pady=(1, 6))
        self.marks_path_label = ttk.Label(
            card,
            text="No marks file chosen yet.",
            style="Path.TLabel",
            wraplength=380,
            justify="left",
        )
        self.marks_path_label.pack(anchor="w")
        marks_actions = tk.Frame(card, bg=CARD)
        marks_actions.pack(anchor="w", pady=(6, 0))
        self.choose_marks_button = ttk.Button(
            marks_actions,
            text="Choose marks file…",
            style="Secondary.TButton",
            command=self._choose_marks,
        )
        self.choose_marks_button.pack(side="left")
        self.voice_button = ttk.Button(
            marks_actions,
            text="Voice entry…",
            style="Secondary.TButton",
            command=self._open_voice_entry,
        )
        self.voice_button.pack(side="left", padx=(8, 0))
        exam_row = tk.Frame(card, bg=CARD)
        exam_row.pack(fill="x", pady=(8, 0))
        ttk.Label(exam_row, text="Exam name", style="Meta.TLabel").pack(anchor="w")
        self.exam_entry = ttk.Entry(exam_row, textvariable=self.exam_var, font=("Segoe UI", 10))
        self.exam_entry.pack(fill="x", pady=(2, 0))
        self.preview_button = ttk.Button(
            card,
            text="Preview changes",
            style="Primary.TButton",
            command=self._on_preview,
        )
        self.preview_button.pack(fill="x", pady=(10, 0))

    def _build_review_card(self) -> None:
        card = self.review_card
        ttk.Label(card, text="4 · Review & save", style="CardTitle.TLabel").pack(anchor="w")
        self.notice_label = tk.Label(
            card,
            text="",
            bg=CARD,
            fg=ERROR,
            font=("Segoe UI", 9),
            anchor="w",
            justify="left",
            wraplength=840,
            padx=8,
            pady=6,
        )
        actions = tk.Frame(card, bg=CARD)
        actions.pack(side="bottom", fill="x", pady=(10, 0))
        self.approve_button = ttk.Button(
            actions,
            text="Looks good — save now",
            style="Primary.TButton",
            command=self._on_approve,
        )
        self.approve_button.pack(side="left")
        self.discard_button = ttk.Button(
            actions,
            text="Discard preview",
            style="Secondary.TButton",
            command=self._on_discard,
        )
        self.discard_button.pack(side="left", padx=(10, 0))
        self.undo_button = ttk.Button(
            actions,
            text="Undo last change",
            style="Secondary.TButton",
            command=self._on_undo,
        )
        self.undo_button.pack(side="right")

        self.review_content = tk.Frame(card, bg=CARD)
        self.review_content.pack(fill="both", expand=True)
        self.review_content.grid_columnconfigure(0, weight=1)
        self.review_content.grid_rowconfigure(2, weight=1)

        self.summary_label = ttk.Label(
            self.review_content,
            text="Nothing staged yet.",
            style="Summary.TLabel",
            wraplength=840,
            justify="left",
        )
        self.summary_label.grid(row=0, column=0, sticky="w", pady=(6, 0))
        self.detail_label = ttk.Label(
            self.review_content,
            text="Drop or choose a gradebook and marks file, then click Preview changes.",
            style="Body.TLabel",
            wraplength=840,
            justify="left",
        )
        self.detail_label.grid(row=1, column=0, sticky="w", pady=(3, 0))

        self.marks_frame = tk.Frame(self.review_content, bg=CARD)
        edit_bar = tk.Frame(self.marks_frame, bg=CARD)
        edit_bar.pack(side="bottom", fill="x", pady=(6, 0))
        ttk.Label(edit_bar, text="Edit mark", style="Meta.TLabel").pack(side="left")
        self.edit_student_label = ttk.Label(
            edit_bar, text="Select a student row", style="Path.TLabel"
        )
        self.edit_student_label.pack(side="left", padx=(8, 8))
        self.mark_entry = ttk.Entry(
            edit_bar,
            textvariable=self.mark_var,
            width=9,
            font=("Segoe UI", 10),
            state="disabled",
        )
        self.mark_entry.pack(side="left")
        self.mark_entry.bind("<Return>", lambda _event: self._on_save_mark())
        self.save_mark_button = ttk.Button(
            edit_bar,
            text="Save mark",
            style="Secondary.TButton",
            command=self._on_save_mark,
            state="disabled",
        )
        self.save_mark_button.pack(side="left", padx=(8, 0))
        self.clear_mark_button = ttk.Button(
            edit_bar,
            text="Clear mark",
            style="Secondary.TButton",
            command=self._on_clear_mark,
            state="disabled",
        )
        self.clear_mark_button.pack(side="left", padx=(6, 0))
        ttk.Label(
            edit_bar,
            text="Select any student to correct, add, or clear a mark before saving.",
            style="Meta.TLabel",
        ).pack(side="left", padx=(10, 0))
        self.marks_tree = ttk.Treeview(
            self.marks_frame,
            columns=("student", "before", "mark", "cell"),
            show="headings",
            height=5,
            selectmode="browse",
        )
        self.marks_tree.heading("student", text="Student", anchor="w")
        self.marks_tree.heading("before", text="Before", anchor="center")
        self.marks_tree.heading("mark", text="Mark now", anchor="center")
        self.marks_tree.heading("cell", text="Cell", anchor="center")
        self.marks_tree.column("student", width=320, anchor="w", stretch=True)
        self.marks_tree.column("before", width=80, anchor="center", stretch=False)
        self.marks_tree.column("mark", width=140, anchor="center", stretch=False)
        self.marks_tree.column("cell", width=70, anchor="center", stretch=False)
        scroll = ttk.Scrollbar(self.marks_frame, orient="vertical", command=self.marks_tree.yview)
        self.marks_tree.configure(yscrollcommand=scroll.set)
        self.marks_tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.marks_tree.bind("<<TreeviewSelect>>", self._preview_row_selected)
        self.marks_frame.grid(row=2, column=0, sticky="nsew", pady=(6, 0))
        self.marks_frame.grid_remove()

        self.notes_label = ttk.Label(
            self.review_content, text="", style="Hint.TLabel", wraplength=840, justify="left"
        )
        self.notes_label.grid(row=3, column=0, sticky="w", pady=(6, 0))
        self.notes_label.grid_remove()
        self.working_label = ttk.Label(
            self.review_content, text="", style="Meta.TLabel", wraplength=840, justify="left"
        )
        self.working_label.grid(row=4, column=0, sticky="w", pady=(6, 0))
        self.working_label.grid_remove()

    def _enable_drop(self) -> None:
        if not self.dnd_enabled or DND_FILES is None:
            return
        targets = (
            self.drop_card,
            self.drop_hint,
            self.intake_status_label,
            self.workbook_card,
            self.workbook_hint,
            self.workbook_path_label,
            self.marks_card,
            self.marks_hint,
            self.marks_path_label,
        )
        for widget in targets:
            try:
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>", self._on_any_drop)
            except Exception:  # noqa: BLE001
                pass

    # ---------- actions ----------

    def _choose_any(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose any file",
            filetypes=[
                ("Supported files", "*.csv *.xlsx *.docx *.pdf"),
                ("Excel workbooks", "*.xlsx"),
                ("CSV", "*.csv"),
                ("Word documents", "*.docx"),
                ("PDF documents", "*.pdf"),
                ("All files", "*.*"),
            ],
        )
        if path:
            self._handle_any_file(path)

    def _choose_workbook(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose gradebook",
            filetypes=[("Excel workbooks", "*.xlsx"), ("All files", "*.*")],
        )
        if path:
            self._load_workbook(path)

    def _choose_roster(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose class roster for a new gradebook",
            filetypes=[
                ("Class roster files", "*.csv *.xlsx *.docx"),
                ("CSV", "*.csv"),
                ("Excel workbooks", "*.xlsx"),
                ("Word documents", "*.docx"),
                ("All files", "*.*"),
            ],
        )
        if not path:
            return
        try:
            info = self.state.classify(path)
        except SheetwrightError as exc:
            self._set_notice(str(exc), "error")
            self._refresh_all()
            return
        if info["kind"] != "roster":
            self._set_notice(
                f"“{info['name']}” does not look like a class roster. Choose a roster "
                "with a Student/Name column, or drop your file anywhere to let Sheetwright "
                "work out what it is.",
                "error",
            )
            self._refresh_all()
            return
        self._prompt_create_gradebook(info)

    def _handle_any_file(self, path) -> dict | None:
        try:
            info = self.state.classify(path)
        except SheetwrightError as exc:
            self._set_notice(str(exc), "error")
            self._refresh_all()
            return None
        kind = info["kind"]
        if kind == "gradebook":
            self._load_workbook(info["path"])
        elif kind == "roster":
            if self.state.workbook_path is not None:
                try:
                    self.state.prepare_roster_preview(info["path"])
                except SheetwrightError as exc:
                    self._set_notice(str(exc), "error")
                    self._refresh_all()
                    return info
                self._set_notice("")
                self._refresh_all()
            else:
                self._prompt_create_gradebook(info)
        else:
            try:
                exam_name = self.state.choose_marks(info["path"])
            except SheetwrightError as exc:
                self._set_notice(str(exc), "error")
                self._refresh_all()
                return info
            self.exam_var.set(exam_name)
            if self.state.workbook_path is None:
                self._set_notice(
                    f"“{info['name']}” looks like a marks file. Choose or drop a gradebook "
                    "or class roster next, then click Preview changes.",
                    "info",
                )
            else:
                self._set_notice(
                    f"Loaded marks from “{info['name']}”. Click Preview changes to check them.",
                    "info",
                )
            self._refresh_all()
        return info

    def _prompt_create_gradebook(self, info: dict) -> dict | None:
        roster_path = Path(info["path"])
        out = filedialog.asksaveasfilename(
            title="Save new gradebook",
            initialdir=str(roster_path.parent),
            initialfile="Gradebook.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel workbooks", "*.xlsx")],
        )
        if not out:
            self._set_notice(
                "Class roster recognized, but no gradebook was created. Choose the roster "
                "again when you are ready.",
                "info",
            )
            self._refresh_all()
            return None
        try:
            result = self.state.create_gradebook(roster_path, out)
        except SheetwrightError as exc:
            self._set_notice(str(exc), "error")
            self._refresh_all()
            return None
        self._set_notice("")
        self._refresh_all()
        return result

    def _load_workbook(self, path, sheet_name: str | None = None) -> None:
        try:
            self.state.choose_workbook(path, sheet_name)
        except SheetwrightError as exc:
            message = str(exc)
            if self.state.inspection is None and "several sheets" in message:
                message = (
                    "More than one sheet in this workbook looks like a gradebook. "
                    "Choose the right one from the Sheet list."
                )
            self._set_notice(message, "error")
            self._refresh_all()
            return
        self._set_notice("")
        self._refresh_all()

    def _sheet_selected(self, _event=None) -> None:
        if self.state.workbook_path is None or not self.sheet_var.get():
            return
        self._load_workbook(self.state.workbook_path, self.sheet_var.get())

    def _choose_marks(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose marks file",
            filetypes=[
                ("Marks files", "*.csv *.xlsx *.docx *.pdf"),
                ("CSV", "*.csv"),
                ("Excel workbooks", "*.xlsx"),
                ("Word documents", "*.docx"),
                ("PDF documents", "*.pdf"),
                ("All files", "*.*"),
            ],
        )
        if path:
            self._load_marks(path)

    def _load_marks(self, path) -> None:
        try:
            exam_name = self.state.choose_marks(path)
        except SheetwrightError as exc:
            self._set_notice(str(exc), "error")
            self._refresh_all()
            return
        self.exam_var.set(exam_name)
        self._set_notice("")
        self._refresh_all()

    def _exam_changed(self, *_args) -> None:
        self.state.exam_name = self.exam_var.get()
        self._update_controls()

    def _open_voice_entry(self) -> None:
        if self.state.workbook_path is None or self.state.inspection is None:
            self._set_notice(
                "Choose a gradebook first, then use voice entry for its students.", "error"
            )
            self._refresh_all()
            return
        if self.state.has_open_preview:
            self._set_notice(
                "Save or discard the open preview before starting voice entry.", "error"
            )
            self._refresh_all()
            return
        if self._voice_window is not None:
            try:
                if self._voice_window.window.winfo_exists():
                    self._voice_window.window.lift()
                    self._voice_window.window.focus_force()
                    return
            except tk.TclError:
                pass
            self._voice_window = None
        exam_name = self.exam_var.get().strip() or "Exam"
        self._voice_window = VoiceEntryWindow(
            self.root,
            self.state.inspection["students"],
            exam_name,
            self._use_voice_marks,
            self._voice_closed,
        )

    def _voice_closed(self) -> None:
        self._voice_window = None

    def _use_voice_marks(self, path: Path, exam_name: str, count: int) -> None:
        try:
            self.exam_var.set(exam_name)
            self.state.exam_name = exam_name
            self.state.choose_marks(path)
        except SheetwrightError as exc:
            self._set_notice(str(exc), "error")
            self._refresh_all()
            return
        noun = "mark" if count == 1 else "marks"
        self._set_notice(
            f"Loaded {count} spoken {noun} from voice entry. Click Preview changes to review "
            "and save.",
            "info",
        )
        self._refresh_all()

    def _on_preview(self) -> None:
        try:
            self.state.prepare_preview(self.exam_var.get())
        except ConflictError as exc:
            self._set_notice(str(exc), "error")
            self._refresh_all()
            return
        except SheetwrightError as exc:
            self._set_notice(str(exc), "error")
            self._refresh_all()
            return
        self._set_notice("")
        self._refresh_all()

    def _on_approve(self) -> None:
        try:
            self.state.approve()
        except SheetwrightError as exc:
            self._set_notice(str(exc), "error")
            self._refresh_all()
            return
        self._set_notice("")
        self._refresh_all()

    def _on_discard(self) -> None:
        try:
            self.state.discard()
        except SheetwrightError as exc:
            self._set_notice(str(exc), "error")
            self._refresh_all()
            return
        self._set_notice("")
        self._refresh_all()

    def _on_undo(self) -> None:
        try:
            self.state.undo()
        except SheetwrightError as exc:
            self._set_notice(str(exc), "error")
            self._refresh_all()
            return
        self._set_notice("")
        self._refresh_all()

    def _open_history(self) -> None:
        if self.state.workbook_path is None or not self.state.history:
            return
        if self._history_window is not None:
            try:
                if self._history_window.winfo_exists():
                    self._history_window.lift()
                    self._history_window.focus_force()
                    return
            except tk.TclError:
                pass
            self._history_window = None

        window = tk.Toplevel(self.root)
        self._history_window = window
        window.title("Sheetwright — Saved versions")
        window.configure(bg=PAPER)
        window.transient(self.root)
        window.minsize(640, 360)
        window.geometry("780x430")

        header = tk.Frame(window, bg=HEADER, padx=20, pady=12)
        header.pack(fill="x")
        ttk.Label(header, text="Saved versions", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text=f"Earlier checkpoints kept for {self.state.workbook_path.name}",
            style="Tagline.TLabel",
        ).pack(anchor="w", pady=(1, 0))

        body = tk.Frame(window, bg=PAPER, padx=18, pady=14)
        body.pack(fill="both", expand=True)
        tk.Label(
            body,
            text="Restoring saves your current workbook as a new checkpoint first, "
            "so nothing is lost.",
            bg=PAPER,
            fg=MUTED,
            font=("Segoe UI", 9),
            anchor="w",
            justify="left",
            wraplength=720,
        ).pack(fill="x", pady=(0, 10))

        tree_frame = tk.Frame(body, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        tree_frame.pack(fill="both", expand=True)
        tree = ttk.Treeview(
            tree_frame,
            columns=("when", "what"),
            show="headings",
            selectmode="browse",
            height=8,
        )
        tree.heading("when", text="Saved", anchor="w")
        tree.heading("what", text="What this version is", anchor="w")
        tree.column("when", width=190, anchor="w", stretch=False)
        tree.column("what", width=520, anchor="w", stretch=True)
        scroll = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        for entry in reversed(self.state.history):
            tree.insert(
                "",
                "end",
                iid=entry["checkpoint"],
                values=(
                    _format_saved_at(entry.get("saved_at", "")),
                    entry.get("label", "Saved version"),
                ),
            )

        actions = tk.Frame(body, bg=PAPER)
        actions.pack(fill="x", pady=(12, 0))

        def close_window() -> None:
            try:
                window.grab_release()
            except tk.TclError:
                pass
            self._history_window = None
            window.destroy()

        def selected_checkpoint() -> str | None:
            selection = tree.selection()
            return selection[0] if selection else None

        def on_select(_event=None) -> None:
            restore_button.configure(state="normal" if selected_checkpoint() else "disabled")

        def restore_selected(_event=None) -> None:
            checkpoint_name = selected_checkpoint()
            if checkpoint_name is None:
                return
            when = tree.set(checkpoint_name, "when")
            what = tree.set(checkpoint_name, "what")
            confirmed = messagebox.askyesno(
                "Restore saved version",
                f"Restore “{what}” from {when}?\n\n"
                "Your current workbook will be saved as a new checkpoint first, "
                "so nothing is lost.",
                parent=window,
            )
            if not confirmed:
                return
            try:
                self.state.restore(checkpoint_name)
            except SheetwrightError as exc:
                messagebox.showerror("Could not restore saved version", str(exc), parent=window)
                return
            close_window()
            self._set_notice("")
            self._refresh_all()

        restore_button = ttk.Button(
            actions,
            text="Restore selected version",
            style="Primary.TButton",
            command=restore_selected,
            state="disabled",
        )
        restore_button.pack(side="left")
        ttk.Button(
            actions,
            text="Close",
            style="Secondary.TButton",
            command=close_window,
        ).pack(side="right")
        tree.bind("<<TreeviewSelect>>", on_select)
        tree.bind("<Double-1>", restore_selected)
        window.protocol("WM_DELETE_WINDOW", close_window)

        window.update_idletasks()
        x = self.root.winfo_rootx() + max(0, (self.root.winfo_width() - 780) // 2)
        y = self.root.winfo_rooty() + max(0, (self.root.winfo_height() - 430) // 2)
        window.geometry(f"780x430+{x}+{y}")
        try:
            window.grab_set()
        except tk.TclError:
            pass
        tree.focus_set()

    def _on_any_drop(self, event):
        paths = self._drop_paths(event)
        supported = {".csv", ".xlsx", ".docx", ".pdf"}
        usable = [path for path in paths if Path(path).suffix.lower() in supported]
        if not usable:
            self._set_notice(
                "Drop a .csv, .xlsx, .docx, or .pdf file — a gradebook, marks file, "
                "or class roster.",
                "error",
            )
            return None
        for path in usable:
            self._handle_any_file(path)
        return getattr(event, "action", None)

    def _drop_paths(self, event) -> list[str]:
        try:
            items = self.root.tk.splitlist(event.data)
        except tk.TclError:
            items = [str(event.data)]
        return [str(item) for item in items if str(item).strip()]

    def _on_close(self) -> None:
        if self._voice_window is not None:
            self._voice_window.close()
        if self.state.has_open_preview:
            if not messagebox.askyesno(
                "Sheetwright",
                "Discard the open preview? Your original workbook will not be changed.",
            ):
                return
            try:
                self.state.discard()
            except SheetwrightError:
                pass
        self.root.destroy()

    # ---------- rendering ----------

    def _set_notice(self, text: str, kind: str = "error") -> None:
        if not text:
            self.notice_label.pack_forget()
            return
        palettes = {
            "error": ("#FBEAE7", ERROR),
            "success": ("#E7F0EB", ACCENT),
            "info": ("#FDF6E7", AMBER),
        }
        background, foreground = palettes.get(kind, palettes["error"])
        self.notice_label.configure(text=text, bg=background, fg=foreground)
        self.notice_label.pack(fill="x", pady=(8, 0), before=self.review_content)

    def _refresh_all(self) -> None:
        self._refresh_intake()
        self._refresh_workbook()
        self._refresh_marks()
        self._refresh_review()
        self._update_controls()

    def _refresh_intake(self) -> None:
        workbook = self.state.workbook_path
        marks = self.state.marks_path
        if workbook is None and marks is None:
            text = "No file added yet. Drop or choose a gradebook, marks file, or class roster."
        elif workbook is None:
            text = f"Marks chosen: {marks.name}. Drop or choose a gradebook or class roster next."
        elif self.state.inspection is None:
            text = f"Gradebook chosen: {workbook.name}. Choose its sheet in 2 · Gradebook."
        elif self.state.changeset is not None:
            if self.state.changeset.get("kind") == "roster":
                text = f"Roster preview for {workbook.name}. Review and save or discard it below."
            else:
                text = (
                    f"Gradebook: {workbook.name} · Marks: {marks.name}. Review the preview below."
                )
        elif marks is None:
            text = (
                f"Gradebook ready: {workbook.name} "
                f"({self.state.inspection['student_count']} students). "
                "Drop or choose a marks file or updated class roster next."
            )
        else:
            text = (
                f"Gradebook: {workbook.name} · Marks: {marks.name}. "
                "Click Preview changes in 3 · Marks & exam."
            )
        self.intake_status_label.configure(text=text)

    def _refresh_workbook(self) -> None:
        path = self.state.workbook_path
        self.workbook_path_label.configure(
            text=str(path) if path is not None else "No workbook chosen yet."
        )
        sheets = self.state.visible_sheets
        self.sheet_combo.configure(values=sheets)
        inspection = self.state.inspection
        if inspection is not None:
            self.sheet_var.set(inspection["sheet"])
        elif not sheets:
            self.sheet_var.set("")
        names = []
        if inspection is not None:
            names = [student["name"] for student in inspection["students"]]
            layout = (
                "Sheetwright layout" if inspection["kind"] == "generated" else "existing layout"
            )
            exams = inspection["exam_columns"]
            exam_text = (
                ", ".join(f"{exam['name']} ({exam['column']})" for exam in exams)
                if exams
                else "none yet"
            )
            avg_col = inspection["average_column"] or "none"
            if inspection["id_column"]:
                visibility = "hidden" if inspection.get("id_hidden") else "visible"
                id_text = f"{inspection['id_column']} ({visibility})"
            else:
                id_text = "none yet (added hidden when you save)"
            text = (
                f"Sheet: {inspection['sheet']} · {layout}\n"
                f"Students: {inspection['student_count']} ({_format_names(names)})\n"
                f"Existing exams: {exam_text}\n"
                f"Average: {avg_col} · Student ID: {id_text}"
            )
        else:
            text = ""
        self.inspect_label.configure(text=text)

    def _refresh_marks(self) -> None:
        path = self.state.marks_path
        if path is None:
            text = "No marks file chosen yet."
        elif path.name.startswith("sheetwright-voice-") and path.suffix.lower() == ".csv":
            text = f"Spoken marks from voice entry ({path.name})"
        else:
            text = str(path)
        self.marks_path_label.configure(text=text)

    def _refresh_review(self) -> None:
        changeset = self.state.changeset
        self.marks_tree.delete(*self.marks_tree.get_children())
        self._preview_rows = {}
        self._preview_values = {}
        if changeset is not None:
            if changeset.get("kind") == "roster":
                self._show_roster_preview(changeset)
            else:
                self._show_exam_preview(changeset)
            return

        self._selected_preview_student = None
        self._sync_edit_bar()
        self.marks_frame.grid_remove()
        self.notes_label.grid_remove()
        self.working_label.grid_remove()
        result = self.state.last_result
        if result is None:
            self.summary_label.configure(text="Nothing staged yet.", style="Summary.TLabel")
            self.detail_label.configure(
                text="Drop or choose a gradebook and marks file, then click Preview changes. "
                "Your original workbook is never changed until you click Looks good."
            )
        elif result["kind"] == "created":
            self.summary_label.configure(text=result["summary_text"], style="Success.TLabel")
            self.detail_label.configure(
                text=f"New gradebook saved at {result['path']}. "
                "Drop or choose a marks file next, then click Preview changes."
            )
        elif result["kind"] == "saved":
            self.summary_label.configure(
                text=f"Saved. {result['summary_text']}", style="Success.TLabel"
            )
            self.detail_label.configure(
                text=f"Previous version kept as checkpoint: {result['checkpoint']}. "
                "You can undo this change."
            )
        elif result["kind"] == "undone":
            self.summary_label.configure(text=result["summary_text"], style="Success.TLabel")
            self.detail_label.configure(text="The workbook is back to its previous saved version.")
        elif result["kind"] == "restored":
            self.summary_label.configure(text=result["summary_text"], style="Success.TLabel")
            self.detail_label.configure(
                text="The workbook is back to that saved version. Your previous workbook "
                "was kept as a checkpoint, so you can undo this too."
            )
        else:
            self.summary_label.configure(text="Preview discarded.", style="Summary.TLabel")
            self.detail_label.configure(
                text="The staged copy was removed. Your original workbook is unchanged."
            )

    def _show_exam_preview(self, changeset: dict) -> None:
        self.summary_label.configure(text=changeset["summary_text"], style="Summary.TLabel")
        action = changeset.get("exam_action", "add")
        if action == "update":
            detail = (
                f"Sheet: {changeset['sheet']} — updating existing exam '{changeset['exam']}' "
                f"in column {changeset['exam_column']}. Average formulas stay unchanged."
            )
        else:
            detail = (
                f"Sheet: {changeset['sheet']} — new exam '{changeset['exam']}' "
                f"in column {changeset['exam_column']}."
            )
            avg_col = changeset.get("average_column")
            if avg_col:
                detail += f" Average column {avg_col} will include it."
        detail += " Click any student row below to fix, add, or clear a mark."
        self.detail_label.configure(text=detail)

        inspection = self.state.inspection
        students = inspection["students"] if inspection is not None else []
        changes = changeset.get("changes", [])
        changes_by_cell = {change["cell"]: change for change in changes}
        preview_marks = changeset.get("preview_marks") or {}
        original_marks = changeset.get("original_marks") or {}
        exam_col = changeset["exam_column"]
        for student in students:
            cell = f"{exam_col}{student['row']}"
            change = changes_by_cell.get(cell)
            if student["id"] in preview_marks:
                final = preview_marks[student["id"]]
            elif change is not None:
                final = change["new"]
            else:
                final = None
            old = change.get("old") if change is not None else None
            original = original_marks.get(student["id"], old)
            before = "—" if original is None else str(original)
            if final is None:
                mark_text = f"{old} → (blank)" if old is not None else "(blank)"
            elif old is not None and old != final:
                mark_text = f"{old} → {final}"
            else:
                mark_text = str(final)
            iid = f"row-{student['row']}"
            self.marks_tree.insert(
                "", "end", iid=iid, values=(student["name"], before, mark_text, cell)
            )
            self._preview_rows[iid] = {
                "student_id": student["id"],
                "name": student["name"],
                "cell": cell,
            }
            self._preview_values[iid] = final

        selected_iid = next(
            (
                iid
                for iid, info in self._preview_rows.items()
                if info["student_id"] == self._selected_preview_student
            ),
            None,
        )
        if selected_iid is not None:
            self.marks_tree.selection_set(selected_iid)
            self.marks_tree.focus(selected_iid)
            self._selected_preview_student = self._preview_rows[selected_iid]["student_id"]
        else:
            self._selected_preview_student = None
        self._sync_edit_bar()

        warnings = changeset.get("warnings", [])
        if warnings:
            self.notes_label.configure(
                text="Notes:\n" + "\n".join(f"• {warning}" for warning in warnings)
            )
            self.notes_label.grid()
        else:
            self.notes_label.grid_remove()
        self.working_label.configure(text=f"Working copy: {changeset['staging_workbook']}")
        self.working_label.grid()
        self.marks_frame.grid()

    def _show_roster_preview(self, changeset: dict) -> None:
        self.summary_label.configure(text=changeset["summary_text"], style="Summary.TLabel")
        self.detail_label.configure(
            text=(
                f"Sheet: {changeset['sheet']} — class roster update for "
                f"{changeset.get('workbook_name', 'this workbook')}. Existing marks, hidden "
                "Student IDs, formulas, and other sheets stay untouched."
            )
        )
        self._selected_preview_student = None
        self._sync_edit_bar()
        self.marks_frame.grid_remove()

        notes: list[str] = []
        for student in changeset.get("renamed_students", []):
            notes.append(
                f"Renamed: {student['old_name']} → {student['new_name']} "
                f"(Student ID {student['student_id']}, row {student['row']})."
            )
        for student in changeset.get("added_students", []):
            notes.append(
                f"New student: {student['student_name']} "
                f"(Student ID {student['student_id']}) will be added in row {student['row']}."
            )
        for student in changeset.get("missing_students", []):
            notes.append(
                f"In the workbook but not the new roster (kept unchanged): "
                f"{student['student_name']} (Student ID {student['student_id']}, "
                f"row {student['row']})."
            )
        notes.extend(changeset.get("warnings", []))
        if notes:
            self.notes_label.configure(text="Notes:\n" + "\n".join(f"• {line}" for line in notes))
            self.notes_label.grid()
        else:
            self.notes_label.grid_remove()
        self.working_label.configure(text=f"Working copy: {changeset['staging_workbook']}")
        self.working_label.grid()

    def _preview_row_selected(self, _event=None) -> None:
        selection = self.marks_tree.selection()
        if selection and selection[0] in self._preview_rows:
            self._selected_preview_student = self._preview_rows[selection[0]]["student_id"]
        else:
            self._selected_preview_student = None
        self._sync_edit_bar()

    def _sync_edit_bar(self) -> None:
        selected_iid = next(
            (
                iid
                for iid, info in self._preview_rows.items()
                if info["student_id"] == self._selected_preview_student
            ),
            None,
        )
        preview_open = self.state.changeset is not None
        if not preview_open or selected_iid is None:
            self.edit_student_label.configure(text="Select a student row")
            self.mark_var.set("")
            self.mark_entry.configure(state="disabled")
            self.save_mark_button.configure(state="disabled")
            self.clear_mark_button.configure(state="disabled")
            return
        info = self._preview_rows[selected_iid]
        value = self._preview_values.get(selected_iid)
        self.edit_student_label.configure(text=info["name"])
        self.mark_var.set("" if value is None else str(value))
        self.mark_entry.configure(state="normal")
        self.save_mark_button.configure(state="normal")
        self.clear_mark_button.configure(state="normal" if value is not None else "disabled")

    def _on_save_mark(self) -> None:
        if self._selected_preview_student is None or self.state.changeset is None:
            return
        try:
            self.state.edit_mark(self._selected_preview_student, self.mark_var.get())
        except SheetwrightError as exc:
            self._set_notice(str(exc), "error")
            self._refresh_all()
            return
        self._set_notice("")
        self._refresh_all()

    def _on_clear_mark(self) -> None:
        if self._selected_preview_student is None or self.state.changeset is None:
            return
        self.mark_var.set("")
        self._on_save_mark()

    def _update_controls(self) -> None:
        preview_open = self.state.has_open_preview
        inspection = self.state.inspection
        pick_state = "disabled" if preview_open else "normal"
        self.choose_any_button.configure(state=pick_state)
        self.choose_workbook_button.configure(state=pick_state)
        self.new_roster_button.configure(state=pick_state)
        self.choose_marks_button.configure(state=pick_state)
        can_voice = bool(
            not preview_open
            and self.state.workbook_path is not None
            and self.state.inspection is not None
        )
        self.voice_button.configure(state="normal" if can_voice else "disabled")
        self.exam_entry.configure(state=pick_state)
        if preview_open:
            self.sheet_combo.configure(state="disabled")
        elif inspection is not None:
            self.sheet_combo.configure(state="disabled")
        elif self.state.workbook_path is not None and self.state.visible_sheets:
            self.sheet_combo.configure(state="readonly")
        else:
            self.sheet_combo.configure(state="disabled")

        can_preview = bool(
            not preview_open
            and self.state.workbook_path is not None
            and inspection is not None
            and self.state.marks_path is not None
        )
        self.preview_button.configure(state="normal" if can_preview else "disabled")
        self.approve_button.configure(state="normal" if preview_open else "disabled")
        self.discard_button.configure(state="normal" if preview_open else "disabled")
        self.undo_button.configure(state="normal" if self.state.can_undo else "disabled")
        history = self.state.history
        if not history:
            history_text = "No saved versions yet."
        elif len(history) == 1:
            history_text = "1 saved version"
        else:
            history_text = f"{len(history)} saved versions"
        self.history_label.configure(text=history_text)
        can_view_history = bool(
            not preview_open and self.state.workbook_path is not None and history
        )
        self.history_button.configure(state="normal" if can_view_history else "disabled")


def run_app() -> int:
    root = _create_root()
    root.title("Sheetwright")
    root.update_idletasks()
    screen_w = root.winfo_screenwidth()
    screen_h = root.winfo_screenheight()
    width = min(1040, max(880, screen_w - 60))
    height = min(940, max(640, screen_h - 90))
    x = max(0, (screen_w - width) // 2)
    y = max(0, (screen_h - height) // 3)
    root.geometry(f"{width}x{height}+{x}+{y}")
    root.minsize(min(880, width), min(640, height))
    SheetwrightApp(root)
    root.mainloop()
    return 0
