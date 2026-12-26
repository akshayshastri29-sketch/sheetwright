"""Command-line interface for the Sheetwright core loop."""

from __future__ import annotations

import argparse
import sys
from datetime import datetime

from . import __version__, engine
from .errors import ConflictError, SheetwrightError

VERSION = __version__


def _format_saved_at(value: str) -> str:
    try:
        moment = datetime.fromisoformat(value)
    except (TypeError, ValueError):
        return str(value)
    return moment.strftime("%d %b %Y, %H:%M")


def _format_names(names: list[str], limit: int = 8) -> str:
    if len(names) <= limit:
        return ", ".join(names)
    return f"{', '.join(names[:limit])}, and {len(names) - limit} more"


def _print_inspection(summary: dict) -> None:
    layout = "Sheetwright gradebook" if summary["kind"] == "generated" else "existing gradebook"
    names = [student["name"] for student in summary["students"]]
    print(f"Workbook: {summary['workbook_name']}")
    print(f"Sheet: {summary['sheet']}")
    print(f"Layout: {layout}")
    print(f"Students: {summary['student_count']} ({_format_names(names)})")
    exams = summary["exam_columns"]
    if exams:
        exam_text = ", ".join(f"{exam['name']} (column {exam['column']})" for exam in exams)
    else:
        exam_text = "none yet"
    print(f"Existing exams: {exam_text}")
    avg_col = summary["average_column"]
    if avg_col:
        print(f"Average column: {avg_col} (simple AVERAGE formula)")
    else:
        print("Average column: none")
    id_col = summary["id_column"]
    if id_col:
        visibility = "hidden" if summary.get("id_hidden") else "visible"
        print(f"Student ID column: {id_col} ({visibility})")
    else:
        print(
            "Student ID column: none yet — a hidden one will be added when you "
            "add or update an exam"
        )


def _print_staged_preview(changeset: dict, workbook_arg: str, heading: str = "Preview") -> None:
    print(f"{heading}: {changeset['summary_text']}")
    if changeset.get("kind") == "roster":
        print(f"Sheet: {changeset['sheet']} — class roster update")
        added = changeset.get("added_students", [])
        if added:
            print(f"Students to add ({len(added)}):")
            for student in added:
                print(
                    f"  {student['student_name']} — Student ID {student['student_id']} "
                    f"(row {student['row']})"
                )
        renamed = changeset.get("renamed_students", [])
        if renamed:
            print(f"Students to rename ({len(renamed)}):")
            for student in renamed:
                print(
                    f"  {student['old_name']} → {student['new_name']} — "
                    f"Student ID {student['student_id']} (row {student['row']})"
                )
        missing = changeset.get("missing_students", [])
        if missing:
            print(f"In the workbook but not the new roster ({len(missing)}) — kept unchanged:")
            for student in missing:
                print(
                    f"  {student['student_name']} — Student ID {student['student_id']} "
                    f"(row {student['row']})"
                )
        for warning in changeset.get("warnings", []):
            print(f"Note: {warning}")
        print(f"Original untouched: {workbook_arg}")
        print(f"Working copy: {changeset['staging_workbook']}")
        print(
            f"Approve with: sheetwright approve --workbook {workbook_arg} "
            f"--staging {changeset['staging_id']}"
        )
        return
    action = changeset.get("exam_action", "add")
    exam_phrase = "updating existing exam" if action == "update" else "new exam"
    print(
        f"Sheet: {changeset['sheet']} — {exam_phrase} '{changeset['exam']}' "
        f"in column {changeset['exam_column']}"
    )
    avg_col = changeset.get("average_column")
    if avg_col:
        if action == "update":
            print(f"Average column: {avg_col} (formulas stay unchanged)")
        else:
            print(f"Average column: {avg_col} (formulas will include {changeset['exam']})")
    changes = changeset.get("changes", [])
    if changes:
        heading = "Marks to change" if action == "update" else "Marks to add"
        print(f"{heading} ({len(changes)}):")
        for change in changes:
            old = change.get("old")
            new = change.get("new")
            if new is None:
                print(f"  {change['student_name']} — {old} → (blank) (cell {change['cell']})")
            elif old is None:
                print(f"  {change['student_name']} — {new} (cell {change['cell']})")
            else:
                print(f"  {change['student_name']} — {old} → {new} (cell {change['cell']})")
    warnings = changeset.get("warnings", [])
    if warnings:
        print("Notes:")
        for warning in warnings:
            print(f"  {warning}")
    print(f"Original untouched: {workbook_arg}")
    print(f"Working copy: {changeset['staging_workbook']}")
    print(
        f"Approve with: sheetwright approve --workbook {workbook_arg} "
        f"--staging {changeset['staging_id']}"
    )


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="sheetwright",
        description="Sheetwright — anything written, one tidy sheet.",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {VERSION}")
    sub = parser.add_subparsers(dest="command", required=True)

    init_cmd = sub.add_parser("init", help="Create a gradebook from a class roster.")
    init_cmd.add_argument("--roster", required=True, help="Roster CSV or XLSX file.")
    init_cmd.add_argument("--out", required=True, help="New workbook path to create.")

    inspect_cmd = sub.add_parser("inspect", help="Show the gradebook layout Sheetwright detects.")
    inspect_cmd.add_argument("--workbook", required=True, help="Existing gradebook workbook.")
    inspect_cmd.add_argument(
        "--sheet",
        default=None,
        help="Gradebook worksheet name (only needed when several sheets look like gradebooks).",
    )

    add_cmd = sub.add_parser(
        "add",
        help="Stage a new exam or update an existing exam from a marks file "
        "(CSV, XLSX, Word, or PDF).",
    )
    add_cmd.add_argument("--workbook", required=True, help="Existing gradebook workbook.")
    add_cmd.add_argument("--exam", required=True, help="Name of the exam to add or update.")
    add_cmd.add_argument("--marks", required=True, help="Marks CSV, XLSX, DOCX, or PDF file.")
    add_cmd.add_argument(
        "--sheet",
        default=None,
        help="Gradebook worksheet name (only needed when several sheets look like gradebooks).",
    )

    roster_cmd = sub.add_parser(
        "update-roster",
        help="Stage adding/renaming students from an updated class roster.",
    )
    roster_cmd.add_argument("--workbook", required=True, help="Existing gradebook workbook.")
    roster_cmd.add_argument("--roster", required=True, help="Updated roster CSV, XLSX, or DOCX.")
    roster_cmd.add_argument(
        "--sheet",
        default=None,
        help="Gradebook worksheet name (only needed when several sheets look like gradebooks).",
    )

    preview_cmd = sub.add_parser("preview", help="Show a staged change in plain English.")
    preview_cmd.add_argument("--workbook", required=True, help="Existing gradebook workbook.")
    preview_cmd.add_argument("--staging", required=True, help="Staging id printed by add.")

    approve_cmd = sub.add_parser("approve", help="Save the reviewed working copy.")
    approve_cmd.add_argument("--workbook", required=True, help="Existing gradebook workbook.")
    approve_cmd.add_argument("--staging", required=True, help="Staging id printed by add.")

    undo_cmd = sub.add_parser("undo", help="Restore the previous saved version.")
    undo_cmd.add_argument("--workbook", required=True, help="Existing gradebook workbook.")

    history_cmd = sub.add_parser("history", help="List saved checkpoints.")
    history_cmd.add_argument("--workbook", required=True, help="Existing gradebook workbook.")

    sub.add_parser("app", help="Open the Sheetwright desktop app.")
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        if args.command == "init":
            result = engine.init_gradebook(args.roster, args.out)
            print(result["summary_text"])
        elif args.command == "inspect":
            summary = engine.inspect_workbook(args.workbook, args.sheet)
            _print_inspection(summary)
        elif args.command == "add":
            changeset = engine.stage_exam(args.workbook, args.exam, args.marks, args.sheet)
            _print_staged_preview(changeset, args.workbook, heading="Staged")
        elif args.command == "update-roster":
            changeset = engine.stage_roster_update(args.workbook, args.roster, args.sheet)
            _print_staged_preview(changeset, args.workbook, heading="Staged")
        elif args.command == "preview":
            changeset = engine.get_staged_preview(args.workbook, args.staging)
            _print_staged_preview(changeset, args.workbook)
        elif args.command == "approve":
            result = engine.approve_staging(args.workbook, args.staging)
            print(f"Saved: {result['summary_text']}")
            print(f"Checkpoint: {result['checkpoint']}")
            print(f"Undo with: sheetwright undo --workbook {args.workbook}")
        elif args.command == "undo":
            result = engine.undo_last(args.workbook)
            print(result["summary_text"])
        elif args.command == "history":
            entries = engine.list_history(args.workbook)
            if not entries:
                print("No saved checkpoints yet.")
            else:
                print("Saved checkpoints (oldest first):")
                for index, entry in enumerate(entries, start=1):
                    print(
                        f"{index}. {entry.get('label', 'Saved version')} — "
                        f"{_format_saved_at(entry.get('saved_at', ''))} — "
                        f"{entry.get('checkpoint', '')}"
                    )
        elif args.command == "app":
            from .app import run_app

            run_app()
    except ConflictError as exc:
        print(f"Conflict: {exc}", file=sys.stderr)
        return 2
    except SheetwrightError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    except OSError as exc:
        print(f"Error: could not access a file: {exc}", file=sys.stderr)
        return 1
    return 0
