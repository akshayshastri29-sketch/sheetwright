"""Command-line interface for the Sheetwright core loop."""

from __future__ import annotations

import argparse
import sys
from datetime import datetime

from . import engine
from .errors import ConflictError, SheetwrightError

VERSION = "0.1.0"


def _format_saved_at(value: str) -> str:
    try:
        moment = datetime.fromisoformat(value)
    except (TypeError, ValueError):
        return str(value)
    return moment.strftime("%d %b %Y, %H:%M")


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

    add_cmd = sub.add_parser("add", help="Stage a new exam from a marks file.")
    add_cmd.add_argument("--workbook", required=True, help="Existing gradebook workbook.")
    add_cmd.add_argument("--exam", required=True, help="Name of the exam to add.")
    add_cmd.add_argument("--marks", required=True, help="Marks CSV or XLSX file.")
    add_cmd.add_argument(
        "--sheet",
        default=None,
        help="Gradebook worksheet name (only needed when several sheets look like gradebooks).",
    )

    approve_cmd = sub.add_parser("approve", help="Save the reviewed working copy.")
    approve_cmd.add_argument("--workbook", required=True, help="Existing gradebook workbook.")
    approve_cmd.add_argument("--staging", required=True, help="Staging id printed by add.")

    undo_cmd = sub.add_parser("undo", help="Restore the previous saved version.")
    undo_cmd.add_argument("--workbook", required=True, help="Existing gradebook workbook.")

    history_cmd = sub.add_parser("history", help="List saved checkpoints.")
    history_cmd.add_argument("--workbook", required=True, help="Existing gradebook workbook.")
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        if args.command == "init":
            result = engine.init_gradebook(args.roster, args.out)
            print(result["summary_text"])
        elif args.command == "add":
            changeset = engine.stage_exam(args.workbook, args.exam, args.marks, args.sheet)
            print(f"Staged: {changeset['summary_text']}")
            for warning in changeset.get("warnings", []):
                print(f"Note: {warning}")
            print(f"Original untouched: {args.workbook}")
            print(f"Working copy: {changeset['staging_workbook']}")
            print(
                f"Approve with: sheetwright approve --workbook {args.workbook} "
                f"--staging {changeset['staging_id']}"
            )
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
