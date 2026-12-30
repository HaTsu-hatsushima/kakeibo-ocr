#!/usr/bin/env python
"""Preview a single approved manual entry before touching the workbook."""

import argparse
import json
from pathlib import Path

from kakeibo_entries import add_entry, fingerprint
from kakeibo_workbook import load_snapshot, save_verified, workbook_locks


def run(path, entry, approval=None):
    path = path.resolve(strict=True)
    original_book, original = load_snapshot(path)
    try:
        sheet, row = add_entry(original_book, entry)
    finally:
        original_book.close()
    token = fingerprint({"book": str(path), "original": original, "entry": entry})
    if approval is None:
        return {"preview": True, "workbook": str(path), "sheet": sheet, "row": row,
                "entry": entry, "approval_token": token}
    if approval != token:
        raise ValueError("承認コードと入力内容が一致しません。再プレビューしてください。")
    with workbook_locks([path]):
        book, current = load_snapshot(path)
        try:
            if current != original:
                raise ValueError("対象Excelが変更されました。再プレビューしてください。")
            add_entry(book, entry)
            backup = save_verified({path: (book, current)})[path]
        finally:
            book.close()
    return {"saved": True, "workbook": str(path), "sheet": sheet, "row": row, "backup": str(backup)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--file", type=Path, required=True)
    parser.add_argument("--entry-json", type=Path, help="JSON containing the complete entry")
    parser.add_argument("--date", help="YYYY-MM-DD")
    parser.add_argument("--item")
    parser.add_argument("--amount", type=int)
    parser.add_argument("--category")
    parser.add_argument("--card", choices=("yes", "no"))
    parser.add_argument("--note", default="")
    parser.add_argument("--color", choices=("black", "medical", "orange", "complete"))
    parser.add_argument("--approve", help="Approval token from the exact entry preview")
    parser.add_argument("--backup", action="store_true", help="Compatibility flag; backups are mandatory")
    args = parser.parse_args()
    try:
        if args.entry_json:
            if any(x is not None for x in (args.date, args.item, args.amount, args.category, args.card, args.color)) or args.note:
                raise ValueError("入力JSONと個別入力オプションを同時に指定できません。")
            entry = json.loads(args.entry_json.read_text(encoding="utf-8-sig"))
        else:
            entry = {"date": args.date, "item": args.item, "amount": args.amount,
                     "category": args.category, "card": None if args.card is None else args.card == "yes",
                     "note": args.note, "color": args.color}
        print(json.dumps(run(args.file, entry, args.approve), ensure_ascii=True, indent=2))
    except (OSError, ValueError, TypeError, AttributeError, KeyError, RuntimeError) as exc:
        parser.exit(1, f"停止: {exc}\n")


if __name__ == "__main__":
    main()
