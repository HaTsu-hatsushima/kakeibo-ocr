#!/usr/bin/env python
"""Simple CLI tool to append one entry to a household-budget workbook."""

from __future__ import annotations

import argparse
import datetime as dt
import re
import shutil
from pathlib import Path
from typing import Optional

from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.styles.colors import Color

CATEGORY_MAP = {
    "fixed": 3,      # C
    "hobby": 4,      # D
    "food": 5,       # E
    "supplies": 6,   # F
    "gas": 7,        # G
    "other": 8,      # H
    "income": 9,     # I
}

MEDICAL_GREEN_FONT = Font(color=Color(type="theme", theme=6))
MEDICAL_ITEM_KEYWORDS = ("医院", "病院", "内科", "外科", "整形外科", "歯科", "薬局", "クリニック")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Append one row to your kakeibo (household budget) workbook."
    )
    parser.add_argument("--file", required=True, help="Target .xlsx path")
    parser.add_argument("--sheet", help="Sheet name (example: R8.4)")
    parser.add_argument("--date", help="Date text (example: 4.30)")
    parser.add_argument("--item", help="Item name")
    parser.add_argument("--amount", type=int, help="Amount in yen")
    parser.add_argument(
        "--card",
        choices=["yes", "no"],
        help="Write same amount to 支出(L列) when card payment",
    )
    parser.add_argument(
        "--category",
        choices=list(CATEGORY_MAP.keys()),
        help="Category for amount",
    )
    parser.add_argument("--note", default="", help="Optional note for 備考")
    parser.add_argument(
        "--enable",
        choices=["on", "off"],
        default="on",
        help="on: write to file, off: dry stop",
    )
    parser.add_argument(
        "--backup",
        action="store_true",
        help="Create timestamped backup before writing",
    )
    return parser.parse_args()


def ask(prompt: str, default: Optional[str] = None) -> str:
    suffix = ""
    if default:
        suffix = f" [{default}]"
    value = input(f"{prompt}{suffix}: ").strip()
    if value:
        return value
    if default is not None:
        return default
    return ""


def ask_int(prompt: str, default: Optional[int] = None) -> int:
    default_text = str(default) if default is not None else None
    while True:
        value = ask(prompt, default_text)
        try:
            return int(value)
        except ValueError:
            print("金額は数字で入力してください。")


def ask_yes_no(prompt: str, default_yes: bool = False) -> bool:
    default = "y" if default_yes else "n"
    while True:
        value = ask(prompt, default).lower()
        if value in ("y", "yes"):
            return True
        if value in ("n", "no"):
            return False
        print("y か n で入力してください。")


def find_insert_row(ws) -> int:
    for r in range(6, ws.max_row + 1):
        is_date_empty = ws.cell(r, 1).value in (None, "")
        is_item_empty = ws.cell(r, 2).value in (None, "")
        has_amount = any(
            ws.cell(r, c).value not in (None, "") for c in range(3, 10)
        )
        if is_date_empty and is_item_empty and not has_amount:
            return r
    return ws.max_row + 1


def maybe_copy_formula(ws, row: int, col: int) -> None:
    if row <= 6:
        return
    cell = ws.cell(row, col)
    if cell.value not in (None, ""):
        return

    prev = ws.cell(row - 1, col).value
    if isinstance(prev, str) and prev.startswith("="):
        # Excel updates relative references when this formula is copied down.
        from openpyxl.formula.translate import Translator

        origin = ws.cell(row - 1, col).coordinate
        target = ws.cell(row, col).coordinate
        cell.value = Translator(prev, origin=origin).translate_formula(target)


def ensure_formulas(ws, row: int) -> None:
    # J: 残金, L: 支出, N: 差額
    for col in (10, 12, 14):
        maybe_copy_formula(ws, row, col)


def last_entered_date(ws, row: int) -> str:
    for r in range(row - 1, 5, -1):
        value = ws.cell(r, 1).value
        if value not in (None, ""):
            return str(value).strip()
    return ""


def date_value_for_row(ws, row: int, date_text: str) -> Optional[str]:
    date_text = str(date_text or "").strip()
    normalized = normalize_date_text(date_text)
    if date_text and normalized is None:
        raise ValueError(f"日付形式が不正です: {date_text}")
    date_text = normalized or ""
    if date_text and last_entered_date(ws, row) == date_text:
        return None
    return date_text


def normalize_date_text(date_text: str) -> Optional[str]:
    m = re.match(r"^\s*(\d{1,2})[\./-](\d{1,2})\s*$", str(date_text or "").strip())
    if not m:
        return None
    month = int(m.group(1))
    day = int(m.group(2))
    if not (1 <= month <= 12 and 1 <= day <= 31):
        return None
    return f"{month}.{day}"


def validate_date_column(ws) -> None:
    invalid: list[str] = []
    for row in range(6, ws.max_row + 1):
        value = ws.cell(row, 1).value
        if value in (None, ""):
            continue
        if normalize_date_text(str(value)) is None:
            invalid.append(f"A{row}={value}")
    if invalid:
        joined = ", ".join(invalid[:5])
        raise ValueError(f"日付セルが不正です: {joined}")


def format_note_for_excel(note: str) -> str:
    note = str(note or "").strip()
    if "/" not in note or "://" in note or "不明" in note:
        return note
    parts = [part.strip() for part in note.split("/") if part.strip()]
    if len(parts) >= 2:
        return "、".join(parts)
    return note


def is_medical_item(item: str) -> bool:
    return any(keyword in str(item or "") for keyword in MEDICAL_ITEM_KEYWORDS)


def normalize_item_for_excel(item: str) -> str:
    item = str(item or "").strip()
    normalized = item.lower()
    if "aeon" in normalized or "イオン" in item:
        return "三川イオン"
    return item


def apply_medical_green_font(ws, row: int, category: str, is_card: bool, has_note: bool) -> None:
    target_cols = [2, CATEGORY_MAP[category]]
    if is_card and category != "income":
        target_cols.append(12)
    if has_note:
        target_cols.append(11)
    for col in set(target_cols):
        ws.cell(row, col).font = MEDICAL_GREEN_FONT


def create_backup(path: Path) -> Path:
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = path.with_name(f"{path.stem}.backup_{stamp}{path.suffix}")
    shutil.copy2(path, backup_path)
    return backup_path


def choose_sheet(wb, default_sheet: Optional[str]) -> str:
    month_sheets = [ws.title for ws in wb.worksheets if ws.title.startswith("R")]
    if default_sheet:
        return default_sheet

    print("入力先シート候補:")
    for name in month_sheets:
        print(f"- {name}")
    return ask("シート名", month_sheets[-1] if month_sheets else wb.worksheets[0].title)


def choose_category(default: Optional[str]) -> str:
    if default:
        return default

    print("カテゴリ一覧: fixed / hobby / food / supplies / gas / other / income")
    while True:
        value = ask("カテゴリ", "other").lower()
        if value in CATEGORY_MAP:
            return value
        print("上の一覧から選んでください。")


def main() -> int:
    args = parse_args()

    if args.enable == "off":
        print("--enable off のため、書き込みは実行しません。")
        return 0

    target = Path(args.file).expanduser()
    if not target.exists():
        print(f"ファイルが見つかりません: {target}")
        return 1

    wb = load_workbook(target)
    sheet_name = choose_sheet(wb, args.sheet)
    if sheet_name not in wb.sheetnames:
        print(f"シートが見つかりません: {sheet_name}")
        return 1

    ws = wb[sheet_name]

    date_text = args.date or ask("日付 (例: 4.30)")
    item = normalize_item_for_excel(args.item or ask("項目"))
    category = choose_category(args.category)
    amount = args.amount if args.amount is not None else ask_int("金額")
    if args.card is not None:
        is_card_payment = args.card == "yes"
    else:
        is_card_payment = ask_yes_no("クレカ購入なら y (通常は n)", False)
    note = format_note_for_excel(args.note if args.note else ask("備考 (空でもOK)", ""))

    row = find_insert_row(ws)
    ensure_formulas(ws, row)

    ws.cell(row, 1).value = date_value_for_row(ws, row, date_text)
    ws.cell(row, 2).value = item

    for col in range(3, 10):
        if col != 9:  # keep existing income values untouched unless selected
            ws.cell(row, col).value = None

    ws.cell(row, CATEGORY_MAP[category]).value = amount
    if is_card_payment and category != "income":
        ws.cell(row, 12).value = amount
    if note:
        ws.cell(row, 11).value = note
    if is_medical_item(item):
        apply_medical_green_font(ws, row, category, is_card_payment, bool(note))
    validate_date_column(ws)

    if args.backup:
        backup_path = create_backup(target)
        print(f"バックアップ作成: {backup_path}")

    wb.save(target)
    print(f"追記完了: {target}")
    print(f"シート: {sheet_name} / 行: {row} / 金額: {amount} / カテゴリ: {category}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
