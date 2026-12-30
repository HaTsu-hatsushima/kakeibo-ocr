#!/usr/bin/env python
"""Preview or apply an explicitly approved household ledger close."""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import math
import re
from copy import copy
from datetime import date, timedelta
from pathlib import Path

from openpyxl.cell.cell import MergedCell
from openpyxl.formula.tokenizer import Tokenizer, TokenizerError
from openpyxl.utils.cell import column_index_from_string

from kakeibo_entries import fingerprint
from kakeibo_workbook import (
    ENTRY_COLS, FIRST_ROW, SPEC, cell_state, load_snapshot, read_book,
    save_verified, sheet_for, summary_location, workbook_locks,
)

CLOSING = SPEC["closing"]
MEMO_COL = column_index_from_string(CLOSING["right_first_column"])
LEFT_END = MEMO_COL - 2
A1 = re.compile(r"(\$?[A-Z]{1,3})(\$?)([1-9]\d*)", flags=re.IGNORECASE)


def following(sheet):
    match = re.fullmatch(r"R([1-9]\d*)\.(1[0-2]|[1-9])", sheet)
    if not match:
        raise ValueError("締めシート名は R8.12 形式で指定してください。")
    year, month = map(int, match.groups())
    start = date(year + SPEC["period"]["era_base_year"], month, 20)
    next_start = (start.replace(day=28) + timedelta(days=4)).replace(day=20)
    return next_start - timedelta(days=1), sheet_for(next_start), next_start.year != start.year


def memo_blocks(ws):
    """Find occupied right-hand blocks, including rows with styled blanks between cells."""
    occupied = sorted({cell.row for cell in ws._cells.values()
                       if cell.column >= MEMO_COL and not isinstance(cell, MergedCell)
                       and (cell.value is not None or cell.comment or cell.hyperlink)})
    groups = []
    for row in occupied:
        if groups and row <= groups[-1][1] + 1:
            groups[-1] = (groups[-1][0], row)
        else:
            groups.append((row, row))
    return groups


def map_reference(value, owner, sheet, shift, removed, transfer):
    qualifier, delim, ref = value.rpartition("!")
    if delim:
        reference_sheet = qualifier.strip("'").replace("''", "'")
        if "[" in reference_sheet:
            raise ValueError("外部ブック参照を含むため、月締めを停止しました。")
        if reference_sheet.casefold() != sheet.casefold():
            if ":" in reference_sheet:
                raise ValueError("複数シート参照を含むため、月締めを停止しました。")
            return value
    elif owner.casefold() != sheet.casefold():
        return value
    else:
        ref = value
    parts = ref.split(":")
    matches = [A1.fullmatch(part) for part in parts]
    if len(parts) not in (1, 2) or not all(matches):
        # Full-column references do not change when rows move.
        if re.fullmatch(r"\$?[A-Z]{1,3}:\$?[A-Z]{1,3}", ref, re.I):
            return value
        raise ValueError("締め範囲に自動調整できない数式参照があります。")
    cols = [column_index_from_string(match[1].replace("$", "")) for match in matches]
    rows = [int(match[3]) for match in matches]
    if min(cols) > LEFT_END:
        return value
    if max(cols) > LEFT_END and max(rows) >= transfer + min(0, shift):
        raise ValueError("集計列と右側メモをまたぐ数式があり、参照先を安全に確定できません。")
    if max(rows) < transfer + min(0, shift):
        return value
    for index, row in enumerate(rows):
        if row in removed:
            if len(rows) == 1 or all(r in removed for r in rows):
                raise ValueError("削除対象の空行を直接参照する数式があります。")
            other = rows[1 - index]
            row = transfer if other >= transfer else removed.start - 1
        rows[index] = row + shift if row >= transfer else row
    updated = ":".join(f"{match[1]}{match[2]}{row}" for match, row in zip(matches, rows))
    return f"{qualifier}!{updated}" if delim else updated


def rewrite_formula(formula, owner, sheet, shift, removed, transfer):
    if not isinstance(formula, str) or "#REF!" in formula:
        raise ValueError("締め対象に未対応の数式があります。")
    try:
        tokens = Tokenizer(formula).items
    except TokenizerError as exc:
        raise ValueError("締め対象に未対応の数式があります。") from exc
    for token in tokens:
        if token.type == "OPERAND" and token.subtype == "RANGE":
            token.value = map_reference(token.value, owner, sheet, shift, removed, transfer)
    return "=" + "".join(token.value for token in tokens) if tokens else formula


def number(value):
    if value is None:
        return 0
    if type(value) not in (int, float) or not math.isfinite(value):
        raise ValueError("振込・カード支出・繰り越しの欄に計算できない値があります。")
    return value


def verified_carry(path, ws, summary, original_hash):
    if ws.cell(summary, 14).data_type != "f":
        raise ValueError("繰り越し元が計算式ではありません。")
    raw = path.read_bytes()
    if hashlib.sha256(raw).hexdigest() != original_hash:
        raise ValueError("繰り越し確認中に対象Excelが変わりました。")
    cached = read_book(io.BytesIO(raw), data_only=True, read_only=True)
    try:
        # Reject stale or missing caches by reconciling against literal inputs.
        if any(ws.cell(row, col).data_type == "f" for row in range(FIRST_ROW, summary)
               for col in (12, 13)) or ws[CLOSING["carry_cell"]].data_type == "f":
            raise ValueError("残金を独立検算できない参照があります。")
        expected = number(ws[CLOSING["carry_cell"]].value) + sum(
            number(ws.cell(row, 13).value) - number(ws.cell(row, 12).value)
            for row in range(FIRST_ROW, summary)
        )
        carry = cached[ws.title].cell(summary, 14).value
        if carry is None or not math.isclose(number(carry), expected, rel_tol=0, abs_tol=1e-8):
            raise ValueError("繰り越し元のExcel計算結果が未保存か、振込・カード差額と不一致です。Excelで再計算して確認してください。")
        return carry
    finally:
        cached.close()


def copy_blank_row(ws, row, template, double_borders):
    for col in range(1, LEFT_END + 1):
        cell = ws.cell(row, col)
        cell._style = copy(template[col - 1])
        if col in double_borders and row == SPEC["entry"]["preserved_double_row"]:
            cell.border = copy(double_borders[col])
        elif cell.border.bottom and cell.border.bottom.style == "double":
            from openpyxl.styles import Side
            border = copy(cell.border)
            border.bottom = Side(style=SPEC["entry"]["normal_bottom"], color=copy(border.bottom.color))
            cell.border = border
    ws.cell(row, 10, f"=J{row - 1}-SUM(C{row}:H{row})+I{row}")
    ws.cell(row, 14, f"=M{row}-L{row}")


def adjust_close(book, sheet, next_sheet, carry, *, replace_carry=False):
    ws = book[sheet]
    carry_cell = next_sheet[CLOSING["carry_cell"]]
    if next_sheet["M5"].value != CLOSING["carry_label"] or isinstance(carry_cell, MergedCell):
        raise ValueError("次月の繰り越し欄を特定できません。")
    if carry_cell.value is not None and carry_cell.value != carry:
        if not replace_carry:
            raise ValueError("次月N5の既存値が異なります。上書きの承認を得て再プレビューしてください。")
        number(carry_cell.value)
    summary = summary_location(ws)
    transfer = summary - 1
    if type(ws.cell(transfer, 13).value) not in (int, float):
        raise ValueError("口座振り込み金額の行を確認できません。")
    last = max((row for row in range(FIRST_ROW, transfer)
                if any(ws.cell(row, col).value is not None or ws.cell(row, col).comment
                       or ws.cell(row, col).hyperlink for col in ENTRY_COLS)), default=FIRST_ROW - 1)
    kept = CLOSING["keep_blank_rows"]
    shift = last + kept + 1 - transfer
    removed = range(transfer + min(0, shift), transfer)
    blocks = memo_blocks(ws)
    report = {"transfer_from": transfer, "transfer_to": transfer + shift, "blank_rows_kept": kept,
              "right_blocks_same_rows": blocks, "carry_to": f"{next_sheet.title}!{carry_cell.coordinate}",
              "carry_replaces_existing": carry_cell.value is not None and carry_cell.value != carry}
    if shift:
        report['shared_row_heights_kept'] = reshape_left(book, ws, transfer, shift, removed, last)
    changed = bool(shift or carry_cell.value != carry)
    if carry_cell.value != carry:
        carry_cell.value = carry
    return report, changed, bool(shift)


def reshape_left(book, ws, transfer, shift, removed, last):
    boundary = transfer + min(0, shift)
    if ws.print_area or ws.row_breaks.count or ws.tables or len(ws.conditional_formatting) or ws.data_validations.dataValidation or book.defined_names:
        raise ValueError("締めシートに追加の範囲設定があり、安全に行を移せません。")
    cells = list(ws._cells.values())
    if any(cell.column == LEFT_END + 1 and cell.row >= boundary
           and (cell.value is not None or cell.comment or cell.hyperlink) for cell in cells):
        raise ValueError("帳簿と右側メモの境界列にデータがあります。")
    if any(cell.column <= LEFT_END and cell.row in removed and
           (cell.comment or cell.hyperlink or cell.value is not None
            and (cell.column not in (10, 14) or cell.data_type != "f")) for cell in cells):
        raise ValueError("削除候補に空行以外の値または注釈があります。")
    if any(merged.min_row < transfer <= merged.max_row and merged.min_col <= LEFT_END
           or merged.max_row >= boundary and merged.min_col <= LEFT_END
           for merged in ws.merged_cells.ranges):
        raise ValueError("移動範囲が結合セルと重なっています。")
    # Detach both upper and lower right-side cells. Restore them at their original
    # positions so internal references and established spacing stay in place.
    right = {(cell.row, cell.column): cell for cell in cells if cell.column >= MEMO_COL}
    right_before = {key: cell_state(cell) for key, cell in right.items() if not isinstance(cell, MergedCell)}
    moving = [cell for cell in cells if cell.column <= LEFT_END and cell.row >= transfer]
    right_rows = {cell.row for cell in right.values()
                  if cell.value is not None or cell.comment or cell.hyperlink}
    occupied_rows = {cell.row for cell in moving if cell.value is not None or cell.comment}
    height_conflicts = []
    transferable_heights = {}
    for source_row in sorted(occupied_rows):
        dest_row = source_row + shift
        source_dim = ws.row_dimensions.get(source_row)
        dest_dim = ws.row_dimensions.get(dest_row)
        source_height = source_dim.height if source_dim else None
        dest_height = dest_dim.height if dest_dim else None
        if any(dim and (dim.hidden or dim.outlineLevel or dim.collapsed) for dim in (source_dim, dest_dim)):
            raise ValueError("移動範囲に非表示行またはグループ化された行があります。")
        if source_height == dest_height:
            continue
        if dest_row in right_rows:
            height_conflicts.append(dest_row)
        else:
            transferable_heights[dest_row] = source_height
    fixes = []
    for other in book:
        for cell in list(other._cells.values()):
            if cell.data_type != "f" or other is ws and cell.column <= LEFT_END and cell.row in removed:
                continue
            if other is ws and cell.coordinate == f"J{transfer}":
                target = transfer + shift
                formula = f"=J{target - 1}-SUM(C{target}:H{target})+I{target}"
            else:
                formula = rewrite_formula(cell.value, other.title, ws.title, shift, removed, transfer)
            if formula != cell.value:
                fixes.append((cell, formula))
    template_row = max(FIRST_ROW, last)
    styles = [ws.cell(template_row, col)._style for col in range(1, LEFT_END + 1)]
    row20 = SPEC["entry"]["preserved_double_row"]
    doubles = {col: copy(ws.cell(row20, col).border) for col in range(1, LEFT_END + 1)
               if ws.cell(row20, col).border.bottom and ws.cell(row20, col).border.bottom.style == "double"}
    for key in right:
        del ws._cells[key]
    for cell in cells:
        if cell.column <= LEFT_END and cell.row >= boundary:
            del ws._cells[(cell.row, cell.column)]
    for cell in moving:
        cell.row += shift
        key = (cell.row, cell.column)
        if key in ws._cells:
            raise ValueError("月締めの移動先が既存セルと重なりました。")
        ws._cells[key] = cell
    if shift > 0:
        for row in range(transfer, transfer + shift):
            copy_blank_row(ws, row, styles, doubles)
    if any(key in ws._cells for key in right):
        raise ValueError("右側メモの復元先が既存データと重なりました。")
    ws._cells.update(right)
    for row, height in transferable_heights.items():
        ws.row_dimensions[row].height = height
    for col, border in doubles.items():
        ws.cell(row20, col).border = border
    for cell, formula in fixes:
        cell.value = formula
    for key, original in right_before.items():
        current = cell_state(ws._cells[key])
        if current != original and not (
            original[1] == "f" and current[1:] == original[1:]
            and current[0] == rewrite_formula(original[0], ws.title, ws.title, shift, removed, transfer)
        ):
            raise ValueError("右側メモの復元結果が元の内容と一致しません。")

    return height_conflicts


def plan_close(path, sheet, next_path, today, replace_carry):
    cutoff, next_name, cross_year = following(sheet)
    if today < cutoff:
        raise ValueError(f"この期間は締め日前です。締め日: {cutoff.isoformat()}")
    if cross_year != (next_path != path):
        raise ValueError("年をまたぐ場合だけ、次年の別Excelを --next-file で指定してください。")
    book, original = load_snapshot(path)
    next_book = book
    try:
        if cross_year:
            next_book, next_hash = load_snapshot(next_path)
        else:
            next_hash = original
        if sheet not in book.sheetnames or next_name not in next_book.sheetnames:
            raise ValueError("締めシートまたは繰り越し先シートが見つかりません。")
        source = book[sheet]
        summary = summary_location(source)
        carry = verified_carry(path, source, summary, original)
        target = next_book[next_name]
        destination_changed = target[CLOSING["carry_cell"]].value != carry
        preview, changed, source_changed = adjust_close(book, sheet, target, carry, replace_carry=replace_carry)
        preview.update({"source_file": str(path), "closing_sheet": sheet, "next_file": str(next_path),
                        "carry_from": f"{sheet}!N{summary}", "closing_date": cutoff.isoformat()})
        token = fingerprint({"preview": preview, "source_hash": original, "next_hash": next_hash,
                             "allow_replacement": replace_carry})
        changes = {}
        if cross_year:
            # If interrupted between replacements, the source remains recoverable
            # and a fresh plan will recognize the already copied destination value.
            if destination_changed:
                changes[next_path] = (next_book, next_hash)
            if source_changed:
                changes[path] = (book, original)
        elif changed:
            changes[path] = (book, original)
        return preview, token, changes, (book, next_book)
    except BaseException:
        book.close()
        if next_book is not book:
            next_book.close()
        raise


def run(path, sheet, next_path=None, approval=None, *, replace_carry=False, today=None):
    path = path.resolve(strict=True)
    next_path = next_path.resolve(strict=True) if next_path is not None else path
    today = today or date.today()
    if approval is None:
        preview, token, _, books = plan_close(path, sheet, next_path, today, replace_carry)
        for book in set(books):
            book.close()
        return {**preview, "approval_token": token}
    with workbook_locks([path, next_path]):
        preview, token, changes, books = plan_close(path, sheet, next_path, today, replace_carry)
        try:
            if approval != token:
                raise ValueError("月締めの対象または内容が変わりました。再プレビューしてください。")
            backups = save_verified(changes)
            return {**preview, "saved_workbooks": len(changes), "backups": [str(p) for p in backups.values()]}
        finally:
            for book in set(books):
                book.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--file", type=Path, required=True)
    parser.add_argument("--sheet", required=True)
    parser.add_argument("--next-file", type=Path)
    parser.add_argument("--approve", help="Approval token from the exact preview")
    parser.add_argument("--replace-carry", action="store_true", help="Only after confirming the existing N5")
    args = parser.parse_args()
    try:
        print(json.dumps(run(args.file, args.sheet, args.next_file, args.approve,
                             replace_carry=args.replace_carry), indent=2, ensure_ascii=True))
    except (OSError, ValueError, RuntimeError) as exc:
        parser.exit(1, f"停止: {exc}\n")


if __name__ == "__main__":
    main()
