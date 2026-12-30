"""Apply only approved entries and record receipt identity in the same Excel save."""

from __future__ import annotations

import hashlib
import json
import os
from copy import copy
from datetime import date
from pathlib import Path
from unicodedata import normalize

from openpyxl.cell.cell import MergedCell
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.formula.translate import Translator
from openpyxl.styles import Color, Side

from kakeibo_workbook import (
    CATEGORIES, ENTRY_COLS, FIRST_ROW, FOLDERS, SPEC, digest, iso_date,
    load_snapshot, period, save_verified, sheet_for, summary_location, workbook_locks,
)

LEDGER = "_kakeibo_receipts"
LEDGER_HEADERS = ("receipt_sha256", "entry_sha256", "sheet_at_entry", "destination")
COLORS = {key: Color(**SPEC["colors"][key]) for key in ("black", "medical", "orange", "complete")}


def fingerprint(value):
    canonical = json.dumps(value, ensure_ascii=True, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(canonical.encode("ascii")).hexdigest()


def nonempty_text(value, label):
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"{label}を指定してください。")
    cleaned = value.strip()
    if len(cleaned) > 32767:
        raise ValueError(f"{label}がExcelの文字数上限を超えています。")
    return cleaned


def validated_entry(entry):
    day = iso_date(entry.get("date"))
    item = nonempty_text(entry.get("item"), "項目")
    note = entry.get("note", "")
    if not isinstance(note, str) or len(note) > 32767:
        raise ValueError("備考はExcelの上限以内の文字列にしてください。")
    payment = entry.get("card")
    if type(payment) is not bool:
        raise ValueError("カード支払は true / false を指定してください。")
    kind = entry.get("kind", "regular")
    color = entry.get("color")
    amounts = {}
    fragments = []
    column_colors = {}
    if kind == "amazon_subscription":
        if item.casefold() != "amazon" or not payment:
            raise ValueError("Amazon定期便は項目 Amazon、カード支払いを指定してください。")
        products = entry.get("products")
        if not isinstance(products, list) or not products:
            raise ValueError("Amazon定期便には商品ごとの新価格が必要です。")
        if note:
            raise ValueError("Amazon定期便の備考は products から作ります。")
        for product in products:
            name = nonempty_text(product.get("name"), "商品名")
            category = product.get("category")
            price = product.get(SPEC["amazon_subscription"]["price_field"])
            product_color = product.get("color", "black")
            for rule_key in ("water", "castor_oil"):
                rule = SPEC["amazon_subscription"][rule_key]
                if rule["matches"] in name:
                    if category != rule["category"]:
                        raise ValueError("既定商品のカテゴリが仕様と一致しません。")
                    product_color = rule["color"]
            if category not in CATEGORIES or category == "income" or type(price) is not int or price <= 0:
                raise ValueError("商品ごとに支出カテゴリと正の整数の新価格を指定してください。")
            if product_color not in ("black", "orange"):
                raise ValueError("Amazon商品の色は black / orange を指定してください。")
            amounts[category] = amounts.get(category, 0) + price
            if product_color == "orange" or category not in column_colors:
                column_colors[category] = product_color
            fragments.append((name, product_color))
        total = sum(amounts.values())
        if type(entry.get("card_total")) is not int or entry["card_total"] != total:
            raise ValueError("確認済みのカード合計と各商品の新価格合計が一致しません。")
        if sum(len(name) + 1 for name, _ in fragments) > 32767:
            raise ValueError("Amazon定期便の備考が長すぎます。")
        color = "orange" if "orange" in column_colors.values() else "black"
    elif kind == "regular":
        category = entry.get("category")
        amount = entry.get("amount")
        if category not in CATEGORIES or type(amount) is not int or amount <= 0:
            raise ValueError("カテゴリと正の整数の金額を指定してください。")
        if category == "income" and payment:
            raise ValueError("収入にはカード支出を設定できません。")
        if color is None:
            normalized = normalize("NFKC", note).casefold()
            combined = normalize("NFKC", f"{item} {note}").casefold()
            complete = "complete" in combined or "コンプリート" in combined
            medical = any(keyword in item for keyword in SPEC["colors"]["medical_keywords"])
            alaffia = ("alaffia" in normalized or "カモミール" in normalized) and "シャンプ" in normalized
            if complete:
                color = "complete"
            elif medical:
                color = "medical"
            else:
                color = "orange" if alaffia else "black"
        if color not in COLORS:
            raise ValueError("未対応の文字色です。")
        amounts[category] = amount
        column_colors[category] = color
        total = amount if payment else None
    else:
        raise ValueError("未対応の入力形式です。")
    return day, item, note, amounts, total, color, column_colors, fragments


def find_row(ws):
    transfer = summary_location(ws) - 1
    occupied = [row for row in range(FIRST_ROW, transfer)
                if any(ws.cell(row, col).value is not None or ws.cell(row, col).comment
                       or ws.cell(row, col).hyperlink for col in ENTRY_COLS)]
    row = max(occupied, default=FIRST_ROW - 1) + 1
    if row >= transfer:
        raise ValueError("明細の空行がありません。振込行や集計行には入力できません。")
    if any(isinstance(ws.cell(row, col), MergedCell) or ws.cell(row, col).coordinate in ws.merged_cells
           for col in range(1, 15)):
        raise ValueError("入力行が結合セルと重なっています。")
    return row


def _color(cell, key):
    font = copy(cell.font)
    font.color = copy(COLORS[key])
    cell.font = font


def add_entry(book, entry):
    day, item, note, amounts, total, color, column_colors, fragments = validated_entry(entry)
    name = sheet_for(day)
    if name not in book.sheetnames:
        raise ValueError(f"対象月シートが存在しません: {name}")
    ws = book[name]
    row = find_row(ws)
    date_text = f"{day.month}.{day.day}"
    prior = next((ws.cell(r, 1).value for r in range(row - 1, FIRST_ROW - 1, -1)
                  if ws.cell(r, 1).value not in (None, "")), None)
    if isinstance(prior, date):
        prior = f"{prior.month}.{prior.day}"
    if str(prior) != date_text:
        ws.cell(row, 1, date_text).number_format = "@"
    # Explicit string type keeps approved names/notes that start with '=' as text.
    ws.cell(row, 2, item).data_type = "s"
    _color(ws.cell(row, 2), color)
    for category, amount in amounts.items():
        cell = ws.cell(row, CATEGORIES[category], amount)
        _color(cell, column_colors[category])
    if total is not None:
        _color(ws.cell(row, 12, total), color)
    if fragments:
        note_cell = ws.cell(row, 11)
        _color(note_cell, "black")
        text = CellRichText()
        for index, (name, part_color) in enumerate(fragments):
            if index:
                text.append("、")
            text.append(TextBlock(InlineFont(color=copy(COLORS[part_color])), name))
        note_cell.value = text
    elif note:
        ws.cell(row, 11, note).data_type = "s"
        _color(ws.cell(row, 11), color)
    for col in (10, 14):
        cell, previous = ws.cell(row, col), ws.cell(row - 1, col)
        if cell.value is None:
            if previous.data_type != "f":
                raise ValueError("残金・差額の数式を安全に補完できません。")
            cell.value = Translator(previous.value, origin=previous.coordinate).translate_formula(cell.coordinate)
        elif cell.data_type != "f":
            raise ValueError("残金・差額セルに想定外の値があります。")
    for col in range(1, 15):
        cell = ws.cell(row, col)
        border = copy(cell.border)
        if row == SPEC["entry"]["preserved_double_row"] and border.bottom and border.bottom.style == "double":
            continue
        bottom_color = copy(border.bottom.color) if border.bottom and border.bottom.color else None
        border.bottom = Side(style=SPEC["entry"]["normal_bottom"], color=bottom_color)
        cell.border = border
    return ws.title, row


def receipt_data(book):
    if LEDGER not in book.sheetnames:
        return {}
    ws = book[LEDGER]
    if tuple(cell.value for cell in ws[1]) != LEDGER_HEADERS or ws.sheet_state != "veryHidden":
        raise ValueError("記帳済みレシート管理シートの形式が一致しません。")
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    items = {row[0]: row[1:] for row in rows}
    if len(items) != len(rows) or any(not key or not all(value) for key, value in items.items()):
        raise ValueError("記帳済みレシート管理シートに不正な行があります。")
    return items


def record_receipt(book, identity, entry_hash, sheet, destination):
    if LEDGER not in book.sheetnames:
        ws = book.create_sheet(LEDGER)
        ws.append(LEDGER_HEADERS)
        ws.sheet_state = "veryHidden"
    book[LEDGER].append((identity, entry_hash, sheet, str(destination)))


def receipt_folder(entry, amounts, confirmed):
    products = entry.get("products")
    if products is None:
        return next(iter(amounts)), None
    if not isinstance(products, list) or not products:
        raise ValueError("商品明細は空でない配列を指定してください。")
    rules = SPEC["receipt_storage"]
    counts = {}
    for product in products:
        category = product.get("category")
        if category not in FOLDERS:
            raise ValueError("商品ごとに有効なカテゴリを指定してください。")
        quantity = product.get(rules["quantity_field"])
        if quantity is None:
            return None, "quantity_required"
        if type(quantity) is not int or quantity <= 0:
            raise ValueError("商品の数量は正の整数で指定してください。")
        counts[category] = counts.get(category, 0) + quantity
    highest = max(counts.values())
    tied = {category for category, count in counts.items() if count == highest}
    if len(tied) == 1:
        return next(iter(tied)), None
    if entry.get("kind") == "amazon_subscription":
        return rules["amazon_subscription_tie_category"], None
    if confirmed in tied:
        return confirmed, None
    return None, "tied_category_required"


def receipt_location(root, plan, day, folder):
    source = Path(plan["source"]).resolve()
    if source.parent != root or source.suffix.lower() not in {".jpg", ".jpeg", ".png"}:
        raise ValueError("画像は指定した未入力フォルダー直下の JPG/JPEG/PNG に限定します。")
    if folder not in FOLDERS:
        raise ValueError("確認済みの保管カテゴリを指定してください。")
    start = period(day)
    dest_folder = root / "done" / FOLDERS[folder] / f"{start.year % 100:02d}.{start.month:02d}"
    if dest_folder.resolve() != dest_folder:
        raise ValueError("画像保管先にリンクや別の参照先があります。")
    dest = dest_folder / source.name
    if dest.is_symlink():
        raise ValueError("画像保管先にリンクがあります。")
    return source, dest


def move_receipt(source, dest, identity):
    """Publish without overwrite. A retry can finish an interrupted link/unlink."""
    if not source.exists():
        if dest.is_file() and digest(dest) == identity:
            return "移動済み"
        raise ValueError("記帳済み画像を元フォルダーと保管先で確認できません。")
    if digest(source) != identity:
        raise ValueError("記帳済み画像と元画像が一致しません。")
    dest.parent.mkdir(parents=True, exist_ok=True)
    if not dest.exists():
        os.link(source, dest)
    if not dest.samefile(source) or digest(dest) != identity:
        raise ValueError("保管先に同名ファイルがあります。")
    source.unlink()
    return "移動済み"


def apply_receipt_plan(path, root, plan, *, move=False):
    path = path.resolve(strict=True)
    root = root.resolve(strict=True)
    if (plan.get("version") != 1 or Path(plan["workbook"]).resolve() != path
            or Path(plan["receipt_root"]).resolve() != root):
        raise ValueError("承認票の対象Excelまたは入力フォルダーが一致しません。")
    approved = [(index, record) for index, record in enumerate(plan["receipts"], start=1)
                if record.get("approved") is True]
    pending = len(plan["receipts"]) - len(approved)
    if not approved:
        return {"written": 0, "pending": pending, "moved": 0, "move_pending": 0, "move_errors": 0, "written_locations": []}
    if len({record.get("sha256") for _, record in approved}) != len(approved):
        raise ValueError("承認票に同じ画像が複数あります。")
    result = {"written": 0, "pending": pending, "moved": 0, "move_pending": 0, "move_errors": 0,
              "written_locations": []}
    with workbook_locks([path]):
        book, original = load_snapshot(path)
        try:
            records = receipt_data(book)
            work = []
            for index, record in approved:
                entry = record["entry"]
                day, _, _, amounts, *_ = validated_entry(entry)
                identity = record.get("sha256")
                approved_hash = fingerprint(entry)
                existing = records.get(identity)
                if existing:
                    # Resume the destination fixed at the time of posting.
                    saved_folder = Path(existing[2]).parent.parent.name
                    folder = next((key for key, label in FOLDERS.items() if label == saved_folder), None)
                else:
                    folder, reason = receipt_folder(entry, amounts, record.get("receipt_category"))
                    if folder is None:
                        result["pending"] += 1
                        result["classification_pending"] = result.get("classification_pending", 0) + 1
                        result.setdefault("classification_pending_rows", []).append({"row": index, "reason": reason})
                        continue
                source, dest = receipt_location(root, record, day, folder)
                if existing:
                    if existing != (approved_hash, sheet_for(day), str(dest)):
                        raise ValueError("記帳済み画像の承認内容または移動先が以前の入力と異なります。")
                else:
                    if not source.is_file() or digest(source) != identity:
                        raise ValueError("承認した原本画像を確認できません。")
                    if dest.exists():
                        raise ValueError("保管先に同名ファイルがあります。")
                    sheet, row = add_entry(book, entry)
                    record_receipt(book, identity, approved_hash, sheet, dest)
                    result["written"] += 1
                    result["written_locations"].append({"sheet": sheet, "row": row})
                work.append((source, dest, identity))
            if result["written"]:
                result["backups"] = [str(p) for p in save_verified({path: (book, original)}).values()]
            for source, dest, identity in work:
                if move:
                    try:
                        move_receipt(source, dest, identity)
                        result["moved"] += 1
                    except (OSError, ValueError):
                        result["move_pending"] += 1
                        result["move_errors"] += 1
                elif source.exists():
                    result["move_pending"] += 1
        finally:
            book.close()
    return result
