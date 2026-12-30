import contextlib
import io
import json
import os
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from datetime import date
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Side
from openpyxl.styles.cell_style import StyleArray

import kakeibo_auto as manual
import kakeibo_entries as entries
import kakeibo_month_end as closing
import kakeibo_workbook as workbook
import receipt_to_kakeibo as ocr


def make_month(ws, last=6, blanks=2, carry=None):
    ws["M5"] = "先月から繰り越し"
    ws["N5"] = carry
    ws["J5"] = 0
    ws.cell(6, 1, "12.20" if ws.title.endswith(".12") else "1.20")
    ws.cell(6, 2, "架空項目")
    ws.cell(6, 3, 30)
    ws.cell(6, 12, 30)
    if last > 6:
        ws.cell(last, 2, "架空の月末明細")
    transfer = last + blanks + 1
    summary = transfer + 1
    ws.cell(transfer, 13, 100)
    ws.cell(summary, 2, "残金")
    ws.cell(summary, 12, "合計")
    ws.cell(summary, 13, f"=SUM(M6:M{transfer})")
    ws.cell(summary, 14, f"=SUM(N5:N{transfer})")
    ws.cell(summary + 1, 2, "合計")
    ws.cell(summary + 1, 3, f"=SUM(C6:C{summary})")
    for r in range(6, summary + 1):
        ws.cell(r, 10, f"=J{r-1}-SUM(C{r}:H{r})+I{r}")
        if r < summary:
            ws.cell(r, 14, f"=M{r}-L{r}")
    return summary


def make_file(path, sheet="R8.12", blanks=3, last=6, next_sheet=None, next_value=None):
    book = Workbook()
    book.active.title = sheet
    summary = make_month(book.active, last, blanks)
    if next_sheet:
        make_month(book.create_sheet(next_sheet), carry=next_value)
    book.save(path)
    return summary


def excel_calculated_cache(path, addr, value):
    """Set the cached result for a synthetic test input as Excel would."""
    namespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    output = io.BytesIO()
    with ZipFile(path) as source, ZipFile(output, "w") as target:
        for name in source.namelist():
            data = source.read(name)
            if name == "xl/worksheets/sheet1.xml":
                xml = ET.fromstring(data)
                value_node = xml.find(f".//{{{namespace}}}c[@r='{addr}']/{{{namespace}}}v")
                value_node.text = str(value)
                data = ET.tostring(xml, encoding="utf-8")
            target.writestr(name, data)
    path.write_bytes(output.getvalue())


def entry(day="2026-12-20"):
    return {"date": day, "item": "架空の購入", "category": "food", "amount": 50, "card": True}


class KakeiboTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="kakeibo-synthetic-")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.path = self.root / "synthetic.xlsx"
        make_file(self.path)
        self.receipts = self.root / "inbox"
        self.receipts.mkdir()

    def image_plan(self, approvals):
        plan = {"version": 1, "workbook": str(self.path), "receipt_root": str(self.receipts), "receipts": []}
        for i, approved in enumerate(approvals):
            image = self.receipts / f"fake{i}.png"
            image.write_bytes(f"synthetic image bytes {i}".encode())
            plan["receipts"].append({"source": str(image), "sha256": workbook.digest(image),
                                     "approved": approved, "entry": entry()})
        return plan

    def closing_file(self, blanks=3, next_value=None, cached=True):
        summary = make_file(self.path, "R8.11", blanks=blanks, next_sheet="R8.12", next_value=next_value)
        if cached:
            excel_calculated_cache(self.path, f"N{summary}", 70)
        return summary

    def approve_close(self):
        preview = closing.run(self.path, "R8.11", today=date(2026, 12, 19))
        return closing.run(self.path, "R8.11", approval=preview["approval_token"], today=date(2026, 12, 19))

    def test_boundary_twentieth(self):
        self.assertEqual(workbook.sheet_for(date(2026, 12, 19)), "R8.11")
        self.assertEqual(workbook.sheet_for(date(2026, 12, 20)), "R8.12")
        self.assertEqual(workbook.sheet_for(date(2027, 1, 19)), "R8.12")
        self.assertEqual(workbook.sheet_for(date(2027, 1, 20)), "R9.1")

    def test_leap_and_impossible_dates(self):
        self.assertEqual(workbook.iso_date("2028-02-29"), date(2028, 2, 29))
        for invalid in ("2027-02-29", "2026-04-31", "20261220", "2026-12-32"):
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                workbook.iso_date(invalid)

    def test_manual_default_preview_and_wrong_approval(self):
        original = workbook.digest(self.path)
        self.assertTrue(manual.run(self.path, entry())["preview"])
        with self.assertRaisesRegex(ValueError, "承認コード"):
            manual.run(self.path, entry(), "unapproved")
        self.assertEqual(workbook.digest(self.path), original)
        self.assertFalse((self.root / "バックアップ").exists())

    def test_manual_confirmed_same_day_and_backup(self):
        original = workbook.digest(self.path)
        preview = manual.run(self.path, entry())
        result = manual.run(self.path, entry(), preview["approval_token"])
        restored = workbook.read_book(self.path)
        self.assertIsNone(restored["R8.12"]["A7"].value)
        self.assertEqual(restored["R8.12"]["E7"].value, 50)
        self.assertEqual(restored["R8.12"]["L7"].value, 50)
        self.assertEqual(workbook.digest(Path(result["backup"])), original)

    def test_cli_preview_with_old_automatic_flags(self):
        original = workbook.digest(self.path)
        with patch.object(sys, "argv", ["receipt_to_kakeibo.py", "--file", str(self.path),
                                        "--image-dir", str(self.receipts), "--auto-store", "--non-interactive"]):
            with contextlib.redirect_stdout(io.StringIO()) as output:
                self.assertEqual(ocr.main(), 0)
        self.assertEqual(json.loads(output.getvalue())["receipts"], [])
        self.assertEqual(workbook.digest(self.path), original)

    def test_no_approved_receipts(self):
        original = workbook.digest(self.path)
        result = entries.apply_receipt_plan(self.path, self.receipts, self.image_plan([False]), move=True)
        self.assertEqual((result["written"], result["pending"], result["moved"]), (0, 1, 0))
        self.assertEqual(workbook.digest(self.path), original)
        self.assertTrue((self.receipts / "fake0.png").exists())

    def test_only_approved_receipts_are_applied(self):
        result = entries.apply_receipt_plan(self.path, self.receipts, self.image_plan([False, True]), move=True)
        self.assertEqual((result["written"], result["pending"], result["moved"]), (1, 1, 1))
        self.assertTrue((self.receipts / "fake0.png").exists())
        self.assertTrue((self.receipts / "done" / "食費" / "26.12" / "fake1.png").is_file())
        self.assertEqual(len(entries.receipt_data(workbook.read_book(self.path))), 1)

    def test_move_failure_retry_does_not_append(self):
        plan = self.image_plan([True])
        with patch("kakeibo_entries.os.link", side_effect=OSError("simulated link error")):
            first = entries.apply_receipt_plan(self.path, self.receipts, plan, move=True)
        after_save = workbook.digest(self.path)
        final = entries.apply_receipt_plan(self.path, self.receipts, plan, move=True)
        self.assertEqual((first["written"], first["move_pending"]), (1, 1))
        self.assertEqual((final["written"], final["move_pending"]), (0, 0))
        self.assertEqual(workbook.digest(self.path), after_save)

    def test_receipt_changed_after_approval(self):
        plan = self.image_plan([True])
        (self.receipts / "fake0.png").write_bytes(b"changed")
        original = workbook.digest(self.path)
        with self.assertRaisesRegex(ValueError, "原本画像"):
            entries.apply_receipt_plan(self.path, self.receipts, plan, move=True)
        self.assertEqual(workbook.digest(self.path), original)

    def test_backup_cannot_be_created(self):
        preview = manual.run(self.path, entry())
        original = workbook.digest(self.path)
        (self.root / "バックアップ").write_bytes(b"not a directory")
        with self.assertRaises(OSError):
            manual.run(self.path, entry(), preview["approval_token"])
        self.assertEqual(workbook.digest(self.path), original)

    def test_backup_unreadable_stops_before_replacement(self):
        preview = manual.run(self.path, entry())
        original = workbook.digest(self.path)
        directory = self.root / workbook.SPEC["backup_folder"]
        directory.mkdir()
        previous = {directory / f"synthetic.backup_2000010{day}_120000.xlsx" for day in range(1, 6)}
        for backup in previous:
            backup.touch()
        with patch("kakeibo_workbook.ZipFile", side_effect=OSError("cannot read backup")):
            with self.assertRaises(OSError):
                manual.run(self.path, entry(), preview["approval_token"])
        self.assertEqual(workbook.digest(self.path), original)
        self.assertEqual(set(directory.glob("*.xlsx")), previous)

    def test_backups_are_unique(self):
        original = workbook.digest(self.path)
        a = workbook.back_up(self.path, original)
        b = workbook.back_up(self.path, original)
        self.assertNotEqual(a, b)
        self.assertEqual(workbook.digest(a), workbook.digest(b))

    def test_save_keeps_first_five_backups_and_removes_only_oldest_on_sixth(self):
        make_file(self.path, blanks=9)
        directory = self.root / workbook.SPEC["backup_folder"]
        created = []
        for count in range(1, 7):
            approval = manual.run(self.path, entry())["approval_token"]
            result = manual.run(self.path, entry(), approval)
            created.append(Path(result["backup"]))
            self.assertEqual(set(directory.glob("*.xlsx")), set(created[-5:]), f"After backup {count}")

    @unittest.skipUnless(os.name == "nt", "Windows file creation time test")
    def test_backup_age_uses_named_timestamp_or_creation_time(self):
        directory = self.root / workbook.SPEC["backup_folder"]
        directory.mkdir()
        oldest = directory / "synthetic.backup_formula_fix_20000101_120000.xlsx"
        retained = {directory / f"synthetic.backup_2000010{day}_120000.xlsx" for day in range(2, 5)}
        undated = directory / "synthetic.backup_20000101_fix27.xlsx"
        protected = {directory / name for name in (
            "synthetic.xlsx", "synthetic.backup_試作_20000101_010000.xlsx",
            "synthetic.backup_20000101_010000_prototype.xlsx", "synthetic.backup_20000101_010000.xls",
            "another.backup_20000101_010000.xlsx", "バックアップ一覧.md",
            "synthetic.backup_notes.xlsx",
        )}
        for path in retained | protected | {oldest, undated}:
            path.touch()
        os.utime(undated, (347155200, 347155200))  # Old modification time, recent creation time.
        nested = directory / "nested" / oldest.name
        nested.parent.mkdir()
        nested.touch()

        approval = manual.run(self.path, entry())["approval_token"]
        result = manual.run(self.path, entry(), approval)
        self.assertFalse(oldest.exists())
        self.assertEqual(set(directory.iterdir()), retained | protected | {
            undated, nested.parent, Path(result["backup"]), directory / ".kakeibo-backup.lock",
        })
        self.assertTrue(nested.is_file())

    def test_production_years_share_retention_pool(self):
        directory = self.root / workbook.SPEC["backup_folder"]
        directory.mkdir()
        prior_year = self.root / "prior.xlsx"
        current_year = self.root / "current.xlsx"
        make_file(current_year)
        old = [directory / f"prior.backup_2000010{day}_120000.xlsx" for day in range(1, 6)]
        for path in old:
            path.touch()
        targets = {"workbook": str(prior_year), "next_year_book": str(current_year)}
        with patch.dict(workbook.SPEC, production_targets=targets):
            approval = manual.run(self.path, entry())["approval_token"]
            trial_backup = Path(manual.run(self.path, entry(), approval)["backup"])
            self.assertTrue(all(path.is_file() for path in old))

            approval = manual.run(current_year, entry())["approval_token"]
            new_backup = Path(manual.run(current_year, entry(), approval)["backup"])
        self.assertEqual(set(directory.glob("*.xlsx")), set(old[1:]) | {new_backup, trial_backup})

    def test_open_excel_stops_before_backup(self):
        preview = manual.run(self.path, entry())
        self.path.with_name("~$" + self.path.name).touch()
        with self.assertRaisesRegex(ValueError, "開いています"):
            manual.run(self.path, entry(), preview["approval_token"])
        self.assertFalse((self.root / "バックアップ").exists())

    @unittest.skipUnless(os.name == "nt", "Windows file-sharing test")
    def test_platform_exclusive_probe_refuses_open_workbook(self):
        from ctypes import WinDLL, wintypes

        token = manual.run(self.path, entry())["approval_token"]
        kernel = WinDLL("kernel32", use_last_error=True)
        open_handle = kernel.CreateFileW
        open_handle.argtypes = (wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD,
                                wintypes.LPVOID, wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE)
        open_handle.restype = wintypes.HANDLE
        close_handle = kernel.CloseHandle
        close_handle.argtypes = (wintypes.HANDLE,)
        # Permit normal reads, as Excel does, while denying an exclusive probe.
        handle = open_handle(str(self.path), 0x80000000, 1, None, 3, 0, None)
        self.assertNotEqual(handle, wintypes.HANDLE(-1).value)
        try:
            with self.assertRaises(ValueError):
                manual.run(self.path, entry(), token)
        finally:
            close_handle(handle)
        self.assertFalse((self.root / workbook.SPEC["backup_folder"]).exists())

    def test_zero_style_does_not_inherit_modified_default_xf(self):
        book = workbook.read_book(self.path)
        ws = book.active
        book._cell_styles[0][5] = book._alignments.add(Alignment(vertical="center"))
        ws["P55"] = "style probe"
        ws["P55"]._style = StyleArray()
        stage = workbook.stage_verified(self.path, book)
        persisted = workbook.read_book(stage)
        self.assertIsNone(persisted.active["P55"].alignment.vertical)

    def test_rich_comment_and_borders_survive(self):
        make_file(self.path, last=19)
        book = workbook.read_book(self.path)
        ws = book["R8.12"]
        ws["K6"] = CellRichText(["通常", TextBlock(InlineFont(color="FFFF6600"), "指定色")])
        ws["K6"].comment = Comment("架空コメント", "tester")
        for col in ("K", "L"):
            for row in (20, 21):
                ws[f"{col}{row}"].border = Border(bottom=Side(style="double"))
        book.save(self.path)
        for i in range(2):
            preview = manual.run(self.path, entry())
            manual.run(self.path, entry(), preview["approval_token"])
        persisted = workbook.read_book(self.path)["R8.12"]
        self.assertEqual(persisted["K6"].value[1].font.color.rgb, "FFFF6600")
        self.assertEqual(persisted["K6"].comment.text, "架空コメント")
        self.assertEqual(persisted["L20"].border.bottom.style, "double")
        self.assertEqual(persisted["L21"].border.bottom.style, "thin")

    def test_closed_sheet_without_room_does_not_overwrite(self):
        make_file(self.path, blanks=0)
        with self.assertRaisesRegex(ValueError, "空行"):
            manual.run(self.path, entry())

    def test_amazon_subscribed_products_use_new_price_and_colors(self):
        order = {"date": "2026-12-20", "item": "Amazon", "card": True, "kind": "amazon_subscription",
                 "card_total": 350, "products": [{"name": "天然水", "category": "food", "new_price": 100},
                                               {"name": "ひまし油", "category": "supplies", "new_price": 250}]}
        preview = manual.run(self.path, order)
        manual.run(self.path, order, preview["approval_token"])
        ws = workbook.read_book(self.path)["R8.12"]
        self.assertEqual((ws["E7"].value, ws["F7"].value, ws["L7"].value), (100, 250, 350))
        self.assertEqual(ws["K7"].value[0].font.color.rgb, "FF000000")
        self.assertEqual(ws["K7"].value[2].font.color.theme, 9)

    def test_receipt_storage_amazon_tie_goes_to_supplies(self):
        plan = self.image_plan([True])
        plan["receipts"][0]["entry"] = {
            "date": "2026-12-20", "item": "Amazon", "card": True, "kind": "amazon_subscription",
            "card_total": 3, "products": [
                {"name": "天然水", "category": "food", "new_price": 1, "quantity": 1},
                {"name": "ひまし油", "category": "supplies", "new_price": 2, "quantity": 1},
            ],
        }
        result = entries.apply_receipt_plan(self.path, self.receipts, plan, move=True)
        self.assertEqual((result["written"], result["pending"], result["moved"]), (1, 0, 1))
        self.assertTrue((self.receipts / "done" / "備品" / "26.12" / "fake0.png").is_file())
        ws = workbook.read_book(self.path)["R8.12"]
        self.assertEqual((ws["E7"].value, ws["F7"].value, ws["L7"].value), (1, 2, 3))
        self.assertEqual(ws["K7"].value[0].font.color.rgb, "FF000000")
        self.assertEqual(ws["K7"].value[2].font.color.theme, 9)

    def test_receipt_storage_amazon_majority_uses_quantity_not_price(self):
        plan = self.image_plan([True])
        plan["receipts"][0]["entry"] = {
            "date": "2026-12-20", "item": "Amazon", "card": True, "kind": "amazon_subscription",
            "card_total": 110, "products": [
                {"name": "天然水", "category": "food", "new_price": 10, "quantity": 2},
                {"name": "ひまし油", "category": "supplies", "new_price": 100, "quantity": 1},
            ],
        }
        result = entries.apply_receipt_plan(self.path, self.receipts, plan, move=True)
        self.assertEqual((result["written"], result["pending"], result["moved"]), (1, 0, 1))
        self.assertTrue((self.receipts / "done" / "食費" / "26.12" / "fake0.png").is_file())
        ws = workbook.read_book(self.path)["R8.12"]
        self.assertEqual((ws["E7"].value, ws["F7"].value, ws["L7"].value), (10, 100, 110))

    def test_receipt_storage_regular_sums_multiple_product_lines(self):
        plan = self.image_plan([True])
        plan["receipts"][0]["entry"].update(category="supplies", products=[
            {"category": "food", "quantity": 1},
            {"category": "food", "quantity": 1},
            {"category": "supplies", "quantity": 1},
        ])
        result = entries.apply_receipt_plan(self.path, self.receipts, plan, move=True)
        self.assertEqual((result["written"], result["pending"], result["moved"]), (1, 0, 1))
        self.assertTrue((self.receipts / "done" / "食費" / "26.12" / "fake0.png").is_file())
        ws = workbook.read_book(self.path)["R8.12"]
        self.assertEqual(ws["F7"].value, 50)
        self.assertIsNone(ws["E7"].value)

    def test_receipt_storage_regular_tie_holds_only_that_receipt(self):
        plan = self.image_plan([True, True])
        record = plan["receipts"][0]
        record["entry"]["products"] = [{"category": "food", "quantity": 1},
                                       {"category": "supplies", "quantity": 1}]
        record["receipt_category"] = "hobby"
        result = entries.apply_receipt_plan(self.path, self.receipts, plan, move=True)
        self.assertEqual((result["written"], result["pending"], result["moved"]), (1, 1, 1))
        self.assertEqual(result["classification_pending_rows"], [{"row": 1, "reason": "tied_category_required"}])
        self.assertTrue((self.receipts / "fake0.png").exists())
        record["receipt_category"] = "supplies"
        result = entries.apply_receipt_plan(self.path, self.receipts, plan, move=True)
        self.assertEqual((result["written"], result["pending"]), (1, 0))
        self.assertTrue((self.receipts / "done" / "備品" / "26.12" / "fake0.png").is_file())

    def test_receipt_storage_missing_quantity_preserves_fresh_workbook(self):
        plan = self.image_plan([True])
        plan["receipts"][0]["entry"]["products"] = [{"category": "food"}, {"category": "supplies", "quantity": 1}]
        original = workbook.digest(self.path)
        result = entries.apply_receipt_plan(self.path, self.receipts, plan, move=True)
        self.assertEqual((result["written"], result["pending"], result["moved"]), (0, 1, 0))
        self.assertEqual(result["classification_pending_rows"], [{"row": 1, "reason": "quantity_required"}])
        self.assertEqual(workbook.digest(self.path), original)
        self.assertTrue((self.receipts / "fake0.png").exists())

    def test_receipt_storage_rejects_nonpositive_or_noninteger_quantity(self):
        for quantity in (0, -1, 1.5, True):
            with self.subTest(quantity=quantity), self.assertRaises(ValueError):
                entries.receipt_folder({"products": [{"category": "food", "quantity": quantity}]}, {"food": 50}, None)

    def test_complete_and_alaffia_existing_color_rules(self):
        book = workbook.read_book(self.path)
        complete = {**entry(), "item": "complete", "category": "other", "note": "test"}
        alaffia = {**entry(), "item": "iHerb", "category": "supplies", "note": "Alaffia シャンプー"}
        entries.add_entry(book, complete)
        entries.add_entry(book, alaffia)
        ws = book["R8.12"]
        self.assertTrue(all(ws[cell].font.color.theme == 5 for cell in ("B7", "H7", "K7", "L7")))
        self.assertTrue(all(ws[cell].font.color.theme == 9 for cell in ("B8", "F8", "K8", "L8")))

    def test_close_preserves_upper_lower_memo_and_formula(self):
        summary = self.closing_file(7, cached=False)
        book = workbook.read_book(self.path)
        ws = book["R8.11"]
        ws["P7"], ws["Q7"] = "上側メモ", 10
        ws["P8"], ws["Q8"] = "上側計", "=SUM(Q7:Q7)"
        ws["P11"], ws["Q11"] = "下側メモ", 20
        ws["P12"], ws["Q12"] = "下側計", "=SUM(Q11:Q11)"
        ws["P12"].comment = Comment("架空メモ", "tester")
        book.save(self.path)
        excel_calculated_cache(self.path, f"N{summary}", 70)
        original = workbook.digest(self.path)
        dry = closing.run(self.path, "R8.11", today=date(2026, 12, 19))
        self.assertEqual(dry["right_blocks_same_rows"], [(7, 8), (11, 12)])
        self.assertEqual(workbook.digest(self.path), original)
        self.approve_close()
        finished = workbook.read_book(self.path)
        ws = finished["R8.11"]
        self.assertEqual(ws["Q8"].value, "=SUM(Q7:Q7)")
        self.assertEqual(ws["Q12"].value, "=SUM(Q11:Q11)")
        self.assertEqual(ws["P12"].comment.text, "架空メモ")
        self.assertEqual(ws["N10"].value, "=SUM(N5:N9)")
        self.assertEqual(finished["R8.12"]["N5"].value, 70)

    def assert_two_blanks(self, count):
        self.closing_file(count)
        self.approve_close()
        ws = workbook.read_book(self.path)["R8.11"]
        self.assertEqual(workbook.summary_location(ws) - 1, 9)
        self.assertIsNone(ws["M7"].value)
        self.assertIsNone(ws["M8"].value)
        self.assertEqual(ws["M9"].value, 100)
        self.assertEqual(ws["N10"].value, "=SUM(N5:N9)")

    def test_close_zero_blanks(self):
        self.assert_two_blanks(0)

    def test_close_one_blank(self):
        self.assert_two_blanks(1)

    def test_close_two_blanks(self):
        self.assert_two_blanks(2)

    def test_close_stops_when_merge_collides(self):
        summary = self.closing_file(5, cached=False)
        book = workbook.read_book(self.path)
        book["R8.11"].merge_cells("K9:P9")
        book.save(self.path)
        excel_calculated_cache(self.path, f"N{summary}", 70)
        with self.assertRaisesRegex(ValueError, "結合セル"):
            closing.run(self.path, "R8.11", today=date(2026, 12, 19))

    def test_close_rejects_mismatching_n5(self):
        self.closing_file(next_value=77)
        with self.assertRaisesRegex(ValueError, "次月N5"):
            closing.run(self.path, "R8.11", today=date(2026, 12, 19))
        self.assertEqual(workbook.read_book(self.path)["R8.12"]["N5"].value, 77)

    def test_close_rejects_missing_calculation(self):
        self.closing_file(cached=False)
        with self.assertRaisesRegex(ValueError, "Excel計算結果"):
            closing.run(self.path, "R8.11", today=date(2026, 12, 19))

    def test_confirmed_n5_replacement_requires_fresh_token(self):
        self.closing_file(next_value=77)
        dry = closing.run(self.path, "R8.11", replace_carry=True, today=date(2026, 12, 19))
        with self.assertRaises(ValueError):
            closing.run(self.path, "R8.11", approval="wrong", replace_carry=True, today=date(2026, 12, 19))
        closing.run(self.path, "R8.11", approval=dry["approval_token"], replace_carry=True,
                    today=date(2026, 12, 19))
        self.assertEqual(workbook.read_book(self.path)["R8.12"]["N5"].value, 70)

    def test_year_close_no_target_or_before_cutoff(self):
        with self.assertRaisesRegex(ValueError, "締め日前"):
            closing.run(self.path, "R8.12", today=date(2026, 12, 30))
        with self.assertRaisesRegex(ValueError, "次年の別Excel"):
            closing.run(self.path, "R8.12", today=date(2027, 1, 19))
        target = self.root / "future.xlsx"
        make_file(target, "R8.1")
        with self.assertRaisesRegex(ValueError, "繰り越し先シート"):
            closing.run(self.path, "R8.12", target, today=date(2027, 1, 19))

    def test_year_close_updates_only_approved_separate_copies(self):
        summary = make_file(self.path, "R8.12", blanks=4)
        excel_calculated_cache(self.path, f"N{summary}", 70)
        target = self.root / "future.xlsx"
        make_file(target, "R9.1")
        dry = closing.run(self.path, "R8.12", target, today=date(2027, 1, 19))
        self.assertEqual(dry["carry_to"], "R9.1!N5")
        result = closing.run(self.path, "R8.12", target, dry["approval_token"], today=date(2027, 1, 19))
        self.assertEqual(result["saved_workbooks"], 2)
        self.assertEqual(workbook.read_book(target)["R9.1"]["N5"].value, 70)
        self.assertEqual(workbook.summary_location(workbook.read_book(self.path)["R8.12"]), 10)


if __name__ == "__main__":
    unittest.main()
