"""Workbook transaction, period and structural verification for the household ledger."""

from __future__ import annotations

import hashlib
import io
import json
import os
import re
import shutil
import stat
import tempfile
import uuid
from contextlib import ExitStack, contextmanager
from datetime import date, datetime, timedelta
from pathlib import Path
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles.cell_style import StyleArray

SPEC = json.loads(Path(__file__).with_name("field-spec.json").read_text(encoding="utf-8"))
CATEGORIES = {key: ord(item["column"]) - 64 for key, item in SPEC["categories"].items()}
FOLDERS = {key: item["folder"] for key, item in SPEC["categories"].items()}
FIRST_ROW = SPEC["entry"]["first_row"]
ENTRY_COLS = (1, 2, *CATEGORIES.values(), 11, 12)
BACKUP_RETENTION = SPEC["backup_retention"]


def iso_date(value: str) -> date:
    if not isinstance(value, str):
        raise ValueError("日付は YYYY-MM-DD で指定してください。")
    parsed = date.fromisoformat(value)
    if value != parsed.isoformat():
        raise ValueError("日付は YYYY-MM-DD で指定してください。")
    return parsed


def period(day: date) -> date:
    first = day.replace(day=1)
    if day.day < SPEC["period"]["first_day"]:
        first = (first - timedelta(days=1)).replace(day=1)
    return first


def sheet_for(day: date) -> str:
    start = period(day)
    return f'R{start.year - SPEC["period"]["era_base_year"]}.{start.month}'


def digest(path: Path) -> str:
    with path.open("rb") as source:
        return hashlib.file_digest(source, "sha256").hexdigest()


def read_book(path: Path, **kwargs):
    return load_workbook(path, rich_text=True, **kwargs)


def assert_excel_closed(path: Path) -> None:
    owner_file = path.with_name("~$" + path.name)
    if owner_file.exists():
        raise ValueError("対象Excelが開いています。閉じてから再実行してください。")
    if os.name == "nt":
        from ctypes import WinDLL, wintypes

        kernel = WinDLL("kernel32", use_last_error=True)
        probe = kernel.CreateFileW
        probe.argtypes = (wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD,
                          wintypes.LPVOID, wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE)
        probe.restype = wintypes.HANDLE
        handle = probe(str(path), 0x80000000, 0, None, 3, 0, None)
        if handle == wintypes.HANDLE(-1).value:
            raise ValueError("対象Excelを排他的に確認できません。Excelと他の利用を終了してください。")
        close = kernel.CloseHandle
        close.argtypes = (wintypes.HANDLE,)
        close(handle)


def _backup_directory(path: Path) -> Path:
    directory = path.parent.resolve() / SPEC["backup_folder"]
    directory.mkdir(exist_ok=True)
    if directory.resolve() != directory:
        raise ValueError("バックアップフォルダーが別の場所を参照しています。")
    return directory


@contextmanager
def workbook_locks(paths):
    paths = sorted({p.resolve(strict=True) for p in paths})
    with ExitStack() as stack:
        for path in paths:
            assert_excel_closed(path)
        # Workbooks in the same folder share a retention pool.
        for directory in sorted({_backup_directory(path) for path in paths}):
            lock = stack.enter_context((directory / ".kakeibo-backup.lock").open("a+b"))
            lock.seek(0)
            if os.name == "nt":
                import msvcrt
                msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        for path in paths:
            assert_excel_closed(path)
        yield


def back_up(path: Path, expected: str) -> Path:
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
    target = _backup_directory(path) / f"{path.stem}.backup_{stamp}_{uuid.uuid4().hex}{path.suffix}"
    created = False
    try:
        with path.open("rb") as source, target.open("xb") as output:
            created = True
            shutil.copyfileobj(source, output)
            output.flush()
            os.fsync(output.fileno())
        if digest(target) != expected:
            raise ValueError("バックアップの読戻し結果が原本と一致しません。")
        with ZipFile(target) as archive:
            if archive.testzip() is not None:
                raise ValueError("バックアップのExcel構造が壊れています。")
        copy = read_book(target)
        copy.close()
        return target
    except BaseException:
        if created:
            target.unlink(missing_ok=True)
        raise


def _backup_timestamp(timestamp, filename_format, metadata):
    if timestamp is not None:
        try:
            return datetime.strptime(timestamp, filename_format).timestamp()
        except ValueError:
            pass
    if hasattr(metadata, "st_birthtime"):
        return metadata.st_birthtime
    if os.name == "nt":
        # Python 3.11 on Windows exposes creation time as st_ctime.
        return metadata.st_ctime
    raise OSError("バックアップの作成日時を取得できません。")


def _prune_backups(directory: Path, new_backups: set[Path], books: set[Path]):
    targets = SPEC["production_targets"]
    production_books = {Path(targets[key]) for key in ("workbook", "next_year_book")}
    if books & production_books:
        books = books | production_books
    prefixes = {re.escape(book.stem) for book in books
                if book.parent == directory.parent and book.suffix.lower() == ".xlsx"}
    if not prefixes:
        return
    name_pattern = re.compile(
        rf"(?:{'|'.join(sorted(prefixes))})\.backup"
        r"(?:_(?:(?P<current>[0-9]{8}-[0-9]{6}-[0-9]{6})_[0-9a-f]{32}"
        r"|(?:formula_fix_)?(?P<legacy>[0-9]{8}_[0-9]{6})|[0-9]{8}_fix[0-9]+))?\.xlsx",
        re.IGNORECASE,
    )
    candidates = []
    for candidate in directory.iterdir():
        match = name_pattern.fullmatch(candidate.name)
        if not match or any(marker.casefold() in candidate.stem.casefold()
                            for marker in BACKUP_RETENTION["prototype_markers"]):
            continue
        metadata = candidate.lstat()
        if (not stat.S_ISREG(metadata.st_mode)
                or getattr(metadata, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT):
            continue
        candidates.append((candidate, match, metadata))
    keep = BACKUP_RETENTION["keep_latest"]
    if len(candidates) <= keep:
        return

    def timestamp(item):
        _, match, metadata = item
        if match["current"] is not None:
            return _backup_timestamp(match["current"], "%Y%m%d-%H%M%S-%f", metadata)
        return _backup_timestamp(match["legacy"], "%Y%m%d_%H%M%S", metadata)

    expired = sorted(candidates, key=timestamp)[:-keep]
    if any(candidate in new_backups for candidate, _, _ in expired):
        raise ValueError("作成直後のバックアップが保持範囲外です。日時を確認してください。")
    for candidate, _, _ in expired:
        candidate.unlink()


def cell_state(cell):
    comment = (cell.comment.text, cell.comment.author) if cell.comment else None
    link = (cell.hyperlink.target, cell.hyperlink.location) if cell.hyperlink else None
    return (cell.value, cell.data_type, tuple(cell._style or (0,) * 9), comment, link)


def workbook_state(book):
    return {
        ws.title: (
            ws.sheet_state, ws.freeze_panes, str(ws.print_area), ws.print_title_rows,
            ws.print_title_cols, tuple(sorted(str(m) for m in ws.merged_cells.ranges)),
            {cell.coordinate: cell_state(cell) for cell in ws._cells.values()
             if not isinstance(cell, MergedCell) and
             (cell.value is not None or cell.has_style or cell.comment or cell.hyperlink)},
        )
        for ws in book
    }


def preserve_explicit_default_styles(staged, book, zero_id):
    # Excel can assign an all-zero XF explicitly while XF index 0 is customized.
    # openpyxl omits the style attribute on these cells when saving, changing
    # their formatting. Restore the explicit XF in the staged XML.
    by_part = {
        f"xl/worksheets/sheet{index}.xml": {
            cell.coordinate.encode("ascii") for cell in ws._cells.values()
            if not isinstance(cell, MergedCell) and (cell.value is not None or cell.comment or cell.hyperlink)
            and not cell.has_style
        }
        for index, ws in enumerate(book, start=1)
    }
    fd, name = tempfile.mkstemp(dir=staged.parent, suffix=".xlsx", prefix=".kakeibo-style-")
    os.close(fd)
    fixed = Path(name)
    try:
        with ZipFile(staged) as source, ZipFile(fixed, "w") as target:
            for member in source.infolist():
                data = source.read(member)
                coordinates = by_part.get(member.filename)
                if coordinates:
                    style = f' s="{zero_id}"'.encode("ascii")

                    def set_style(match):
                        return match[0] + style if match[1] in coordinates else match[0]

                    data = re.sub(rb'<c r="([A-Z]+[0-9]+)"(?! s=)', set_style, data)
                target.writestr(member, data)
        os.replace(fixed, staged)
    finally:
        fixed.unlink(missing_ok=True)


def stage_verified(path: Path, book):
    expected = workbook_state(book)
    fd, name = tempfile.mkstemp(dir=path.parent, suffix=".xlsx", prefix=".kakeibo-")
    os.close(fd)
    staged = Path(name)
    try:
        zero_id = book._cell_styles.add(StyleArray()) if any(book._cell_styles[0]) else None
        book.save(staged)
        if zero_id is not None:
            preserve_explicit_default_styles(staged, book, zero_id)
        verify = read_book(staged)
        try:
            actual = workbook_state(verify)
            if actual != expected:
                differing = [name for name in expected if actual.get(name) != expected[name]]
                raise ValueError(f"保存後の読戻しが一致しません。対象シート: {', '.join(differing)}")
        finally:
            verify.close()
        return staged
    except BaseException:
        staged.unlink(missing_ok=True)
        raise


def save_verified(changes):
    """Verify backups and staged workbooks before replacing any original."""
    backups = {}
    stages = {}
    replaced = {}
    try:
        for path, (book, original_hash) in changes.items():
            assert_excel_closed(path)
            if digest(path) != original_hash:
                raise ValueError("対象Excelが確認後に変更されました。再プレビューしてください。")
            backups[path] = back_up(path, original_hash)
            stages[path] = stage_verified(path, book)
        for directory in sorted({backup.parent for backup in backups.values()}):
            new_backups = {backup for backup in backups.values() if backup.parent == directory}
            _prune_backups(directory, new_backups, set(backups))
        for path, (_, original_hash) in changes.items():
            assert_excel_closed(path)
            if digest(path) != original_hash:
                raise ValueError("対象Excelが確認後に変更されました。再プレビューしてください。")
            staged_hash = digest(stages[path])
            os.replace(stages[path], path)
            replaced[path] = staged_hash
            if digest(path) != staged_hash:
                raise ValueError("置換後のExcelが検証済みファイルと一致しません。")
    except BaseException:
        for path, staged_hash in reversed(list(replaced.items())):
            try:
                assert_excel_closed(path)
                if digest(path) != staged_hash:
                    raise ValueError("第三者による変更を検出しました。")
                fd, name = tempfile.mkstemp(dir=path.parent, suffix=".xlsx", prefix=".kakeibo-restore-")
                os.close(fd)
                restore = Path(name)
                try:
                    shutil.copyfile(backups[path], restore)
                    os.replace(restore, path)
                finally:
                    restore.unlink(missing_ok=True)
            except (OSError, ValueError) as exc:
                raise RuntimeError(f"自動復旧に失敗しました。バックアップ: {backups[path]}") from exc
        raise
    finally:
        for staged in stages.values():
            staged.unlink(missing_ok=True)
    return backups


def summary_location(ws):
    spec = SPEC["closing"]
    rows = [r for r in range(FIRST_ROW, ws.max_row + 1)
            if ws.cell(r, 2).value == spec["summary_label"]
            and ws.cell(r, 12).value == spec["total_label"]]
    if len(rows) != 1:
        raise ValueError("月シートの残金・合計行を一意に特定できません。")
    return rows[0]


def load_snapshot(path):
    data = path.read_bytes()
    return read_book(io.BytesIO(data)), hashlib.sha256(data).hexdigest()
