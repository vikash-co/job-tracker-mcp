"""Safe access to the Excel file: locked, backed up and atomic."""

import os
import shutil
import tempfile
import zipfile
from collections.abc import Callable
from datetime import datetime
from pathlib import Path
from typing import TypeVar

from filelock import FileLock, Timeout
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from .config import Settings

T = TypeVar("T")
Row = dict[str, str]

# Field name -> start of the column heading, compared in lower case.
COLUMNS = {
    "date": "date",
    "time": "time",
    "site": "site",
    "company": "company",
    "role": "role",
    "location": "location",
    "resume": "resume",
    "status": "status",
    "notes": "notes",
}
_UNSUPPORTED = ("xl/charts/", "xl/media/", "xl/drawings/", "xl/pivotTables/", "xl/vbaProject")


class TrackerError(Exception):
    """A problem the user can act on. The message is safe to show."""


class Sheet:
    """A worksheet plus the position of its known columns."""

    def __init__(self, worksheet: Worksheet) -> None:
        self._sheet = worksheet
        self.header_row, self._columns = self._find_header(worksheet)

    @staticmethod
    def _find_header(worksheet: Worksheet) -> tuple[int, dict[str, int]]:
        """Titles or blank rows may sit above the headings, so look at the first ten rows."""
        for number, cells in enumerate(worksheet.iter_rows(max_row=10, values_only=True), start=1):
            headings = [str(cell or "").strip().lower() for cell in cells]
            found = {
                field: index
                for field, start in COLUMNS.items()
                if (index := next((i for i, h in enumerate(headings) if h.startswith(start)), None))
                is not None
            }
            if len(found) == len(COLUMNS):
                return number, found
        raise TrackerError(f"No header row with the columns {', '.join(COLUMNS)} was found.")

    def rows(self) -> list[tuple[int, Row]]:
        """Return (row number, values) for every row that names a company."""
        result = []
        for number, cells in enumerate(
            self._sheet.iter_rows(min_row=self.header_row + 1, values_only=True),
            start=self.header_row + 1,
        ):
            row = {
                field: _text(cells[index]) if index < len(cells) else ""
                for field, index in self._columns.items()
            }
            if row["company"]:
                result.append((number, row))
        return result

    def set(self, row_number: int, field: str, value: str) -> None:
        cell = self._sheet.cell(row_number, self._columns[field] + 1)
        cell.value = value
        cell.data_type = "s"  # Text even if it starts with "=": never a formula.

    def append(self, row: Row) -> None:
        number = max((n for n, _ in self.rows()), default=self.header_row) + 1
        for field, value in row.items():
            self.set(number, field, value)


def _text(value: object) -> str:
    if isinstance(value, datetime):
        return value.date().isoformat()
    return "" if value is None else str(value).strip()


class WorkbookFile:
    def __init__(self, settings: Settings) -> None:
        self._path = settings.file.expanduser().resolve()
        self._sheet_name = settings.sheet
        self._backups = settings.backups
        self._max_bytes = settings.max_file_mb * 1024 * 1024
        self._lock_path = self._path.with_name(f".{self._path.name}.lock")
        self._cache: tuple[tuple[int, int], list[Row]] | None = None

    def read(self) -> list[Row]:
        info = self._check()
        version = (info.st_mtime_ns, info.st_size)
        if self._cache is None or self._cache[0] != version:
            _, sheet = self._open()
            self._cache = (version, [row for _, row in sheet.rows()])
        return self._cache[1]

    def write(self, change: Callable[[Sheet], T]) -> T:
        """Apply ``change`` to a fresh copy and save it. Nothing is saved if it raises."""
        try:
            with FileLock(self._lock_path, timeout=10):
                before = self._check()
                self._refuse_unsafe_write()
                workbook, sheet = self._open()
                result = change(sheet)
                self._save(workbook, before)
                return result
        except Timeout:
            raise TrackerError("The tracker is busy. Try again in a moment.") from None
        except PermissionError:
            raise TrackerError("The tracker is open in another program. Close it first.") from None

    def _check(self) -> os.stat_result:
        if self._path.suffix.lower() != ".xlsx":
            raise TrackerError("The tracker must be an .xlsx file.")
        try:
            info = self._path.stat()
        except FileNotFoundError:
            raise TrackerError("The tracker file does not exist. Check JOB_TRACKER_FILE.") from None
        if info.st_size > self._max_bytes:
            raise TrackerError("The tracker file is larger than the configured limit.")
        return info

    def _open(self) -> tuple[Workbook, Sheet]:
        try:
            workbook = load_workbook(self._path)
        except (zipfile.BadZipFile, KeyError, ValueError):
            raise TrackerError("The tracker file is not a readable .xlsx workbook.") from None
        if self._sheet_name not in workbook.sheetnames:
            raise TrackerError(f"The workbook has no sheet named {self._sheet_name!r}.")
        return workbook, Sheet(workbook[self._sheet_name])

    def _refuse_unsafe_write(self) -> None:
        if self._path.with_name(f"~${self._path.name}").exists():
            raise TrackerError("The tracker is open in Excel. Close it first.")
        with zipfile.ZipFile(self._path) as archive:
            if any(name.startswith(_UNSUPPORTED) for name in archive.namelist()):
                raise TrackerError(
                    "The workbook has charts, images, macros or pivot tables that a save would "
                    "drop, so it was not changed."
                )

    def _save(self, workbook: Workbook, before: os.stat_result) -> None:
        folder = self._path.parent / f"{self._path.stem}_backups"
        folder.mkdir(exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
        shutil.copy2(self._path, folder / f"{self._path.stem}-{stamp}.xlsx")

        handle, name = tempfile.mkstemp(suffix=".tmp", dir=self._path.parent)
        os.close(handle)
        temporary = Path(name)
        try:
            workbook.save(temporary)
            shutil.copymode(self._path, temporary)
            now = self._check()
            if (now.st_mtime_ns, now.st_size) != (before.st_mtime_ns, before.st_size):
                raise TrackerError("The tracker was edited meanwhile, so nothing was saved. Retry.")
            os.replace(temporary, self._path)
        finally:
            temporary.unlink(missing_ok=True)

        for old in sorted(folder.glob(f"{self._path.stem}-*.xlsx"))[: -self._backups]:
            old.unlink()
