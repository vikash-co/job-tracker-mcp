"""Creates a workbook with invented data: ``python -m job_tracker_mcp.sample sample.xlsx``."""

import sys
from pathlib import Path

from openpyxl import Workbook

HEADINGS = ["Date", "Time", "Site", "Company", "Role", "Location", "Resume used", "Status", "Notes"]
ROWS = """\
2026-01-05|09:30|LinkedIn|Example Labs|Python Developer|Remote|A|Applied|
2026-01-06|11:00|Naukri|Sample Systems|AI Engineer|Pune|B|Interview done|Round 1 went well
2026-01-08|10:15|Company site|Demo Data Co|Backend Engineer|Delhi|A|Emailed|Wrote to HR
2026-01-09|16:45|Naukri|Placeholder Tech|ML Engineer|Remote|B|Not shortlisted|"""


def create(path: Path) -> None:
    if path.exists():
        raise FileExistsError(f"{path} already exists")
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None  # noqa: S101
    sheet.title = "Applied Log"
    sheet.append(["Job applications (sample data)"])
    sheet.append([])
    for row in [HEADINGS, *(line.split("|") for line in ROWS.splitlines())]:
        sheet.append(row)
    workbook.save(path)


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit("usage: python -m job_tracker_mcp.sample FILE.xlsx")
    create(Path(sys.argv[1]))
