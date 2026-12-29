"""Job-tracker operations, independent of MCP."""

import hashlib
from collections import Counter
from collections.abc import Callable, Iterable
from datetime import date, datetime, timedelta
from typing import Literal

from pydantic import BaseModel

from .workbook import Row, Sheet, TrackerError, WorkbookFile

Status = Literal[
    "Applied",
    "Emailed",
    "Assessment done",
    "Interview scheduled",
    "Interview done",
    "Offer",
    "Not shortlisted",
    "Skipped",
    "Closed",
]
WAITING = {"applied", "emailed"}
NOTE_PREVIEW = 200


class Application(BaseModel):
    id: str
    date: str
    time: str
    site: str
    company: str
    role: str
    location: str
    resume: str
    status: str
    notes: str


class SearchResult(BaseModel):
    total: int
    applications: list[Application]


class Stats(BaseModel):
    total: int
    by_status: dict[str, int]
    by_site: dict[str, int]


def _identify(rows: Iterable[Row]) -> list[Application]:
    """Attach a stable ID; exact repeats get a numeric suffix."""
    seen: Counter[str] = Counter()
    applications = []
    for row in rows:
        identity = "\x1f".join(row[f].lower() for f in ("date", "time", "site", "company", "role"))
        key = hashlib.sha256(identity.encode()).hexdigest()[:10]
        seen[key] += 1
        suffix = f"-{seen[key]}" if seen[key] > 1 else ""
        applications.append(Application(id=key + suffix, **row))
    return applications


def _same(a: str, b: str) -> bool:
    return " ".join(a.lower().split()) == " ".join(b.lower().split())


class Tracker:
    def __init__(self, workbook: WorkbookFile, now: Callable[[], datetime] = datetime.now) -> None:
        self._workbook = workbook
        self._now = now

    def search(
        self, query: str, status: str | None, site: str | None, since: date | None, limit: int
    ) -> SearchResult:
        """Every query word must appear somewhere in the record. Newest first."""
        words = query.lower().split()
        matches = [
            a
            for a in _identify(self._workbook.read())
            if (status is None or _same(a.status, status))
            and (site is None or site.lower() in a.site.lower())
            and (since is None or a.date >= since.isoformat())
            and all(w in f"{a.company} {a.role} {a.location} {a.notes}".lower() for w in words)
        ]
        matches.sort(key=lambda a: (a.date, a.time), reverse=True)
        return SearchResult(total=len(matches), applications=[_brief(a) for a in matches[:limit]])

    def get(self, application_id: str) -> Application:
        for application in _identify(self._workbook.read()):
            if application.id == application_id:
                return application
        raise TrackerError("No application has that ID. Search again to get current IDs.")

    def stats(self) -> Stats:
        rows = self._workbook.read()
        return Stats(
            total=len(rows),
            by_status=dict(Counter(r["status"] or "(none)" for r in rows).most_common(20)),
            by_site=dict(Counter(r["site"] or "(none)" for r in rows).most_common(20)),
        )

    def follow_ups(self, days: int, limit: int) -> SearchResult:
        """Still waiting after ``days`` days, oldest first."""
        cutoff = (self._now().date() - timedelta(days=days)).isoformat()
        matches = [
            a
            for a in _identify(self._workbook.read())
            if a.status.lower() in WAITING and a.date and a.date <= cutoff
        ]
        matches.sort(key=lambda a: (a.date, a.time))
        return SearchResult(total=len(matches), applications=[_brief(a) for a in matches[:limit]])

    def add(
        self, *, company: str, role: str, site: str, location: str, status: Status, notes: str
    ) -> Application:
        now = self._now()
        row: Row = {
            "date": now.date().isoformat(),
            "time": now.strftime("%H:%M"),
            "site": site,
            "company": company,
            "role": role,
            "location": location,
            "resume": "",
            "status": status,
            "notes": notes,
        }

        def change(sheet: Sheet) -> Application:
            for existing in _identify(r for _, r in sheet.rows()):
                if _same(existing.company, company) and _same(existing.role, role):
                    raise TrackerError(
                        f"Already tracked as {existing.id} ({existing.date}, {existing.status})."
                    )
            sheet.append(row)
            return _identify(r for _, r in sheet.rows())[-1]

        return self._workbook.write(change)

    def update(self, application_id: str, status: Status | None, note: str) -> Application:
        if status is None and not note:
            raise TrackerError("Give a new status, a note, or both.")

        def change(sheet: Sheet) -> Application:
            rows = sheet.rows()
            applications = _identify(r for _, r in rows)
            index = next((i for i, a in enumerate(applications) if a.id == application_id), None)
            if index is None:
                raise TrackerError("No application has that ID. Search again to get current IDs.")
            number, current = rows[index][0], applications[index]
            if status is not None:
                sheet.set(number, "status", status)
                current.status = status
            if note:
                dated = f"{self._now():%Y-%m-%d}: {note}"
                current.notes = f"{current.notes} | {dated}" if current.notes else dated
                sheet.set(number, "notes", current.notes)
            return current

        return self._workbook.write(change)


def _brief(application: Application) -> Application:
    if len(application.notes) <= NOTE_PREVIEW:
        return application
    return application.model_copy(update={"notes": application.notes[:NOTE_PREVIEW] + "..."})
