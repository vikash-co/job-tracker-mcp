import sys
import threading
import zipfile
from datetime import datetime

import pytest
from mcp import Client, StdioServerParameters
from openpyxl import load_workbook

from job_tracker_mcp.config import Settings
from job_tracker_mcp.sample import create
from job_tracker_mcp.server import build_server
from job_tracker_mcp.tracker import Tracker
from job_tracker_mcp.workbook import TrackerError, WorkbookFile

NOW = datetime(2026, 1, 10, 12, 0)
NEW = {"company": "New Co", "role": "Developer", "site": "LinkedIn"}


@pytest.fixture
def path(tmp_path):
    file = tmp_path / "jobs.xlsx"
    create(file)
    return file


def tracker_for(path, **options) -> Tracker:
    return Tracker(WorkbookFile(Settings(file=path, **options)), now=lambda: NOW)


class OneShotClient:
    """Connects for each call, because a client must be closed by the task that opened it."""

    def __init__(self, server):
        self._server = server

    async def call_tool(self, name, arguments):
        async with Client(self._server) as client:
            return await client.call_tool(name, arguments)


@pytest.fixture
def client(path):
    return OneShotClient(build_server(tracker_for(path), allow_writes=True))


async def ok(client, tool, **arguments):
    result = await client.call_tool(tool, arguments)
    assert not result.is_error, result.content
    return result.structured_content


async def fails(client, tool, **arguments) -> str:
    result = await client.call_tool(tool, arguments)
    assert result.is_error
    return result.content[0].text


async def test_search_filters_and_sorts(client):
    everything = await ok(client, "search_applications")
    assert everything["applications"][0]["company"] == "Placeholder Tech"
    assert everything["total"] == 4
    assert (await ok(client, "search_applications", query="engineer remote"))["total"] == 1
    assert (await ok(client, "search_applications", site="naukri", since="2026-01-07"))[
        "total"
    ] == 1
    limited = await ok(client, "search_applications", limit=1)
    assert (limited["total"], len(limited["applications"])) == (4, 1)


async def test_stats_and_follow_ups(client):
    assert (await ok(client, "application_stats"))["by_site"]["Naukri"] == 2
    waiting = await ok(client, "list_follow_ups", days=2)
    assert [a["company"] for a in waiting["applications"]] == ["Example Labs", "Demo Data Co"]
    assert (await ok(client, "list_follow_ups", days=5))["total"] == 1


async def test_add_then_update_keeps_notes(client, path):
    added = await ok(client, "add_application", **NEW, notes="Referred")
    assert added["date"] == "2026-01-10"
    await ok(client, "update_application", application_id=added["id"], status="Interview scheduled")
    updated = await ok(
        client, "update_application", application_id=added["id"], note="Monday 10 AM"
    )
    assert updated["notes"] == "Referred | 2026-01-10: Monday 10 AM"
    stored = await ok(client, "get_application", application_id=added["id"])
    assert stored == updated
    assert stored["status"] == "Interview scheduled"
    assert load_workbook(path)["Applied Log"]["A1"].value == "Job applications (sample data)"


async def test_duplicates_are_refused(client):
    message = await fails(
        client, "add_application", company=" example  LABS", role="python developer", site="x"
    )
    assert "Already tracked" in message


async def test_formulas_are_stored_as_text(client, path):
    await ok(client, "add_application", **NEW, notes='=HYPERLINK("http://evil","x")')
    cell = load_workbook(path)["Applied Log"].cell(8, 9)
    assert cell.value.startswith("=HYPERLINK")
    with zipfile.ZipFile(path) as archive:
        assert b"<f>" not in archive.read("xl/worksheets/sheet1.xml")


async def test_formula_text_stays_text_after_a_later_save(client, path):
    added = await ok(client, "add_application", **NEW, notes="=1+1")
    await ok(client, "update_application", application_id=added["id"], status="Offer")
    with zipfile.ZipFile(path) as archive:
        assert b"<f>" not in archive.read("xl/worksheets/sheet1.xml")


@pytest.mark.parametrize(
    ("tool", "arguments"),
    [
        ("add_application", NEW | {"company": ""}),
        ("add_application", NEW | {"notes": "x" * 1001}),
        ("add_application", NEW | {"notes": "bad\x07"}),
        ("add_application", NEW | {"status": "Hired!!"}),
        ("get_application", {"application_id": "../../etc/passwd"}),
        ("get_application", {"application_id": "0123456789"}),
        ("update_application", {"application_id": "0123456789", "status": "Offer"}),
        ("search_applications", {"limit": 1000}),
    ],
)
async def test_bad_input_changes_nothing(client, path, tool, arguments):
    before = path.read_bytes()
    await fails(client, tool, **arguments)
    assert path.read_bytes() == before


async def test_write_tools_are_hidden_by_default(path):
    async with Client(build_server(tracker_for(path), allow_writes=False)) as client:
        tools = (await client.list_tools()).tools
        assert {t.name for t in tools} == {
            "search_applications",
            "get_application",
            "application_stats",
            "list_follow_ups",
        }
        assert all(t.annotations.read_only_hint for t in tools)


def add(tracker, company="New Co"):
    return tracker.add(
        company=company, role="Dev", site="x", location="", status="Applied", notes=""
    )


def test_backups_are_kept_and_pruned(path):
    tracker = tracker_for(path, backups=2)
    for index in range(4):
        add(tracker, f"Company {index}")
    backups = sorted((path.parent / "jobs_backups").iterdir())
    assert len(backups) == 2
    assert tracker_for(backups[-1]).stats().total == 7


def test_refuses_to_write_while_excel_has_it_open(path):
    path.with_name("~$jobs.xlsx").touch()
    with pytest.raises(TrackerError, match="open in Excel"):
        add(tracker_for(path))


def test_refuses_to_drop_charts(path):
    with zipfile.ZipFile(path, "a") as archive:
        archive.writestr("xl/charts/chart1.xml", "<c/>")
    with pytest.raises(TrackerError, match="charts"):
        add(tracker_for(path))
    assert tracker_for(path).stats().total == 4


def test_failed_save_leaves_the_original(path, monkeypatch):
    before = path.read_bytes()

    def fail(*_):
        raise OSError("disk full")

    monkeypatch.setattr("openpyxl.workbook.workbook.Workbook.save", fail)
    with pytest.raises(OSError, match="disk full"):
        add(tracker_for(path))
    assert path.read_bytes() == before
    assert not list(path.parent.glob("*.tmp"))


def test_a_manual_edit_during_a_write_is_not_overwritten(path):
    def edited_meanwhile(sheet):
        workbook = load_workbook(path)
        workbook["Applied Log"].append(["2026-01-10", "", "x", "Typed by hand", "Dev"])
        workbook.save(path)
        sheet.append({"company": "From server"})

    with pytest.raises(TrackerError, match="edited meanwhile"):
        WorkbookFile(Settings(file=path)).write(edited_meanwhile)
    companies = [a.company for a in tracker_for(path).search("", None, None, None, 9).applications]
    assert "Typed by hand" in companies


def test_parallel_writers_lose_nothing(path):
    threads = [
        threading.Thread(target=add, args=(tracker_for(path), f"Company {i}")) for i in range(6)
    ]
    for thread in threads:
        thread.start()
    for thread in threads:
        thread.join()
    assert tracker_for(path).stats().total == 10


def test_cache_notices_manual_edits(path):
    tracker = tracker_for(path)
    assert tracker.stats().total == 4
    add(tracker_for(path))
    assert tracker.stats().total == 5


def test_ids_survive_sorting_and_repeats_differ(path):
    before = {a.id for a in tracker_for(path).search("", None, None, None, 50).applications}
    workbook = load_workbook(path)
    sheet = workbook["Applied Log"]
    rows = [[c.value for c in row] for row in sheet.iter_rows(min_row=4)]
    sheet.delete_rows(4, len(rows))
    for row in [*reversed(rows), rows[0]]:
        sheet.append(row)
    workbook.save(path)
    after = [a.id for a in tracker_for(path).search("", None, None, None, 50).applications]
    assert len(set(after)) == 5
    assert before < set(after)


@pytest.mark.parametrize("name", ["missing.xlsx", "notes.txt", "broken.xlsx"])
def test_unusable_files_give_clear_errors(tmp_path, name):
    if name != "missing.xlsx":
        (tmp_path / name).write_text("not a workbook")
    with pytest.raises(TrackerError) as error:
        tracker_for(tmp_path / name).stats()
    assert str(tmp_path) not in str(error.value)


async def test_real_process_over_stdio(path):
    server = StdioServerParameters(
        command=sys.executable,
        args=["-m", "job_tracker_mcp.server"],
        env={"JOB_TRACKER_FILE": str(path), "JOB_TRACKER_ALLOW_WRITES": "true"},
    )
    async with Client(server) as client:
        assert len((await client.list_tools()).tools) == 6
        assert (await ok(client, "add_application", **NEW))["company"] == "New Co"
