# job-tracker-mcp

An [MCP](https://modelcontextprotocol.io) server that lets an AI assistant search and update an
Excel job tracker, without risking the file.

> "Which Naukri applications have had no reply for a week?"
> "Add Example Labs, Python Developer, applied on LinkedIn."

## Safety
- **Read-only by default.** Write tools do not exist until you turn them on.
- **One file.** The path comes from your configuration; no tool accepts a path.
- **No data loss.** Saves are locked, backed up and atomic. There is no delete tool, and notes are
  appended rather than replaced.
- **No formula injection.** Text such as `=HYPERLINK(...)` is stored as plain text.
- **Local only.** It talks over stdio and opens no network port.

## Tools
| Tool | Access | Purpose |
|---|---|---|
| `search_applications` | read | Filter by words, status, site and date |
| `get_application` | read | Full record with notes |
| `application_stats` | read | Counts by status and site |
| `list_follow_ups` | read | Still waiting after N days |
| `add_application` | write | Add a row; refuses duplicates |
| `update_application` | write | Set status, append a dated note |

## Try it
Needs [uv](https://docs.astral.sh/uv/).

```bash
uv sync
uv run python -m job_tracker_mcp.sample sample.xlsx   # invented data
```

Register it with Claude Code, using absolute paths:

```bash
claude mcp add job-tracker \
  -e JOB_TRACKER_FILE=/path/to/sample.xlsx \
  -- uv run --directory /path/to/job-tracker-mcp job-tracker-mcp
```

| Variable | Default | Meaning |
|---|---|---|
| `JOB_TRACKER_FILE` | required | Path to the `.xlsx` file |
| `JOB_TRACKER_SHEET` | `Applied Log` | Sheet name |
| `JOB_TRACKER_ALLOW_WRITES` | `false` | Enables the two write tools |
| `JOB_TRACKER_BACKUPS` | `10` | Backups to keep |

The sheet needs these headings, in any order, within its first ten rows: Date, Time, Site, Company,
Role, Location, Resume, Status, Notes. Dates are `YYYY-MM-DD`.

## Test it
```bash
uv run pytest
```
The tests cover crashes during save, parallel writers, files open in Excel, hostile input, and a real
server process over stdio.

## Docs
[Design (HLD and LLD)](docs/DESIGN.md) | [Changelog](CHANGELOG.md)

## Credits
Built by Vikash Sharma with the help of [Claude Code](https://claude.com/claude-code).
