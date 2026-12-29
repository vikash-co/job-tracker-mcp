# Design

## High level

### Problem
Job applications live in an Excel sheet that a person also edits by hand. An AI assistant should be
able to search it and update it without corrupting the file, leaking other files, or making changes
nobody asked for.

```mermaid
flowchart LR
  A[MCP client<br/>Claude Code, Claude Desktop] -->|stdio| S[server.py<br/>tools and schemas]
  S --> T[tracker.py<br/>search, stats, updates]
  T --> W[workbook.py<br/>lock, backup, atomic save]
  W --> X[(tracker.xlsx)]
```

### Trust boundaries
The assistant may act on text it read in a job post or a note, so its arguments are untrusted.

| Threat | Control |
|---|---|
| Reading or writing other files | The path comes from the environment; no tool accepts a path |
| Unwanted changes | Write tools are not registered unless `JOB_TRACKER_ALLOW_WRITES=true` |
| Lost history | No delete tool; notes are appended, never replaced; every save keeps a backup |
| Formula injection (`=HYPERLINK(...)`) | Model-supplied text is always stored as text |
| Corrupt file after a crash | Save to a temporary file, then rename over the original |
| Two writers | A lock file between server processes; writes are refused while Excel has the file open |
| Losing content openpyxl cannot keep | Writes are refused if the workbook has charts, images, macros or pivots |
| Oversized files or replies | File-size cap, result limit, text truncation |
| Instructions hidden in notes | Server instructions mark tracker text as data; the controls above hold regardless |

### Key decisions
1. **stdio only.** The server runs as the user, on the user's machine, with no open port and so no
   authentication to get wrong.
2. **Excel stays the source of truth.** People keep using the sheet; there is no second database to sync.
3. **IDs are derived, not stored.** An ID is a hash of date, time, site, company and role, so sheets
   need no extra column and sorting rows does not change IDs. Editing one of those cells does.

## Low level

| Module | Responsibility |
|---|---|
| `config.py` | Settings from `JOB_TRACKER_*` variables |
| `workbook.py` | Finds the header row, reads rows, performs safe writes |
| `tracker.py` | Search, statistics, follow-ups, add, update |
| `server.py` | MCP tools, input limits, error mapping |
| `sample.py` | Creates a dummy workbook |

| Tool | Access | Purpose |
|---|---|---|
| `search_applications` | read | Filter by words, status, site and date |
| `get_application` | read | Full record with notes |
| `application_stats` | read | Counts by status and site |
| `list_follow_ups` | read | Applied or emailed at least N days ago, no later status |
| `add_application` | write | Append a row; refuses a duplicate company and role |
| `update_application` | write | Set status and/or append a dated note |

**Write sequence:** take lock -> check Excel is closed and content is supported -> load a fresh copy ->
change -> back up the original -> save to a temporary file -> atomic rename -> release lock.

**Performance:** rows are cached until the file's modification time or size changes, so repeated
reads do not re-parse the workbook.

### Known limits
- openpyxl rewrites the whole file on save. Cell formatting survives; content it cannot keep makes
  the server refuse the write.
- One sheet, one user. For a team, use a database.
