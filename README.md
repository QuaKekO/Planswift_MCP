# PlanSwift MCP server

An [MCP](https://modelcontextprotocol.io) server (stdio) that lets an AI client such as Claude read and edit a
running PlanSwift job. It talks to PlanSwift through its COM automation object (ProgID `PlanSwift9.PlanSwift`,
used by PlanSwift 9 and 10). PlanSwift is launched automatically if it is not already running.

> **Disclaimer:** this is an unofficial, community project. It is not affiliated with, endorsed by, or supported
> by PlanSwift or its owners. "PlanSwift" is a trademark of its respective owner. Use at your own risk and keep
> backups of your jobs: several tools modify the open job.

## Requirements

- Windows (COM automation is Windows-only)
- PlanSwift installed. Tested on PlanSwift 10.2.5.41.
- Python 3 with the packages in `requirements.txt` (`mcp`, `pywin32`, `openpyxl`)

## Install

```powershell
git clone https://github.com/<your-account>/planswift-mcp.git
cd planswift-mcp
python -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
```

## Register it with Claude

Claude Code:

```powershell
claude mcp add planswift -- "<path-to>\planswift-mcp\.venv\Scripts\python.exe" "<path-to>\planswift-mcp\server.py"
```

Claude Desktop (`claude_desktop_config.json`):

```json
{
  "mcpServers": {
    "planswift": {
      "command": "<path-to>\\planswift-mcp\\.venv\\Scripts\\python.exe",
      "args": ["<path-to>\\planswift-mcp\\server.py"]
    }
  }
}
```

Replace `<path-to>` with the folder where you cloned the repo.

## Tools

Read-only:

| Tool | What it does |
| --- | --- |
| `planswift_status` | Connects to PlanSwift and reports version, edition, whether a job is open, and the selected page |
| `list_jobs` | Lists jobs in local job storage |
| `list_pages` | Lists the plan pages of a job (defaults to the current job) |
| `list_takeoff_items` | Tree of takeoff items with chosen properties (default `Qty,Default`) |
| `get_item` | Reads an item's type, children and properties |
| `get_property` | Reads one property's result and formula |
| `get_job_total` | Sums a property (e.g. `Qty`) over the open job, optionally by item type |
| `export_takeoff_xlsx` | Writes the takeoff to an Excel file (default: an `exports` folder next to `server.py`) |
| `screenshot` | Saves a screenshot of the PlanSwift window to a file |

Change what is shown in PlanSwift: `open_job`, `select_page`.

Modify the job (labelled `[MODIFIES JOB]` in the tool descriptions): `set_property`, `create_item`,
`draw_takeoff` (creates an Area, Linear or Count measurement on a page from page-pixel points), and
`delete_item` (destructive; refuses unless `confirm=True`).

## Self test

```powershell
.venv\Scripts\python.exe selftest.py
```

Starts the server, calls the read tools, then creates, renames and deletes a scratch Count item under
`\Storages\Local\Jobs\Sample Plan\Takeoff`. It therefore expects PlanSwift's "Sample Plan" job to exist
and will modify it temporarily.

## License

No license has been chosen yet. Until one is added, all rights are reserved by the author.
