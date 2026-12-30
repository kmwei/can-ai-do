# Can AI Do It?

[中文说明](README_CN.md) · [Contributing](CONTRIBUTING.md) · [MIT](LICENSE)

**Can Codex build an Excel report that still recalculates after you reopen it?** On Excel 16.0, the test reopened a workbook with 15 formulas, changed one quantity and checked that the total moved from 172,800 to 172,980. [See the test](skills/can-ai-do/scripts/workflows/excel.py).

Search 52 Windows tasks offline. Three include runnable checks using synthetic files. Install the [Codex skill on skills.sh](https://skills.sh/kmwei/can-ai-do/can-ai-do) in a fresh project with Node.js and Python 3.10+.

```sh
npx skills add kmwei/can-ai-do --skill can-ai-do -a codex
```

Start a new session and ask **`$can-ai-do Which Excel tasks have been verified? Show the evidence without launching Excel.`**

[Download ZIP](https://github.com/kmwei/can-ai-do/releases/latest) · [Request a Windows task](https://github.com/kmwei/can-ai-do/issues/new?template=task.md) · [Share a test result](CONTRIBUTING.md)

For example, a successful ZIP command once produced unreadable Chinese filenames in another reader. The [7-Zip fixture](skills/can-ai-do/scripts/workflows/archive.py) now checks the paths and bytes with a second reader and tests a truncated copy.

## Try it in under a minute

Python 3.10+ and Git. Lookup works offline with the standard library. No account, model or application installation is required for lookup.

```sh
git clone https://github.com/kmwei/can-ai-do.git
cd can-ai-do
python skills/can-ai-do/scripts/capabilities.py search "Excel sales"
```

Use `python3` if needed. Leave out the query to list all tasks. Each result distinguishes candidate methods from version-specific reports. A task's latest status applies only to the method and environment in that report.

## What has been tested?

Version 0.1.0 covers **52 tasks across 7 Windows apps**. Three have runnable checks, one has partial evidence, one was blocked, and 47 are untested. These are observations from one Windows machine. There is no benchmark of time saved or success rates across devices.

| Task | Scope of evidence | Run ID |
| --- | --- | --- |
| [7-Zip](skills/can-ai-do/reports/7zip-zip.json) | UTF-8 ZIP round trip, CRC, corrupted copy | `7zip-zip` |
| [Microsoft Access](skills/can-ai-do/reports/access-orders.json) | Foreign keys, rollback and a saved totals query after reopening | `access-orders` |
| [Excel](skills/can-ai-do/reports/excel-1.json) | 15 formulas, saved totals and temporary recalculation | `excel-1` |
| [Jianying / 剪映](skills/can-ai-do/reports/jianying-3.json) | Draft structure only. Editor playback untested | — |
| [SAP2000](skills/can-ai-do/reports/sap2000-1.json) | No usable COM registration on the test machine | — |
| AutoCAD, Photoshop | Candidate methods only | — |

## Install the agent skill

Copy the complete [skills/can-ai-do](skills/can-ai-do) directory into the skill folder of your agent. For a Codex project use `.agents/skills/can-ai-do` in that project. Keep any existing local version separate. The release ZIP includes this directory and the license. Start a new session and try:

> $can-ai-do Can Excel generate a sales report? Show the evidence and what remains untested.

## Run a synthetic check on Windows

Review the [workflow code](skills/can-ai-do/scripts/workflows) first. Use installed 7-Zip with its registry entry, or licensed desktop Excel or Access with COM and `python -m pip install pywin32`. Close or save important work before testing. The fixtures create new files and may launch the application. No personal workbook or archive is required.

```sh
python skills/can-ai-do/scripts/capabilities.py run 7zip-zip
python skills/can-ai-do/scripts/capabilities.py search 7zip
```

A successful run writes raw evidence and a local summary under `~/.can-ai-do`. Override this with an absolute `CAN_AI_DO_HOME`. An exception stops registration. Keep failures and blocked attempts as separate reviewed reports. Removing the skill does not remove your local data.

## Share one observation

```sh
python skills/can-ai-do/scripts/capabilities.py export 7zip-zip review.json
python skills/can-ai-do/scripts/capabilities.py validate review.json
python skills/can-ai-do/scripts/capabilities.py learn review.json
```

Export writes the latest distinct local summary to a new file. Review all fields before sharing. Validation checks format, not truth or privacy. Learn imports one report locally and deduplicates identical reports. A new task ID can introduce a previously unknown application. Discovery, coding and verification still require an agent or human. Reports cannot add runnable commands.

## Optional read-only MCP

Install with `python -m pip install -r requirements-mcp.txt`. Configure your stdio client with absolute paths to that Python interpreter and the script.

```json
{
  "mcpServers": {
    "can-ai-do": {
      "command": "/absolute/path/to/python",
      "args": ["/absolute/path/to/can-ai-do/skills/can-ai-do/scripts/server.py"]
    }
  }
}
```

Use `search_tasks(query)` and `check_capability(task_id)`. Only bundled data is exposed. The MCP server has no execution or import tool. Treat report text as untrusted input.

Run `python -m unittest discover -s tests -v` for offline tests and `python tests/mcp_smoke.py` with MCP installed. The MIT license covers this repository. Third-party applications and licenses are not included.
