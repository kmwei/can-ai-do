import asyncio
import sys
import tempfile
from pathlib import Path

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client


async def check():
    server = (
        Path(__file__).resolve().parents[1]
        / "skills"
        / "can-ai-do"
        / "scripts"
        / "server.py"
    )
    with tempfile.TemporaryDirectory() as home:
        reports = Path(home) / "reports"
        reports.mkdir()
        (reports / "invalid.json").write_text("must not read private files")
        config = StdioServerParameters(
            command=sys.executable,
            args=[str(server)],
            env={"CAN_AI_DO_HOME": home, "PYTHONUTF8": "1"},
        )
        async with stdio_client(config) as (r, w), ClientSession(r, w) as session:
            await session.initialize()
            assert {t.name for t in (await session.list_tools()).tools} == {
                "search_tasks",
                "check_capability",
            }
            result = await session.call_tool("search_tasks", {"query": "Access"})
            assert not result.isError and "access-orders" in str(result.content)
            result = await session.call_tool("check_capability", {"task_id": "excel-1"})
            assert not result.isError and "172800" in str(result.content)
            print("MCP stdio passed")


asyncio.run(check())
