# -*- coding: utf-8 -*-
"""Ověří, že server word-live naběhne přes MCP (stdio) a vypíše nástroje a otevřené dokumenty.
   selftest.py [python.exe] [server.py]"""
import asyncio, json, os, sys

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

PY = sys.argv[1] if len(sys.argv) > 1 else sys.executable
SERVER = sys.argv[2] if len(sys.argv) > 2 else os.path.join(os.path.dirname(os.path.abspath(__file__)), "server.py")


async def main():
    params = StdioServerParameters(command=PY, args=[SERVER], env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    async with stdio_client(params) as (r, w):
        async with ClientSession(r, w) as s:
            await s.initialize()
            tools = (await s.list_tools()).tools
            print(f"   OK  server běží, nástrojů: {len(tools)}")
            kind = os.path.basename(SERVER)[:3]   # exc / ppt / ser(ver)
            app, what, fn = {"exc": ("Excel", "sešitů", "excel_list_workbooks"),
                             "ppt": ("PowerPoint", "prezentací", "ppt_list_presentations")}.get(
                kind, ("Word", "dokumentů", "word_list_documents"))
            res = await s.call_tool(fn, {})
            if getattr(res, "is_error", getattr(res, "isError", False)):
                print(f"   !   {app}: " + " ".join(getattr(c, "text", "") for c in res.content)[:200])
            else:
                sc = getattr(res, "structured_content", None) or getattr(res, "structuredContent", None)
                docs = sc["result"] if isinstance(sc, dict) and isinstance(sc.get("result"), list) else                     [c for c in res.content if getattr(c, "text", None)]
                print(f"   OK  {app} běží, otevřených {what}: {len(docs)}")


try:
    asyncio.run(asyncio.wait_for(main(), 60))
except Exception as e:  # noqa: BLE001
    print(f"   X   test selhal: {e!r}")
    sys.exit(1)
