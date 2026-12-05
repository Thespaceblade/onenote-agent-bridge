"""Smoke test: start the MCP server over stdio, list tools, call index_status and recent_pages."""
import asyncio, sys
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

async def main():
    params = StdioServerParameters(command=sys.executable, args=["-m", "onenote_bridge.server"])
    async with stdio_client(params) as (r, w):
        async with ClientSession(r, w) as s:
            await s.initialize()
            tools = await s.list_tools()
            print("tools:", [t.name for t in tools.tools])
            res = await s.call_tool("recent_pages", {"limit": 2})
            print(res.content[0].text[:300])
            res = await s.call_tool("view_page", {"page": "Simplex"})
            kinds = [c.type for c in res.content]
            print("view_page:", kinds, res.content[0].text[:160])
            assert "image" in kinds
            res = await s.call_tool("view_images", {"page": "IP Formulations"})
            print("view_images:", [c.type for c in res.content], res.content[0].text[:100])
asyncio.run(main())
