"""MCP 冒烟测试：启动服务，列工具，调 word_detect 和 word_presets。"""
import asyncio
import os
import sys

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


async def main():
    params = StdioServerParameters(command=sys.executable, args=[os.path.join(ROOT, "autoword", "mcp_server.py")])
    async with stdio_client(params) as (r, w):
        async with ClientSession(r, w) as s:
            await s.initialize()
            tools = await s.list_tools()
            print("tools:", [t.name for t in tools.tools])
            for name in ("word_detect", "word_presets"):
                res = await s.call_tool(name, {})
                print(name, "->", res.content[0].text[:200].replace("\n", " "))


asyncio.run(main())
