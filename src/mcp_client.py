import asyncio
import sys
from contextlib import asynccontextmanager
from mcp.client.session import ClientSession
from mcp.client.stdio import StdioServerParameters, stdio_client
from config import ROOT

@asynccontextmanager
async def connect():
    params = StdioServerParameters(command=sys.executable,
                                   args=[str(ROOT / "mcp_server.py")])
    async with stdio_client(params) as (reader, writer):
        async with ClientSession(reader, writer) as session:
            await session.initialize()
            yield session

async def call(session, name, args):
    result = await session.call_tool(name, args, read_timeout_seconds=115)
    if getattr(result, "is_error", True):
        raise RuntimeError("工具执行失败")
    return [block.text for block in result.content if block.type == "text"]

async def main():
    async with connect() as session:
        for tool in (await session.list_tools()).tools:
            print(tool.name, tool.description, tool.input_schema)
        print(await call(session, "query_stock", {"product": "Air X1"}))

if __name__ == "__main__":
    asyncio.run(main())
