import asyncio
from mcp_client import connect, call
from agent import TOOLS, schema, run

async def main():
    question = input("请输入问题：")
    async with connect() as session:
        tools = (await session.list_tools()).tools
        specs = [schema(t.name, t.description or "", t.input_schema)
                 for t in tools if t.name in TOOLS]
        if len(specs) != len(TOOLS):
            raise RuntimeError("工具清单不完整")
        async def invoke(name, args):
            return await call(session, name, args)
        print(await run(question, specs, invoke))

if __name__ == "__main__":
    asyncio.run(main())
