import asyncio
from model import client
from config import setting

async def main():
    tool = {"type": "function", "function": {
        "name": "query_stock", "description": "查询 Air X1 库存",
        "parameters": {"type": "object", "required": ["product"],
                       "properties": {"product": {"type": "string"}}}}}
    async with client() as api:
        result = await api.chat.completions.create(
            model=setting("MODEL_NAME"), tools=[tool],
            messages=[{"role":"user", "content":"请调用工具查 Air X1 库存"}])
    choice = result.choices[0]
    print(choice.finish_reason)
    for call in choice.message.tool_calls or []:
        print(call.function.name, call.function.arguments)

if __name__ == "__main__":
    asyncio.run(main())
