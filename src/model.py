from openai import AsyncOpenAI
from config import setting

def client():
    return AsyncOpenAI(base_url=setting("MODEL_BASE_URL"),
                       api_key=setting("MODEL_API_KEY"), timeout=120, max_retries=0)

async def test():
    async with client() as api:
        response = await api.chat.completions.create(
            model=setting("MODEL_NAME"),
            messages=[{"role": "user", "content": "只回复四个字：连接成功"}])
        print(response.choices[0].message.content)
        print("Token", response.usage.total_tokens if response.usage else "未提供")

if __name__ == "__main__":
    import asyncio
    asyncio.run(test())
