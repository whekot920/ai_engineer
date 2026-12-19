import requests
from config import setting

def call(path, body=None):
    url = setting("DIFY_BASE_URL").rstrip("/") + path
    headers = {"Authorization": "Bearer " + setting("DIFY_API_KEY")}
    response = requests.request("GET" if body is None else "POST", url,
        headers=headers, json=body, timeout=(5, 100))
    response.raise_for_status()
    if not response.content.strip():
        raise ValueError("Dify 返回空正文")
    data = response.json()
    if not isinstance(data, dict):
        raise ValueError("期望 JSON 对象")
    return data

def chat(question, cid="", user="student-01"):
    data = call("/chat-messages", {"inputs": {}, "query": question,
        "user": user, "conversation_id": cid, "response_mode": "blocking"})
    if not data.get("answer") or not data.get("conversation_id"):
        raise ValueError("缺少 answer 或 conversation_id")
    return data["answer"], data["conversation_id"]

def ask_knowledge(question: str) -> dict:
    """查询产品参数、保修和售后，请提供完整型号，价格和库存另查。"""
    answer, _ = chat(question, user="tool-01")
    return {"answer": answer, "source": "Dify Chatflow"}

if __name__ == "__main__":
    data = call("/parameters")
    for key in ["retriever_resource", "speech_to_text", "text_to_speech"]:
        print(key, (data.get(key) or {}).get("enabled", "未提供"))
