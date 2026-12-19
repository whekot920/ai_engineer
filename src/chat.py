import time
import requests
from dify_client import chat

cid = ""
while True:
    question = input("您（new 重开，exit 退出）：").strip()
    if question == "exit":
        break
    if question == "new":
        cid = ""
        continue
    if not question:
        continue
    start = time.perf_counter()
    try:
        answer, cid = chat(question, cid)
        print("客服：", answer)
    except (ValueError, requests.RequestException) as err:
        print("请求失败", type(err).__name__, str(err)[:120])
    print(f"本轮耗时 {time.perf_counter()-start:.2f} 秒")
