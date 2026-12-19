import json
import requests
from uuid import uuid4
from config import ROOT, setting

def submit():
    body = json.loads((ROOT / "brief.json").read_text(encoding="utf-8-sig"))
    tid = uuid4().hex
    body["task_id"] = tid
    print("正在提交", tid)
    r = requests.post(setting("N8N_URL"), json=body, timeout=(5, 180))
    r.raise_for_status()
    if not r.content.strip():
        raise ValueError("空响应，请检查返回节点")
    data = r.json()
    if not isinstance(data, dict) or data.get("status") != "success":
        raise ValueError("工作流拒绝请求或结果未成功")
    if data.get("task_id") != tid or data.get("review_status") != "pending":
        raise ValueError("任务编号或审核状态不符")
    plan = data.get("marketing_plan")
    if not isinstance(plan, str) or not plan.strip():
        raise ValueError("方案为空")
    out = ROOT / "output"
    out.mkdir(exist_ok=True)
    (out / f"{tid}.json").write_text(json.dumps(data, ensure_ascii=False, indent=2),
                                    encoding="utf-8")
    (out / f"{tid}.md").write_text(plan, encoding="utf-8")
    print("已保存", out, tid, "Token", data.get("total_tokens"))

if __name__ == "__main__":
    try:
        submit()
    except requests.Timeout:
        print("请求超时，先检查工作流执行记录")
        raise SystemExit(1)
    except requests.ConnectionError:
        print("无法连接，请检查 n8n 和端口")
        raise SystemExit(1)
    except requests.HTTPError as err:
        print("HTTP 失败", err.response.status_code)
        raise SystemExit(1)
    except (OSError, ValueError) as err:
        print("读写或解析失败", err)
        raise SystemExit(1)
