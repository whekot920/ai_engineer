import json
import logging
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent

def process_task(task):
    product = task["product"]
    action = task["task"]
    logging.info("正在处理 %s 的任务 %s", task["customer"], action)
    return f"已完成{product}的{action}任务"

def run(tasks):
    records = []
    for i, task in enumerate(tasks, 1):
        start = time.perf_counter()
        row = dict(task) if isinstance(task, dict) else {"id": i}
        try:
            if not isinstance(task, dict):
                raise TypeError("任务必须是对象")
            row["result"] = process_task(task)
            row["status"] = "completed"
        except (KeyError, TypeError) as err:
            row.update(status="failed", error=str(err))
            logging.exception("任务 %s 失败", row.get("id", i))
        finally:
            row["duration"] = round(time.perf_counter() - start, 4)
            logging.info("任务 %s 耗时 %.4f 秒", row.get("id", i), row["duration"])
        records.append(row)
    total = len(records)
    ok = sum(r["status"] == "completed" for r in records)
    failed = total - ok
    summary = dict(total=total, success=ok, failed=failed,
                   success_rate=round(ok*100/total, 2) if total else 0,
                   failed_rate=round(failed*100/total, 2) if total else 0)
    return {"tasks": records, "summary": summary}

def main():
    for name in ["logs", "output"]:
        (ROOT / name).mkdir(exist_ok=True)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s",
        handlers=[logging.StreamHandler(), logging.FileHandler(ROOT/"logs/app.log", encoding="utf-8")])
    try:
        data = json.loads((ROOT/"tasks.json").read_text(encoding="utf-8-sig"))
        if not isinstance(data, dict) or not isinstance(data.get("tasks"), list):
            raise ValueError("顶层需要 tasks 列表")
        result = run(data["tasks"])
        path = ROOT/"output/result.json"
        path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        print(result["summary"], path)
        return 1 if result["summary"]["failed"] else 0
    except (OSError, ValueError):
        logging.exception("批次读取或写入失败")
        return 2

if __name__ == "__main__":
    raise SystemExit(main())
