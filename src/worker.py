import logging
import time
from pathlib import Path

logs = Path(__file__).resolve().parent / "logs"
logs.mkdir(exist_ok=True)
logging.basicConfig(filename=logs/"worker.log", level=logging.INFO,
                    format="%(asctime)s %(message)s", encoding="utf-8")
for i in range(1, 61):
    logging.info("正在检查客户任务，第 %s 次检查", i)
    time.sleep(5)
