import os
from pathlib import Path
from dotenv import load_dotenv

ROOT = Path(__file__).resolve().parent
load_dotenv(ROOT / ".env")

def setting(key):
    value = os.getenv(key, "").strip()
    if not value:
        raise ValueError(f"缺少配置 {key}，检查 src/.env")
    return value
