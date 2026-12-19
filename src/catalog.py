import sqlite3
from contextlib import closing
from config import ROOT

DB = ROOT / "products.db"
SEED = [
    ("Air X1", "无线耳机", 299, 88, "主动降噪,防水,蓝牙"),
    ("Watch S2", "智能手表", 599, 32, "心率监测,防水"),
    ("Sound B3", "蓝牙音箱", 199, 0, "防水,蓝牙")
]

def init():
    with closing(sqlite3.connect(DB)) as db, db:
        db.execute("""CREATE TABLE IF NOT EXISTS products(
            name TEXT PRIMARY KEY COLLATE NOCASE, type TEXT NOT NULL,
            price INTEGER NOT NULL CHECK(price>=0),
            stock INTEGER NOT NULL CHECK(stock>=0), features TEXT NOT NULL)""")
        db.executemany("INSERT OR IGNORE INTO products VALUES(?,?,?,?,?)", SEED)

def rows(sql, args=()):
    with closing(sqlite3.connect(DB)) as db:
        db.row_factory = sqlite3.Row
        return [dict(r) for r in db.execute(sql, args)]

def query_stock(product: str) -> dict:
    """按完整型号查询当前库存，0 表示无货。"""
    hits = rows("SELECT name,stock FROM products WHERE name=?", (product.strip(),))
    return hits[0] if hits else {"error": "型号不存在"}

def query_price(product: str) -> dict:
    """按完整型号查询商品售价，单位元。"""
    hits = rows("SELECT name,price FROM products WHERE name=?", (product.strip(),))
    return hits[0] if hits else {"error": "型号不存在"}

def find_products(keyword: str) -> list:
    """单关键词找商品，如降噪、耳机。全部商品传入“全部”，按价格升序。"""
    word = keyword.strip().lower()
    if not word:
        return []
    return rows("""SELECT name,type,features,price,stock FROM products
        WHERE ?='全部' OR instr(lower(name||type||features),?)>0
        ORDER BY price,name""", (word, word))

if __name__ == "__main__":
    init()
    print(find_products("全部"))
