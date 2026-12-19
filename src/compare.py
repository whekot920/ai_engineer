def main(query: str) -> dict:
    items = {"Air X1": 299, "Watch S2": 599, "Sound B3": 199}
    if any(w in query for w in ["最贵", "最高价", "价格最高"]):
        pick = max
    elif any(w in query for w in ["最便宜", "最低价", "价格最低"]):
        pick = min
    else:
        return {"answer": "想找全店最便宜的产品，还是最贵的产品？"}
    name = pick(items, key=items.get)
    return {"answer": f"{name}，售价 {items[name]} 元。"}
