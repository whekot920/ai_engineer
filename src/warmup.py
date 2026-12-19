employees = [{"name": "张三", "sales": 3000}, {"name": "李四", "sales": 8000}]
for employee in employees:
    sales = employee["sales"]
    if sales >= 5000:
        rate = 0.08
    else:
        rate = 0.05
    print(employee["name"], round(sales * rate, 2))
