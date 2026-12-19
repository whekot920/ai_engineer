from pathlib import Path
from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parent
source = ROOT / "employees.xlsx"
if not source.exists():
    book = Workbook()
    book.active.append(["姓名", "销售额"])
    for item in [("张三", 3000), ("李四", 8000), ("王五", 15000), ("赵六", 25000)]:
        book.active.append(item)
    book.save(source)

def evaluate(sales):
    if sales >= 20000:
        rate, level = 0.15, "优秀"
    elif sales >= 10000:
        rate, level = 0.1, "良好"
    elif sales >= 5000:
        rate, level = 0.08, "合格"
    else:
        rate, level = 0.05, "需提升"
    return round(sales * rate, 2), level

book = load_workbook(source)
sheet = book.active
sheet["C1"], sheet["D1"] = "奖金", "等级"
for row in range(2, sheet.max_row + 1):
    sales = sheet[f"B{row}"].value
    if type(sales) not in (int, float) or sales < 0:
        sheet[f"C{row}"], sheet[f"D{row}"] = None, "请检查销售额"
        continue
    bonus, grade = evaluate(sales)
    sheet[f"C{row}"], sheet[f"D{row}"] = bonus, grade
    print(sheet[f"A{row}"].value, bonus, grade)
book.save(ROOT / "performance_report.xlsx")
