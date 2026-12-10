# __init__.py
from openpyxl import load_workbook

from .decorate import add_charts, highlight_over_budget, style_sheets
from .export import write_report
from .load import load_csv
from .summarize import by_category, by_month

BUDGET = {
    "交通": 3000,
    "光熱費": 12000,
    "娯楽": 5000,
    "日用品": 2000,
    "通信": 4000,
    "食費": 12000,
}


def main() -> None:
    df = load_csv("data/sample.csv")
    cat = by_category(df)
    mon = by_month(df)
    print(df.head())
    df.info()
    print(cat)
    print(mon)
    path = "output/report.xlsx"
    write_report(path, df, cat, mon)
    wb = load_workbook(path)
    style_sheets(wb)
    add_charts(wb)
    highlight_over_budget(wb, BUDGET)
    wb.save(path)
