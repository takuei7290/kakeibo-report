# __init__.py
from openpyxl import load_workbook

from .decorate import add_charts, style_sheets
from .export import write_report
from .load import load_csv
from .summarize import by_category, by_month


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
    wb.save(path)
