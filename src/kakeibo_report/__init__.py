# __init__.py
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
    write_report("output/report.xlsx", df, cat, mon)
