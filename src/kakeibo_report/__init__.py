# __init__.py
from .load import load_csv
from .summarize import by_category, by_month


def main() -> None:
    df = load_csv("data/sample.csv")
    print(df.head())
    df.info()
    print(by_category(df))
    print(by_month(df))
