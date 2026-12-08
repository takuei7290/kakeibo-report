# __init__.py
from .load import load_csv


def main() -> None:
    df = load_csv("data/sample.csv")
    print(df.head())
    df.info()
