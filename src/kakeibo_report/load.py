# load.py
import pandas as pd


def load_csv(path: str) -> pd.DataFrame:
    return pd.read_csv(path, parse_dates=["日付"])
