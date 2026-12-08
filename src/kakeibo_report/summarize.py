import pandas as pd


def by_category(df: pd.DataFrame) -> pd.Series:
    return df.groupby("カテゴリ")["金額"].sum()


def by_month(df: pd.DataFrame) -> pd.DataFrame:
    month = df["日付"].dt.to_period("M")
    return df.assign(月=month).pivot_table(
        index="カテゴリ",
        columns="月",
        values="金額",
        aggfunc="sum",
        fill_value=0,
    )
