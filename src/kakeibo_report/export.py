from pathlib import Path

import pandas as pd


def write_report(
    path: str, detail: pd.DataFrame, by_cat: pd.Series, by_mon: pd.DataFrame
) -> None:
    out = Path(path)
    out.parent.mkdir(exist_ok=True)
    with pd.ExcelWriter(out) as w:
        detail.to_excel(w, sheet_name="一覧", index=False)
        by_cat.to_excel(w, sheet_name="カテゴリ別")
        by_mon.to_excel(w, sheet_name="月別")
