# kakeibo-report

pandas と openpyxl を学ぶためのプロジェクト。家計簿の CSV を読み込んで、月次レポートの Excel を出力するツールを作る。
共通ルールは `practice/CLAUDE.md` に従う（ヒント → レビュー方式、返答は日本語、など）。

## 作るもの

```
data/sample.csv  ──(uv run ...)──▶  output/report.xlsx
（日付・カテゴリ・金額）             ├ 一覧      : 全明細（ヘッダーの色・¥書式）
                                    ├ カテゴリ別: カテゴリごとの合計
                                    ├ 月別      : カテゴリ × 月の合計、予算オーバーは赤
                                    └ グラフ    : 円グラフ・棒グラフ
```

- pandas = 集計を担当、openpyxl = 見た目（書式・グラフ・条件付き書式）を担当
- データはまず**架空のサンプル**で作る。本物のカード明細の読み込みは最後に追加する

## 環境

- uv で管理する（`uv add` / `uv run`）。Python 3.12
- pandas 3.1.2 / openpyxl 3.1.5（`uv add` で入ったバージョン）
- GitHub リポジトリ名：`kakeibo-report`

## データの扱い

- リポジトリに入れてよいのは架空のサンプル CSV だけ
- 本物の明細 CSV と、出力した `.xlsx` は `.gitignore` で除外する（本物を使い始める前に設定する）

## Step

| Step | 内容 | 主に学ぶこと |
|---|---|---|
| 準備 | フォルダ名の変更、`uv init`、`uv add`、GitHub に push | uv、git |
| 0 | サンプル CSV を作る（30 行ほど） | 列名・日付の形式・カテゴリを決める |
| 1 | CSV を読み込んで表示する | `read_csv`、DataFrame の基本 |
| 2 | カテゴリ別・月別に集計する | `groupby`、`pivot_table` |
| 3 | Excel に書き出す（複数シート） | `to_excel`、`ExcelWriter` |
| 4 | 見た目を整える | フォント・塗りつぶし・列幅・数値書式 |
| 5 | グラフを入れる | `BarChart` / `PieChart` |
| 6 | 予算オーバーを赤くする | 条件付き書式 |
| 追加 | 本物のカード明細を読み込む、店名からカテゴリを自動で振る、前月と比べる、複数月をまとめる | `encoding`、`map`、`concat` |

Step 3 までで「最低限動くもの」が完成する。

## 今の状態

- **準備 完了**：`uv init`（src 構成、`uv run kakeibo-report` で起動）、pandas / openpyxl を追加、GitHub `takuei7290/kakeibo-report` に push 済み
- 設計は `docs/design.md`。ゴールは **Step 0〜6（pandas と openpyxl の両方を一通り）**。「追加」はそのあと
- **Step 0 完了**（PR #1）：`data/sample.csv`（2026 年 10〜12 月、31 行、列は `日付,カテゴリ,金額,メモ`、12 月の娯楽がわざと多め）
- **Step 1 完了**（PR #2）：`load.py` の `load_csv()`（`read_csv` + `parse_dates=["日付"]`）、`main()` で `head()` と `info()` を表示
- **Step 2 完了**（PR #3）：`summarize.py` の `by_category()`（`groupby` → `sum`、Series）と `by_month()`（`to_period("M")` + `assign` + `pivot_table`、縦カテゴリ × 横月、`fill_value=0`、margins なし）。`main()` で 2 つを表示
- **Step 3 完了**（PR #4）：`export.py` の `write_report(path, detail, by_cat, by_mon)`（`mkdir(exist_ok=True)` → `ExcelWriter` で「一覧」`index=False`・「カテゴリ別」・「月別」の 3 シート）。`main()` は集計を変数に入れて `output/report.xlsx` に書く。`.gitignore` に `output/` 追加済み
- **Step 4 完了**（PR #5）：`decorate.py` の `style_sheets(wb)`（一覧の日付 `yyyy/mm/dd`、金額 `"¥"#,##0`（集計 2 シートは `iter_rows(min_row=2, min_col=2)`）、全シートの見出しを青地・白の太字、`COLUMN_WIDTHS` で列幅を固定値）。`main()` は `path` 変数にまとめ、`write_report` → `load_workbook` → `style_sheets` → `wb.save`。質問メモ `docs/notes/openpyxl.md` を作成済み
- **Step 5 完了**（PR #6）：`decorate.py` の `add_charts(wb)`（`create_sheet("グラフ")`、A1 に円グラフ「カテゴリ別」、A17 に棒グラフ「月別」。データは見出しから `titles_from_data=True`、ラベルは 2 行目から、`max_row` / `max_column` で範囲の終わり。棒グラフは `x_axis.delete = False` / `y_axis.delete = False` を付けないと軸が出なかった）。`main()` は `style_sheets` → `add_charts` → `wb.save`
- **Step 6 完了**（PR #7）：`decorate.py` の `highlight_over_budget(wb, budget)`（「月別」を `iter_rows(min_row=2)` で回し、A 列のカテゴリ名で予算を引いて、行ごとに `CellIsRule(operator="greaterThan", formula=[予算])` を `row[1]`〜`row[-1]` の範囲に貼る。予算にないカテゴリは `continue`。色は `OVER_FONT` / `OVER_FILL`（`bgColor`））。予算は `__init__.py` の定数 `BUDGET` で、`main()` は `add_charts` → `highlight_over_budget(wb, BUDGET)` → `wb.save`。**ゴールの Step 0〜6 はここで完了**
- 次にやること：**「追加」の Step**。どれから始めるか（本物のカード明細・店名からカテゴリ・前月との比較・複数月・`data/budget.csv`・列幅の自動計算）をまず決める。本物の明細を使う前に、`.gitignore` で明細 CSV を除外する
- ヒントは**1 つずつ**出す（1 つ書けたら次へ）。最初に「この Step で何をしようとしているか」を図で説明する
- 書き方のチェックは `uvx ruff format src` → `uvx ruff check src`（CI はまだない）
- Git Bash で日本語が文字化けするときは `export PYTHONUTF8=1`
- Step が進んだら、この「今の状態」を更新する

## Step の進め方

- 各 Step の始まりに、その Step で使う pandas・openpyxl の知識を先に教える（たとえ・表・短いコード例つき。実際に動かして確かめてから）。そのあとでヒントを出す
- 教えた内容は質問メモにも追記する

## 質問メモ

- pandas の話 → `docs/notes/pandas.md`
- openpyxl の話 → `docs/notes/openpyxl.md`
- uv・git の話は書かない（共通ルールのとおり）
