# kakeibo-report

家計簿の CSV を読み込んで、月次レポートの Excel を作るツールです。
集計は pandas、見た目（書式・グラフ・条件付き書式）は openpyxl が担当します。pandas と openpyxl を学ぶために作りました。

## できること

`data/sample.csv` から `output/report.xlsx` を作ります。Excel には 4 枚のシートが入ります。

| シート | 中身 |
|---|---|
| 一覧 | 全明細。日付は `2026/10/03`、金額は `¥1,200` の形で表示 |
| カテゴリ別 | カテゴリごとの合計 |
| 月別 | 縦にカテゴリ、横に月を並べた合計の表。予算を超えたマスは赤くなる |
| グラフ | 円グラフ（カテゴリ別）と棒グラフ（月別） |

どのシートも、見出しの行は青地に白の太字です。列幅も読みやすい幅にそろえています。

## 予算オーバーの色付け

「月別」シートでは、**金額がそのカテゴリの予算より大きいマスを、薄い赤の背景・濃い赤の文字にします。**

| カテゴリ | 予算 |
|---|---|
| 交通 | ¥3,000 |
| 光熱費 | ¥12,000 |
| 娯楽 | ¥5,000 |
| 日用品 | ¥2,000 |
| 通信 | ¥4,000 |
| 食費 | ¥12,000 |

- 予算ちょうどの金額は、赤くなりません
- 予算を決めていないカテゴリには、色を付けません
- Excel の条件付き書式を使っています。Excel で数字を書きかえると、赤も自動で付いたり消えたりします

サンプルのデータでは、12 月の光熱費・娯楽・日用品・食費の 4 マスが赤くなります。

予算を変えるときは、`src/kakeibo_report/__init__.py` の `BUDGET` を書きかえます。

```python
BUDGET = {
    "交通": 3000,
    "光熱費": 12000,
    # ...
}
```

## 使い方

[uv](https://docs.astral.sh/uv/) と Python 3.12 を使います。

```
uv sync
uv run kakeibo-report
```

実行すると、読み込んだ明細と集計結果を画面に表示して、`output/report.xlsx` を作ります（`output/` フォルダがなければ作ります）。

## 入力する CSV の形

`data/sample.csv` は架空の家計簿です（2026 年 10〜12 月、31 行）。

| 列 | 例 | 説明 |
|---|---|---|
| 日付 | `2026-10-03` | `YYYY-MM-DD` の形 |
| カテゴリ | `食費` | 交通・光熱費・娯楽・日用品・通信・食費 |
| 金額 | `2850` | 円。カンマは付けない |
| メモ | `スーパー` | 自由に書く |

```
日付,カテゴリ,金額,メモ
2026-10-01,通信,3980,スマホ代
2026-10-03,食費,2850,スーパー
```

## ファイル構成

| ファイル | 役目 | 主に使うもの |
|---|---|---|
| `src/kakeibo_report/__init__.py` | `main()`。下の関数を順に呼ぶ。予算 `BUDGET` もここ | |
| `src/kakeibo_report/load.py` | CSV を読み込む（`load_csv`） | pandas の `read_csv` |
| `src/kakeibo_report/summarize.py` | カテゴリ別・月別に集計する（`by_category`・`by_month`） | pandas の `groupby`・`pivot_table` |
| `src/kakeibo_report/export.py` | 集計結果を Excel の複数シートに書く（`write_report`） | pandas の `ExcelWriter`・`to_excel` |
| `src/kakeibo_report/decorate.py` | 書式（`style_sheets`）・グラフ（`add_charts`）・予算オーバーの色（`highlight_over_budget`） | openpyxl の `Font`・`PatternFill`・`PieChart`・`BarChart`・`CellIsRule` |
| `data/sample.csv` | 架空の家計簿 | |
| `docs/design.md` | 設計メモ（処理の流れ、各 Step で決めたこと） | |
| `docs/notes/` | 学んだことのメモ（`pandas.md`・`openpyxl.md`） | |

処理の順番は次のとおりです。

1. `load_csv` で CSV を読む
2. `by_category` と `by_month` で集計する
3. `write_report` で Excel に 3 シート（一覧・カテゴリ別・月別）を書く
4. `load_workbook` で開き直し、`style_sheets` で書式を付ける
5. `add_charts` でグラフのシートを足す
6. `highlight_over_budget` で予算オーバーに色を付ける
7. 保存する

## データの扱い

- リポジトリに入れているのは架空のサンプル CSV だけです
- 出力した Excel（`output/`）は `.gitignore` で除外しています

## これからやりたいこと

- 本物のカード明細を読み込む（文字コード・列名のちがいをそろえる）
- 店名からカテゴリを自動で振る
- 前月と比べる
- 複数月のファイルをまとめる
- 予算を `data/budget.csv` に分ける
