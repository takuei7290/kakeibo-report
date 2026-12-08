# kakeibo-report 設計メモ

家計簿の CSV を読み込んで、月次レポートの Excel を出力するツール。
pandas = 集計、openpyxl = 見た目、と役目を分ける。

## 今日のゴール

**Step 0〜6 をやりきって、pandas と openpyxl の両方を一通り触る。**

```
data/sample.csv  ──(uv run kakeibo-report)──▶  output/report.xlsx
（日付・カテゴリ・金額）                         ├ 一覧  : 全明細（ヘッダーの色・¥書式・列幅）
                                                ├ 集計  : カテゴリ別・月別の合計、予算オーバーは赤
                                                └ グラフ: 円グラフ（カテゴリ別）・棒グラフ（月別）
```

| 前半（pandas が主役） | 後半（openpyxl が主役） |
|---|---|
| Step 0〜3：読む → 集計する → Excel に書く | Step 4〜6：見た目 → グラフ → 条件付き書式 |

「追加」の Step（本物のカード明細など）は別の日にまわす。

## ファイル構成（今日の完成形）

```
kakeibo-report/
├ data/
│  └ sample.csv            架空の明細（30 行ほど）※リポジトリに入れてよい
├ output/                  出力先 ※.gitignore で除外する
│  └ report.xlsx
├ src/kakeibo_report/
│  ├ __init__.py           main()：下の関数を順に呼ぶだけ
│  ├ load.py               CSV を読んで DataFrame を返す          （pandas）
│  ├ summarize.py          集計した DataFrame を返す              （pandas）
│  ├ export.py             DataFrame を Excel の複数シートに書く   （pandas → openpyxl の橋わたし）
│  └ decorate.py           書式・グラフ・条件付き書式を付ける      （openpyxl）
├ docs/
│  ├ design.md             この設計メモ
│  └ notes/                質問メモ（pandas.md / openpyxl.md）
└ pyproject.toml
```

- 最初は `__init__.py` 1 つに全部書いてもよい。動いたらファイルに分ける
- 今日はクラスを作らない。関数をつなぐだけ
- `decorate.py` が長くなったら、`style.py`（Step 4）・`chart.py`（Step 5）・`highlight.py`（Step 6）に分けてよい

## 関数の役目

| ファイル | 関数（案） | 受け取る | 返す | 主に使うもの | Step |
|---|---|---|---|---|---|
| `load.py` | `load_csv(path)` | CSV のパス | 明細の DataFrame | `pd.read_csv`、`parse_dates` | 1 |
| `summarize.py` | `by_category(df)` | 明細 | カテゴリ別の合計 | `groupby` → `sum` | 2 |
| `summarize.py` | `by_month(df)` | 明細 | 月 × カテゴリの表 | `pivot_table` | 2 |
| `export.py` | `write_report(path, detail, summaries)` | 出力先と DataFrame | なし（ファイルを作る） | `pd.ExcelWriter`、`to_excel(sheet_name=...)` | 3 |
| `decorate.py` | `style_sheets(wb)` | Workbook | なし（中身を書き換える） | `Font`、`PatternFill`、`column_dimensions`、`number_format` | 4 |
| `decorate.py` | `add_charts(wb)` | Workbook | なし | `PieChart`、`BarChart`、`Reference` | 5 |
| `decorate.py` | `highlight_over_budget(wb, budget)` | Workbook と予算 | なし | `CellIsRule`、`conditional_formatting` | 6 |
| `__init__.py` | `main()` | なし | なし | 上の関数を順に呼ぶ | 1〜6 |

## 処理の流れ

```
main()
 │  ── pandas の担当 ──
 ├─ load_csv("data/sample.csv")      → df（明細）
 ├─ by_category(df)                  → カテゴリ別の合計
 ├─ by_month(df)                     → 月 × カテゴリの表
 ├─ write_report("output/report.xlsx", df, 集計たち)
 │     ├ シート「一覧」
 │     └ シート「集計」
 │
 │  ── openpyxl の担当 ──
 ├─ load_workbook("output/report.xlsx") → wb
 ├─ style_sheets(wb)                 ヘッダーの色・¥書式・列幅
 ├─ add_charts(wb)                   シート「グラフ」を足して円・棒グラフ
 ├─ highlight_over_budget(wb, 予算)   予算より多いセルを赤
 └─ wb.save("output/report.xlsx")
```

たとえると、pandas = **料理人**（材料を仕入れて料理する）、openpyxl = **盛り付け係**（お皿・飾り・ラベルを付ける）。
料理人が一度お皿に載せて（`to_excel`）、そのお皿を盛り付け係が受け取って（`load_workbook`）飾る、という受け渡しにする。

## 作る順番

| Step | やること | 動いたかの確かめ方 | 目安 |
|---|---|---|---|
| 0 | `data/sample.csv` を作る | VSCode で開いて、列がそろっている | 30 分 |
| 1 | `load_csv` を書いて `print(df)` / `df.info()` | 日付の列の型が `datetime` になっている | 30 分 |
| 2 | `by_category` と `by_month` を書いて `print` | 合計を手で 1〜2 個計算して一致する | 1 時間 |
| 3 | `.gitignore` に `output/` を足す → `write_report` を書く | Excel を開くとシートが 2 枚あり、数字が合っている | 45 分 |
| 4 | `style_sheets`：ヘッダーの色・太字、`¥#,##0`、列幅 | Excel でヘッダーに色、金額に ¥ とカンマ | 1 時間 |
| 5 | `add_charts`：円グラフ・棒グラフ | Excel にグラフが 2 つ出て、数字と形が合う | 1 時間 |
| 6 | `highlight_over_budget`：予算オーバーを赤 | 予算をわざと低くすると赤くなり、上げると消える | 45 分 |

合計 6 時間ほど。Step ごとにブランチ → PR → マージする（まとめてもよいが、1 Step 1 PR のほうがレビューしやすい）。

## 後で決めること

### Step 0 で決める

- 列名：日本語にするか英語にするか（候補：`日付, カテゴリ, 金額, メモ`）
- 日付の形式：`2026-11-03` か `2026/11/03` か
- カテゴリの種類：5〜7 個ほど（候補：食費・日用品・交通・娯楽・光熱費・通信・その他）
- 何か月分にするか：月別の集計・棒グラフを試すため、**2〜3 か月分**にまたがるとよい
- 予算オーバーを試すため、どこかのカテゴリ・月で**わざと使いすぎ**の行を入れておく

### Step 3 で決める

- 出力ファイル名を `report.xlsx` に固定するか、`report_YYYY-MM.xlsx` にするか
- 「集計」シートにカテゴリ別と月別を並べるか、シートを分けるか（並べる場合は `startrow` / `startcol` で位置をずらす）

### Step 4〜6 で決める

- Step 4：ヘッダーの色、列幅を固定値にするか中身の長さから計算するか
- Step 5：グラフを「グラフ」シートにまとめるか、「集計」シートの横に置くか
- Step 6：予算をどこに持つか（コードの中の辞書か、`data/budget.csv` か）、「月 × カテゴリ」のどのセルに色を付けるか

### 別の日に決める

- 追加：本物のカード明細の文字コード・列名の違いをどう吸収するか、店名からカテゴリを振る方法、前月との比較
