# kakeibo-report 設計メモ

家計簿の CSV を読み込んで、月次レポートの Excel を出力するツール。
pandas = 集計、openpyxl = 見た目、と役目を分ける。

## ゴール

**Step 0〜6 をやりきって、pandas と openpyxl の両方を一通り触る。** → Step 6 まで完了（PR #1〜#7）

```
data/sample.csv  ──(uv run kakeibo-report)──▶  output/report.xlsx
（日付・カテゴリ・金額）                         ├ 一覧      : 全明細（ヘッダーの色・¥書式・列幅）
                                                ├ カテゴリ別: カテゴリごとの合計
                                                ├ 月別      : 縦カテゴリ × 横月の合計、予算オーバーは赤
                                                └ グラフ    : 円グラフ（カテゴリ別）・棒グラフ（月別）
```

| 前半（pandas が主役） | 後半（openpyxl が主役） |
|---|---|
| Step 0〜3：読む → 集計する → Excel に書く | Step 4〜6：見た目 → グラフ → 条件付き書式 |

「追加」の Step（本物のカード明細など）は Step 6 のあとに行う。

## ファイル構成（Step 6 までの完成形）

```
kakeibo-report/
├ data/
│  └ sample.csv            架空の明細（30 行ほど）※リポジトリに入れてよい
├ output/                  出力先 ※.gitignore で除外する
│  └ report.xlsx
├ src/kakeibo_report/
│  ├ __init__.py           main()：下の関数を順に呼ぶだけ
│  ├ load.py               CSV を読んで DataFrame を返す          （pandas）
│  ├ summarize.py          集計した Series / DataFrame を返す     （pandas）
│  ├ export.py             DataFrame を Excel の複数シートに書く   （pandas → openpyxl の橋わたし）
│  └ decorate.py           書式・グラフ・条件付き書式を付ける      （openpyxl）
├ docs/
│  ├ design.md             この設計メモ
│  └ notes/                質問メモ（pandas.md / openpyxl.md）
└ pyproject.toml
```

- 最初は `__init__.py` 1 つに全部書いてもよい。動いたらファイルに分ける
- クラスは作らない。関数をつなぐだけ
- `decorate.py` が長くなったら、`style.py`（Step 4）・`chart.py`（Step 5）・`highlight.py`（Step 6）に分けてよい

## 関数の役目

| ファイル | 関数（案） | 受け取る | 返す | 主に使うもの | Step |
|---|---|---|---|---|---|
| `load.py` | `load_csv(path)` | CSV のパス | 明細の DataFrame | `pd.read_csv`、`parse_dates` | 1 |
| `summarize.py` | `by_category(df)` | 明細 | カテゴリ別の合計（Series、index がカテゴリ） | `groupby` → `sum` | 2 |
| `summarize.py` | `by_month(df)` | 明細 | 縦カテゴリ × 横月の表（DataFrame） | `dt.to_period`、`assign`、`pivot_table` | 2 |
| `export.py` | `write_report(path, detail, by_cat, by_mon)` | 出力先・明細・カテゴリ別・月別 | なし（フォルダとファイルを作る） | `Path.mkdir`、`pd.ExcelWriter`、`to_excel(sheet_name=..., index=...)` | 3 |
| `decorate.py` | `style_sheets(wb)` | Workbook | なし（中身を書き換える） | `number_format`、`iter_rows`、`Font`、`PatternFill`、`wb.worksheets`、`column_dimensions` | 4 |
| `decorate.py` | `add_charts(wb)` | Workbook | なし（「グラフ」シートを足す） | `create_sheet`、`Reference`、`PieChart`、`BarChart`、`add_data`、`set_categories`、`add_chart` | 5 |
| `decorate.py` | `highlight_over_budget(wb, budget)` | Workbook と予算 | なし | `CellIsRule`、`conditional_formatting` | 6 |
| `__init__.py` | `main()` | なし | なし | 上の関数を順に呼ぶ | 1〜6 |

## 処理の流れ

```
main()
 │  ── pandas の担当 ──
 ├─ load_csv("data/sample.csv")      → df（明細）
 ├─ by_category(df)                  → cat（カテゴリ別の合計）
 ├─ by_month(df)                     → mon（月 × カテゴリの表）
 ├─ path = "output/report.xlsx"      （書く・開く・保存の 3 か所で使う）
 ├─ write_report(path, df, cat, mon)
 │     ├ output/ がなければ作る
 │     ├ シート「一覧」      （index=False）
 │     ├ シート「カテゴリ別」（index = カテゴリ名を A 列に）
 │     └ シート「月別」      （index = カテゴリ名を A 列に）
 │
 │  ── openpyxl の担当 ──
 ├─ load_workbook(path)              → wb
 ├─ style_sheets(wb)
 │     ├ 一覧の A 列（2 行目から）    日付を yyyy/mm/dd（時刻を消す）
 │     ├ 一覧の C 列（2 行目から）    金額を "¥"#,##0
 │     ├ カテゴリ別・月別             iter_rows(min_row=2, min_col=2) を "¥"#,##0
 │     ├ 全シートの 1 行目            青地・白の太字
 │     └ 全シート                    COLUMN_WIDTHS の列幅
 ├─ add_charts(wb)
 │     ├ シート「グラフ」を足す       create_sheet（いちばん後ろ）
 │     ├ A1  円グラフ「カテゴリ別」   データ B1:B7（見出しから）、ラベル A2:A7
 │     └ A17 棒グラフ「月別」         データ B1:D7（max_column まで）、ラベル A2:A7、軸の delete=False
 ├─ highlight_over_budget(wb, BUDGET)
 │     └ 月別の 2 行目から 1 行ずつ    A 列のカテゴリ名で予算を引き、B〜最後の列に
 │                                    CellIsRule（greaterThan 予算）を貼る。予算にないカテゴリは飛ばす
 └─ wb.save(path)
```

`main()` は `style_sheets` → `add_charts` → `highlight_over_budget` → `wb.save(path)` の順。保存は最後に 1 回だけ。

たとえると、pandas = **料理人**（材料を仕入れて料理する）、openpyxl = **盛り付け係**（お皿・飾り・ラベルを付ける）。
料理人が一度お皿に載せて（`to_excel`）、そのお皿を盛り付け係が受け取って（`load_workbook`）飾る、という受け渡しにする。

## 作る順番

| Step | やること | 動いたかの確かめ方 |
|---|---|---|
| 0 | `data/sample.csv` を作る | VSCode で開いて、列がそろっている |
| 1 | `load_csv` を書いて `print(df)` / `df.info()` | 日付の列の型が `datetime` になっている |
| 2 | `by_category` と `by_month` を書いて `print` | 合計を手で 1〜2 個計算して一致する |
| 3 | `.gitignore` に `output/` を足す → `write_report` を書く | Excel を開くとシートが 3 枚あり、数字が合っている |
| 4 | `style_sheets`：ヘッダーの色・太字、`¥#,##0`、列幅 | Excel でヘッダーに色、金額に ¥ とカンマ |
| 5 | `add_charts`：円グラフ・棒グラフ | Excel にグラフが 2 つ出て、数字と形が合う |
| 6 | `highlight_over_budget`：予算オーバーを赤 | 予算をわざと低くすると赤くなり、上げると消える |

Step ごとにブランチ → PR → マージする（まとめてもよいが、1 Step 1 PR のほうがレビューしやすい）。

## 後で決めること

### Step 0 で決める

- 列名：日本語にするか英語にするか（候補：`日付, カテゴリ, 金額, メモ`）
- 日付の形式：`2026-11-03` か `2026/11/03` か
- カテゴリの種類：5〜7 個ほど（候補：食費・日用品・交通・娯楽・光熱費・通信・その他）
- 何か月分にするか：月別の集計・棒グラフを試すため、**2〜3 か月分**にまたがるとよい
- 予算オーバーを試すため、どこかのカテゴリ・月で**わざと使いすぎ**の行を入れておく

### Step 2 で決めたこと（済）

| 決めたこと | 結果 | 理由 |
|---|---|---|
| 「月」の作り方 | `dt.to_period("M")`（`period[M]` 型） | `to_excel` でもそのまま `2026-10` と書ける |
| 元の df を変えるか | 変えない。`df.assign(月=…)` のコピーで集計する | 「一覧」シートの明細に「月」の列を混ぜないため |
| `by_month` の向き | 縦カテゴリ × 横月 | Step 6 で「この行の予算は ○ 円」と考えやすい |
| 空のマス | `fill_value=0` | 使っていない月は 0 円 |
| 合計の行・列（`margins`） | 付けない | Step 5・6 で「合計」行がグラフや予算チェックに混ざらないように |
| `by_category` の並び順 | カテゴリ名の順のまま | Step 5 の円グラフで必要なら `sort_values` を足す |

### Step 3 で決めたこと（済）

| 決めたこと | 結果 | 理由 |
|---|---|---|
| 出力ファイル名 | `output/report.xlsx` に固定 | サンプルは 3 か月分で、どの月の名前にするか決まらない。月ごとに分けるのは「追加」の Step で |
| 集計のシート | 「カテゴリ別」「月別」に分ける（`startcol` で並べない） | どちらの表も A1 から始まるので、Step 5・6 でセルの位置を考えやすい |
| `write_report` の引数 | `(path, detail, by_cat, by_mon)` と 1 つずつ受け取る | 集計が 2 つだけなので、まとめるより分かりやすい |
| 明細の `index` | `index=False` | 0, 1, 2… の連番は要らない |
| 出力先のフォルダ | `write_report` の中で `Path(path).parent.mkdir(exist_ok=True)` | 書く係が書く場所まで責任を持つ。2 回目の実行でもエラーにしない |
| 集計結果 | `main()` で一度変数に入れて、`print` と `write_report` の両方に渡す | 同じ計算を 2 回しない |

Step 3 の時点で残っていた見た目の問題（日付の時刻、¥・カンマがない、列幅がせまい）は Step 4 で直した。
（`ExcelWriter(datetime_format=...)` は openpyxl では効かなかったので、openpyxl 側の `number_format` で直している）

### Step 4 で決めたこと（済）

| 決めたこと | 結果 | 理由 |
|---|---|---|
| 飾る場所 | `write_report` の後で `load_workbook` → `style_sheets(wb)` → `wb.save` | 値を書く係（export）と飾る係（decorate）を分ける |
| `style_sheets` の返り値 | なし。保存は `main()` がする | Step 5・6 の関数も同じ wb に足してから、最後に 1 回だけ保存する |
| 日付の書式 | `yyyy/mm/dd` | 値は datetime のまま、見え方だけ変える |
| 金額の書式 | `"¥"#,##0`（定数 `YEN_FORMAT`） | ¥ とカンマ。¥ は `" "` でかこむ |
| 集計シートの金額 | 「カテゴリ別」「月別」をシート名で回し、`iter_rows(min_row=2, min_col=2)` | どちらも「2 行目から下 × B 列から右」が全部金額。列の数がちがっても同じ書き方ですむ |
| 見出しの見た目 | `4472C4`（青）の塗り、白の太字。定数 `HEADER_FONT` / `HEADER_FILL` | 全シート共通なので `wb.worksheets` で回す。色を変えるときは定数だけ直す |
| 列幅 | 固定値。定数 `COLUMN_WIDTHS`（シート名 → {列 → 幅}） | 架空データで中身の長さが分かっている。中身から計算するのは「追加」の Step で |
| ファイル分け | `decorate.py` 1 つのまま | まだ短い。長くなったら分ける |

### Step 5 で決めたこと（済）

| 決めたこと | 結果 | 理由 |
|---|---|---|
| グラフの置き場所 | 新しい「グラフ」シートにまとめる | 集計の表の上に重ならない。グラフだけを見たいときに 1 枚ですむ |
| 並べ方 | 円グラフを A1、棒グラフを A17（縦に並べる） | グラフはもともと幅 15cm・高さ 7.5cm で、15 行ほどにかかる |
| 渡す範囲 | データは見出しの行から（`titles_from_data=True`）、ラベルは 2 行目から | 1 行目を系列の名前にする。2 行目から渡すと交通が消える |
| 範囲の終わり | `max_row=src.max_row`、棒グラフは `max_col=src.max_column` | カテゴリや月が増えても書き直さずにすむ |
| 変数 | `src`・`data`・`cats` は円と棒で使い回す。グラフは `pie` / `bar` | `style_sheets` の `ws` と同じ書き方 |
| 棒グラフの軸 | `x_axis.delete = False`、`y_axis.delete = False` | 何も書かないと Excel for the web で軸が出なかった |
| タイトル | 「カテゴリ別」「月別」（元のシート名と同じ） | どの表から作ったグラフか分かる |
| 円グラフの並び順・データラベル | 付けない（カテゴリ名の順のまま、凡例で読む） | Step 5 のゴールは「グラフが出る」まで |

### Step 6 で決めたこと（済）

| 決めたこと | 結果 | 理由 |
|---|---|---|
| 予算の持ち方 | `__init__.py` の定数 `BUDGET`（カテゴリ名 → 円の辞書）。`main()` から引数で渡す | すぐ書けて、条件付き書式に集中できる。予算は家計のデータなので、見た目の決まりを置く `decorate.py` には置かない。`data/budget.csv` にするのは「追加」の Step で |
| 予算額 | 交通 3,000・光熱費 12,000・娯楽 5,000・日用品 2,000・通信 4,000・食費 12,000 | 12 月の光熱費・娯楽・日用品・食費の 4 マスが超える。通信（3,980 円）は境目の確認用 |
| 色の付け方 | 条件付き書式（`CellIsRule`）。Python では判定しない | Excel で数字を直すと、色も自動で変わる |
| ルールの単位 | 1 行に 1 ルール（範囲は `row[1].coordinate` 〜 `row[-1].coordinate`） | 1 つのルールが持てる基準は 1 つだけで、予算はカテゴリごとに違う。`row[-1]` なので月が増えても動く |
| 比べ方 | `greaterThan`（より大きい） | 予算ちょうどは予算内として扱う |
| 予算にないカテゴリ | `continue` で飛ばす | 予算がなければ、オーバーかどうかを判定できない |
| 色 | 定数 `OVER_FONT`（`9C0006` の文字）・`OVER_FILL`（`bgColor` の `FFC7CE`） | Excel 自身の「濃い赤の文字、明るい赤の背景」と同じ形。`HEADER_*` と並べて見た目の決まりを 1 か所に |
| ファイル分け | `decorate.py` 1 つのまま | 3 つの関数を合わせても 80 行ほど |

### 「追加」の Step で決める

- 追加：本物のカード明細の文字コード・列名の違いをどう吸収するか、店名からカテゴリを振る方法、前月との比較
- 追加：列幅を中身の長さから計算するか（本物のメモは長さがばらばらなので）
