# openpyxl メモ

openpyxl 3.1.5 で動かして確かめた内容。

## 目次

- [Workbook・Worksheet・Cell](#workbookworksheetcell)
- [load_workbook と save：開いて、いじって、保存する](#load_workbook-と-save開いていじって保存する)
- [セルの取り出し方](#セルの取り出し方)
- [iter_rows：範囲を 1 行ずつ回す](#iter_rows範囲を-1-行ずつ回す)
- [number_format：表示の形を変える](#number_format表示の形を変える)
- [Font と PatternFill：文字と塗りつぶし](#font-と-patternfill文字と塗りつぶし)
- [column_dimensions：列幅](#column_dimensions列幅)
- [create_sheet：シートを足す](#create_sheetシートを足す)
- [Reference：グラフに渡すセルの範囲](#referenceグラフに渡すセルの範囲)
- [PieChart・BarChart：グラフを作る](#piechartbarchartグラフを作る)
- [add_chart：グラフをシートに貼る](#add_chartグラフをシートに貼る)
- [棒グラフの軸が出ない：delete = False](#棒グラフの軸が出ないdelete--false)
- [条件付き書式：CellIsRule と conditional_formatting.add](#条件付き書式cellisrule-と-conditional_formattingadd)

## Workbook・Worksheet・Cell

**結論**：Excel ファイル全体が Workbook、シート 1 枚が Worksheet、マス 1 つが Cell。

**理由**：openpyxl は Excel の見た目そのままの入れ子でできている。書式はすべて Cell（または列）に付ける。

| openpyxl                | たとえ            | 例              |
| ----------------------- | ----------------- | --------------- |
| `Workbook`（`wb`）  | ノート 1 冊       | `report.xlsx` |
| `Worksheet`（`ws`） | ノートの 1 ページ | `wb["一覧"]`  |
| `Cell`                | ページのマス 1 つ | `ws["A1"]`    |

```python
wb.sheetnames      # ['一覧', 'カテゴリ別', '月別']
ws = wb["一覧"]
ws["A1"].value     # '日付'
```

全シートに同じことをするときは、シート名を書かずに `wb.worksheets`（Worksheet のリスト）を回す。

```python
for ws in wb.worksheets:   # 一覧 → カテゴリ別 → 月別
    print(ws.title)
```

## load_workbook と save：開いて、いじって、保存する

**結論**：`load_workbook(パス)` で開き、書式を付けて、`wb.save(パス)` で保存する。同じパスに保存すれば上書きになる。

**理由**：pandas の `to_excel` は「値を書く」だけで、書式はほとんど付けない。書き終わったファイルを openpyxl で開き直して飾る、という 2 段にすると役目が分かれる。`save` するまではファイルは変わらない。

```python
from openpyxl import load_workbook

wb = load_workbook("output/report.xlsx")
# ... 書式を付ける ...
wb.save("output/report.xlsx")
```

## セルの取り出し方

**結論**：1 マスは `ws["A1"]`、1 行は `ws[1]`、1 列は `ws["A"]`。範囲を回すなら `iter_rows`。

**理由**：`ws[1]` や `ws["A"]` はセルのタプルを返すので、そのまま `for` で回せる。見出しの行（1 行目）を飛ばしたいときは、`[1:]` で切るか `iter_rows(min_row=2)` を使う。

| 書き方                             | 返すもの                         | 例                 |
| ---------------------------------- | -------------------------------- | ------------------ |
| `ws["A1"]`                       | Cell 1 つ                        | 見出しの 1 マス    |
| `ws[1]`                          | 1 行目のセルのタプル             | 見出しの行全体     |
| `ws["C"]`                        | C 列のセルのタプル（1 行目から） | 金額の列全体       |
| `ws["C"][1:]`                    | C 列の 2 行目から                | 見出しを除いた金額 |
| `ws.max_row` / `ws.max_column` | データがある最後の行・列の番号   | `32` / `4`     |

```python
for cell in ws[1]:          # 見出しの行
    print(cell.coordinate)  # A1, B1, C1, D1

for cell in ws["C"][1:]:    # C2 から下
    print(cell.value)
```

**注意**：`ws["日付"]` のように見出しの名前では取り出せない（`ValueError: 日付 is not a valid coordinate or range`）。pandas の `df["日付"]` は列名だが、openpyxl の `ws["..."]` は Excel の住所（`A`、`A1` など）。

## iter_rows：範囲を 1 行ずつ回す

**結論**：`ws.iter_rows(min_row=2, min_col=2)` で「2 行目から下 × B 列から右」を 1 行ずつ取り出せる。1 行はセルのタプルなので、for を 2 段にする。

**理由**：何行・何列あるかを書かなくても、`max_row` / `max_col` を省くとデータの最後まで自動で回る。列の数がシートによってちがっても同じ書き方ですむ。

| シート                        | 1 回目に返るもの | 回数 |
| ----------------------------- | ---------------- | ---- |
| カテゴリ別（金額が B 列だけ） | `(B2,)`        | 6    |
| 月別（金額が B〜D 列）        | `(B2, C2, D2)` | 6    |

```python
for row in ws.iter_rows(min_row=2, min_col=2):
    for cell in row:
        cell.number_format = '"¥"#,##0'
```

## number_format：表示の形を変える

**結論**：セルの `number_format` に書式の文字列を入れると、値はそのままで見え方だけ変わる。

**理由**：Excel の「セルの書式設定 → 表示形式」と同じもの。pandas で書いた日付は `YYYY-MM-DD HH:MM:SS` になっていて時刻が見えるので、日付だけの書式に変える。金額は何も付いていない（`General`）。

| 書式の文字列                              | 3980 / 日付の見え方     |
| ----------------------------------------- | ----------------------- |
| `General`（もともと）                   | `3980`                |
| `#,##0`                                 | `3,980`               |
| `"¥"#,##0`                             | `¥3,980`             |
| `YYYY-MM-DD HH:MM:SS`（もともとの日付） | `2026-10-01 00:00:00` |
| `yyyy-mm-dd`                            | `2026-10-01`          |

```python
ws["A2"].number_format = "yyyy-mm-dd"
ws["C2"].number_format = '"¥"#,##0'   # ¥ は " " でかこむ
```

## Font と PatternFill：文字と塗りつぶし

**結論**：`cell.font = Font(...)`、`cell.fill = PatternFill(...)` のように、**新しく作って代入する**。

**理由**：スタイルは「書きかえ禁止」の部品になっていて、`cell.font.bold = True` のように一部だけ変えるとエラーになる（`AttributeError: Style objects are immutable`）。色は `"4472C4"` のような 16 進 6 けた（RGB）で書く。`PatternFill` は `fill_type="solid"`（べた塗り）を付けないと色が出ない。

| 部品            | よく使う引数               | 例                                                         |
| --------------- | -------------------------- | ---------------------------------------------------------- |
| `Font`        | `bold`、`color`        | `Font(bold=True, color="FFFFFF")`（白の太字）            |
| `PatternFill` | `fill_type`、`fgColor` | `PatternFill(fill_type="solid", fgColor="4472C4")`（青） |

```python
from openpyxl.styles import Font, PatternFill

ws["A1"].font = Font(bold=True, color="FFFFFF")
ws["A1"].fill = PatternFill(fill_type="solid", fgColor="4472C4")
```

書きかえ禁止の部品なので、1 回作って定数にしておけば、何個のセルに代入してもよい。

```python
HEADER_FONT = Font(bold=True, color="FFFFFF")

for cell in ws[1]:
    cell.font = HEADER_FONT
```

## column_dimensions：列幅

**結論**：`ws.column_dimensions["A"].width = 12` で列幅を決める。単位はだいたい「半角の文字数」。

**理由**：列幅はセルではなく列に付く設定なので、`ws["A"]`（セルのタプル）ではなく `column_dimensions` を使う。何も設定していない列は `13.0` が返る。日本語は 1 文字で半角 2 文字ぶんくらい必要。

```python
ws.column_dimensions["A"].width = 12
ws.column_dimensions["D"].width = 20
```

## create_sheet：シートを足す

**結論**：`ws = wb.create_sheet("グラフ")` で、いちばん後ろに新しいシートができる。返り値がそのシート。

**理由**：グラフは集計シートの上に重ねず、専用のシートに置くと見やすい。作ったシートは `wb["グラフ"]` でも取り出せるが、返り値をそのまま使えば 1 行ですむ。

```python
wb.sheetnames            # ['一覧', 'カテゴリ別', '月別']
ws = wb.create_sheet("グラフ")
wb.sheetnames            # ['一覧', 'カテゴリ別', '月別', 'グラフ']
```

## Reference：グラフに渡すセルの範囲

**結論**：`Reference(シート, min_col=, max_col=, min_row=, max_row=)` で「どのシートのどの範囲か」を指す。値はコピーせず、住所だけを持つ。

**理由**：Excel のグラフは「セルの範囲を見て描く」しくみ。openpyxl のグラフにも数値ではなく範囲を渡す。`max_col` を省くと `min_col` の 1 列だけになる。

| 渡すもの             | カテゴリ別シートでの範囲 | 書き方                                                        |
| -------------------- | ------------------------ | ------------------------------------------------------------- |
| データ（見出しこみ） | `B1:B7`                | `Reference(src, min_col=2, min_row=1, max_row=src.max_row)` |
| ラベル（見出しなし） | `A2:A7`                | `Reference(src, min_col=1, min_row=2, max_row=src.max_row)` |

```python
from openpyxl.chart import Reference

src = wb["カテゴリ別"]
data = Reference(src, min_col=2, min_row=1, max_row=src.max_row)
print(data)   # 'カテゴリ別'!$B$1:$B$7
```

## PieChart・BarChart：グラフを作る

**結論**：グラフを作って、`add_data(データ, titles_from_data=True)` で数値を、`set_categories(ラベル)` で項目名を渡す。

**理由**：グラフは「数値（系列）」と「項目名（カテゴリ）」の 2 つでできている。`titles_from_data=True` にすると、データの 1 行目を系列の名前（凡例）として使い、2 行目からを数値にする。そのためデータは**見出しの行から**、ラベルは**2 行目から**にする。

| データの始まり | `titles_from_data` | 系列の名前           | 数値の範囲                        |
| -------------- | -------------------- | -------------------- | --------------------------------- |
| 1 行目         | `True`             | `B1`（金額）       | `B2:B7`（正しい）               |
| 2 行目         | `True`             | `B2`（交通の金額） | `B3:B7`（交通が消える）         |
| 1 行目         | `False`            | なし                 | `B1:B7`（見出しが数値に混ざる） |

| グラフ                           | 向いている表       | 1 列 =                                         |
| -------------------------------- | ------------------ | ---------------------------------------------- |
| `PieChart`（円）               | カテゴリ別（1 列） | 円 1 つ                                        |
| `BarChart`（棒、ふつうは縦棒） | 月別（何列でも）   | 色ちがいの棒 1 組（2026-10・2026-11・2026-12） |

```python
from openpyxl.chart import BarChart, PieChart

pie = PieChart()
pie.title = "カテゴリ別"          # 付けなければタイトルなし
pie.add_data(data, titles_from_data=True)
pie.set_categories(cats)

bar = BarChart()                  # 月別は min_col=2, max_col=src.max_column で 3 列ぶん渡す
```

## add_chart：グラフをシートに貼る

**結論**：`ws.add_chart(グラフ, "A1")` で、そのセルを左上の角にしてグラフを貼る。

**理由**：グラフはセルの中に入るのではなく、シートの上に浮いている。セル番地は「どこに置くか」の目印。大きさはもともと幅 15cm・高さ 7.5cm（`chart.width` / `chart.height`）で、ふつうの列幅だと 9 列ほど、行なら 15 行ほどにかかる。2 つ並べるなら、重ならないように離して置く。

```python
ws.add_chart(pie, "A1")
ws.add_chart(bar, "J1")    # 右に並べる（または "A17" で下に並べる）
```

## 棒グラフの軸が出ない：delete = False

**結論**：棒グラフは `bar.x_axis.delete = False` と `bar.y_axis.delete = False` を書かないと、Excel for the web で軸（カテゴリ名・金額の目盛り）が出なかった。

**理由**：何も設定しないと `delete` は `None` で、ファイルに「軸を消すかどうか」が書かれない。空欄だと消すものとして扱われる。`False` にすると `<delete val="0"/>`（消さない）と書かれる。円グラフにはもともと軸がないので、この設定はいらない（項目名は凡例に出る）。

| 軸 | 意味 |
|---|---|
| `x_axis` | 横軸（棒グラフではカテゴリ） |
| `y_axis` | 縦軸（棒グラフでは金額） |

```python
bar.set_categories(cats)
bar.x_axis.delete = False
bar.y_axis.delete = False
ws.add_chart(bar, "A17")
```

## 条件付き書式：CellIsRule と conditional_formatting.add

**結論**：`CellIsRule(operator=..., formula=[基準], font=..., fill=...)` で「ルール」を作り、`ws.conditional_formatting.add("B4:D4", ルール)` で範囲に貼る。条件に合うセルだけ、Excel が開いたときに色を付ける。

**理由**：Step 4 の `cell.font = ...` は「このセルを赤く塗る」と Python で決めてしまう。条件付き書式は「5000 より大きければ赤」という**ルールだけ**をファイルに書き、判定は Excel がする。だから Excel で数字を直すと、色も自動で変わる。

| 引数 | 意味 | 例 |
|---|---|---|
| `operator` | 比べ方 | `"greaterThan"`（より大きい）、`"greaterThanOrEqual"`（以上）、`"lessThan"`、`"between"` など |
| `formula` | 比べる相手。**リスト**で渡す | `[5000]`（中で文字列 `"5000"` になる） |
| `font` | 合ったときの文字 | `Font(color="9C0006")`（濃い赤） |
| `fill` | 合ったときの塗りつぶし | `PatternFill(bgColor="FFC7CE")`（薄い赤） |

- 塗りつぶしは Step 4 の `fgColor` + `fill_type="solid"` ではなく、**`bgColor` だけ**を指定する。Excel 自身の「濃い赤の文字、明るい赤の背景」も同じ形で保存されている
- 1 つのルールが持てる基準は 1 つだけ。カテゴリごとに予算が違うなら、**行ごとに 1 ルール**を貼る
- 保存して `load_workbook` で開き直しても、ルールは残る

```python
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill

rule = CellIsRule(
    operator="greaterThan",
    formula=[5000],
    font=Font(color="9C0006"),
    fill=PatternFill(bgColor="FFC7CE"),
)
ws.conditional_formatting.add("B4:D4", rule)   # 娯楽の行の 3 か月ぶん
```

行の範囲の文字列は、行のはじめと終わりのセルの `coordinate` からも作れる。

```python
for row in ws.iter_rows(min_row=2):
    # row[0] は A 列（カテゴリ名）、row[1] 〜 row[-1] が金額
    rng = f"{row[1].coordinate}:{row[-1].coordinate}"   # "B4:D4" など
```
