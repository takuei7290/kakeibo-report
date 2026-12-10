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

| シート | 1 回目に返るもの | 回数 |
|---|---|---|
| カテゴリ別（金額が B 列だけ） | `(B2,)` | 6 |
| 月別（金額が B〜D 列） | `(B2, C2, D2)` | 6 |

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
