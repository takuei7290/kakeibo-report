# pandas メモ

pandas 3.1.2 で動かして確かめた内容。

## 目次

- [DataFrame と Series](#dataframe-と-series)
- [read_csv と parse_dates](#read_csv-と-parse_dates)
- [型（dtype）の確かめ方](#型dtypeの確かめ方)
- [中身をのぞく：head / tail / info / shape](#中身をのぞくhead--tail--info--shape)
- [列の取り出し](#列の取り出し)
- [空欄は NaN になる](#空欄は-nan-になる)
- [groupby：グループごとに集計する](#groupbyグループごとに集計する)
- [日付から「月」を作る](#日付から月を作る)
- [pivot_table：縦 × 横のクロス集計](#pivot_table縦--横のクロス集計)
- [集計結果の並べかえ・index を列に戻す](#集計結果の並べかえindex-を列に戻す)
- [to_excel と ExcelWriter：Excel に書き出す](#to_excel-と-excelwriterexcel-に書き出す)

## DataFrame と Series

**結論**：DataFrame は「表全体」、Series は「表の 1 列」。

**理由**：pandas の表は列の集まりでできている。列を 1 本取り出すと Series になり、`sum()` などの計算は Series に対して行う。

| | たとえ | 例 |
|---|---|---|
| DataFrame | Excel のシート全体 | `df` |
| Series | シートの 1 列 | `df["金額"]` |
| index | 左端の行番号（0, 1, 2, …） | |

```python
df = pd.read_csv("data/sample.csv")
type(df)          # DataFrame
type(df["金額"])   # Series
```

## read_csv と parse_dates

**結論**：日付の列は `parse_dates=["列名"]` を付けて読む。

**理由**：付けないと日付はただの文字列（`str`）として読まれ、「月を取り出す」などの日付の操作ができない。`2026-10-01` と `2026/10/01` のどちらの形式でも日付として読める。

```python
pd.read_csv("data/sample.csv")["日付"].dtype                        # str
pd.read_csv("data/sample.csv", parse_dates=["日付"])["日付"].dtype  # datetime64[us]

df["日付"].dt.month   # 月だけを取り出す（日付型のときだけ使える）→ 10, 10, 10, ...
```

- パスは「コマンドを打った場所」から数える。`uv run` はプロジェクト直下で打つ
- `read_csv` は DataFrame のメソッドではなく、pandas の**関数**。だから `pd.read_csv(...)` と書き、`df.read_csv` とは書かない
- 引数は 44 個あるが、よく使うのは次のとおり

| 引数 | 何をするか | 例 |
|---|---|---|
| 1 つ目（パス） | 読むファイル | `"data/sample.csv"` |
| `parse_dates` | 日付として読む列 | `parse_dates=["日付"]` |
| `usecols` | 読む列をしぼる | `usecols=["日付", "金額"]` |
| `nrows` | 先頭から何行だけ読むか | `nrows=3` |
| `dtype` | 列の型を自分で決める | `dtype={"金額": "float64"}` |
| `encoding` | 文字コード。省略すると UTF-8 | `encoding="cp932"`（Shift_JIS の CSV） |

- ファイルがないと `FileNotFoundError`、文字コードが合わないと `UnicodeDecodeError`

## 型（dtype）の確かめ方

**結論**：`df.dtypes` か `df.info()` で列ごとの型を見る。

**理由**：型がちがうと計算できない。CSV の書き方しだいで型が変わる。

| 型 | 意味 | どんなとき |
|---|---|---|
| `int64` | 整数 | 数字だけで、空欄がない |
| `float64` | 小数 | 数字の列に空欄が 1 つでもある（空欄が NaN になるため） |
| `str` | 文字 | 文字の列、または `"1,200"` のようにカンマ付きの数字 |
| `datetime64[us]` | 日時 | `parse_dates` で指定した列 |

```python
df.dtypes
# 日付      datetime64[us]
# カテゴリ             str
# 金額             int64
# メモ               str
```

## 中身をのぞく：head / tail / info / shape

**結論**：まず `head()` と `info()` で、ちゃんと読めたかを確かめる。

| 書き方 | 何が分かるか |
|---|---|
| `df.head()` | 先頭 5 行（`head(10)` で 10 行） |
| `df.tail()` | 末尾 5 行 |
| `df.info()` | 行数・列名・空欄でない件数・型。自分で表示するので `print` はいらない |
| `df.shape` | `(行数, 列数)` のタプル。`()` を付けない |
| `df.columns` | 列名の一覧 |

```python
print(df.head())
df.info()
print(df.shape)   # (31, 4)
```

## 列の取り出し

**結論**：1 列なら `df["列名"]`（Series）、複数列なら `df[["列名", "列名"]]`（DataFrame）。

**理由**：`[ ]` の中にリストを渡すと「この列たちで作った表」になる。カッコが二重になるのはそのため。

```python
df["金額"].sum()          # 111190（合計）
df["金額"].max()          # 9200（最大）
df[["日付", "金額"]]       # 2 列だけの表
```

## 空欄は NaN になる

**結論**：CSV の空欄は `NaN`（値がない、という印）として読まれる。

**理由**：空欄を 0 や空の文字にすると「本当に 0」と区別がつかないため。数字の列に NaN が入ると、列全体が `float64` になる。

```python
df["メモ"].isna().sum()   # 2（空欄の数）
```

## groupby：グループごとに集計する

**結論**：`df.groupby("分ける列")["計算する列"].sum()` で「グループごとの合計」が出る。

**理由**：groupby は「同じ値の行を箱に分ける → 箱ごとに計算 → 1 つの表にまとめる」の 3 段でできている。レシートをカテゴリ別の封筒に分けて、封筒ごとに電卓をたたくイメージ。

| 書き方 | 結果 |
|---|---|
| `df.groupby("カテゴリ")["金額"].sum()` | Series（index がカテゴリ） |
| `df.groupby("カテゴリ")["金額"].agg(["sum", "count", "mean"])` | DataFrame（合計・件数・平均の 3 列） |
| `df.groupby(["月", "カテゴリ"])["金額"].sum()` | Series（index が 2 段） |

```python
df.groupby("カテゴリ")["金額"].sum()
# カテゴリ
# 交通      5400
# 光熱費    35000
# 娯楽     20180
# 日用品     4580
# 通信     11940
# 食費     34090
# Name: 金額, dtype: int64
```

### `.sum()` の前は「計算前の封筒の束」

`df.groupby("カテゴリ")["金額"]` はまだ表ではなく、`SeriesGroupBy`（分けただけで計算していない入れ物）。print しても中身は出ない。

| 書いた所まで | 型 | たとえ |
|---|---|---|
| `df.groupby("カテゴリ")` | `DataFrameGroupBy` | カテゴリ別の封筒。中身はレシートまるごと |
| `df.groupby("カテゴリ")["金額"]` | `SeriesGroupBy` | 同じ封筒。中身は金額だけ |
| `….sum()` | Series | 封筒ごとに計算した結果 |

```python
gs = df.groupby("カテゴリ")["金額"]
print(gs)                 # <pandas.api.typing.SeriesGroupBy object at 0x...>
gs.get_group("交通")       # 封筒を 1 つ開ける → Series（index は元の行番号 2, 12, 23）
for name, s in gs:        # 1 つずつ回せる。s は Series
    print(name, s.sum())
gs.size()                 # 件数：交通 3, ..., 食費 12
```

- `["金額"]` を書かないと、数字でない列（メモなど）まで計算しようとする。計算する列は先にしぼる
- 結果はカテゴリ名の**文字コード順**に並ぶ（金額順ではない）

## 日付から「月」を作る

**結論**：`df["日付"].dt.strftime("%Y-%m")` か `df["日付"].dt.to_period("M")` で `2026-10` の形の「月」が作れる。

**理由**：日付のままでは 1 日ずつ別のグループになってしまう。月ごとに集計するには、日付を「月」に丸めた列が必要。`.dt` は日付型の列だけで使える。

| 書き方 | 型 | 見た目 |
|---|---|---|
| `.dt.strftime("%Y-%m")` | `str`（ただの文字） | `2026-10` |
| `.dt.to_period("M")` | `period[M]`（「月」という型） | `2026-10` |
| `.dt.month` | `int32` | `10`（年が消えるので、年をまたぐと混ざる） |

```python
df["日付"].dt.strftime("%Y-%m")   # 2026-10, 2026-10, ...
df.groupby(df["日付"].dt.strftime("%Y-%m"))["金額"].sum()
# 2026-10    27520
# 2026-11    32410
# 2026-12    51260
```

- groupby には列名だけでなく、Series そのものも渡せる
- `df["月"] = ...` と書くと**元の df に列が増える**。増やしたくないときは `df.assign(月=...)` で、列を足したコピーを作る
- どちらの型でも `to_excel` で書き出せる（Excel では `2026-10` という文字になる）

## pivot_table：縦 × 横のクロス集計

**結論**：`df.pivot_table(index="縦", columns="横", values="計算する列", aggfunc="sum")` で、Excel のピボットテーブルと同じ表ができる。

**理由**：groupby を 2 つの列でやると縦に長い表になる。pivot_table はそれを「縦 × 横」の見やすい形に広げてくれる。

| 引数 | 何をするか | 例 |
|---|---|---|
| `index` | 縦（行）に並べるもの | `"カテゴリ"` |
| `columns` | 横（列）に並べるもの | `"月"` |
| `values` | 計算する列 | `"金額"` |
| `aggfunc` | 計算の種類。**省略すると平均（mean）** | `"sum"` |
| `fill_value` | 該当する行がないマスを埋める値（省略すると NaN） | `0` |
| `margins` / `margins_name` | 右端・下端に合計の行・列を足す | `True` / `"合計"` |

```python
df.pivot_table(index="カテゴリ", columns="月", values="金額",
               aggfunc="sum", fill_value=0, margins=True, margins_name="合計")
# 月     2026-10  2026-11  2026-12      合計
# カテゴリ
# 交通       1200     2400     1800    5400
# 光熱費     10000    11300    13700   35000
# 娯楽       1900     2500    15780   20180
# ...
# 合計      27520    32410    51260  111190
```

### Excel のピボットテーブルとの対応

Excel のピボットテーブルは、明細の列名を 4 つの箱にドラッグして集計表を作る機能。pandas の `pivot_table` はその操作をコードにしたもの。

| Excel の箱 | pandas の引数 |
|---|---|
| 行 | `index` |
| 列 | `columns` |
| 値 | `values` + `aggfunc` |
| フィルター | なし（先に `df[...]` でしぼる） |
| 総計 | `margins=True` |

- 計算の種類を指定しないと、Excel は**合計**、pandas は**平均**になる。pandas では `aggfunc="sum"` を必ず書く
- `to_excel` で書き出すのは集計済みのふつうの表。Excel のピボットテーブル機能（ドラッグで組み替えられる表）にはならない

- 結果は DataFrame
- `df.groupby(["月", "カテゴリ"])["金額"].sum().unstack()` でも同じ表になる（unstack = 縦に積んだ index を横に広げる）

## 集計結果の並べかえ・index を列に戻す

**結論**：金額順は `sort_values(ascending=False)`、index を普通の列に戻すのは `reset_index()`。

**理由**：groupby の結果は「カテゴリ」が index（左端の見出し）になる。表として扱いたいときや、Excel で普通の列にしたいときは列に戻す。

```python
s = df.groupby("カテゴリ")["金額"].sum()
s.sort_values(ascending=False)   # 光熱費 35000, 食費 34090, ...
s.reset_index()
#   カテゴリ     金額
# 0   交通   5400
# 1  光熱費  35000
```

## to_excel と ExcelWriter：Excel に書き出す

**結論**：シートが 1 枚なら `df.to_excel("a.xlsx")`。2 枚以上なら `with pd.ExcelWriter(パス) as w:` の中で `to_excel(w, sheet_name=...)` を何回も呼ぶ。

**理由**：`to_excel("a.xlsx")` は呼ぶたびにファイルを**作り直す**。2 回呼ぶと、1 回目のシートは消えて 2 回目のシートだけが残る。`ExcelWriter` は「ファイルを開いたままにしておく箱」で、`with` を抜けるときにまとめて保存する。

```python
with pd.ExcelWriter("output/report.xlsx") as w:   # engine は自動で openpyxl
    df.to_excel(w, sheet_name="一覧", index=False)
    by_category(df).to_excel(w, sheet_name="集計")
```

| 引数 | 何をするか | 省略すると |
|---|---|---|
| `sheet_name` | シート名 | `Sheet1` |
| `index` | index（左端の見出し）を書くか | `True`（書く） |
| `startrow` / `startcol` | 書き始める位置（0 始まり。`startcol=3` は D 列） | `0`（A1 から） |

- 明細の DataFrame の index は 0, 1, 2… の連番なので `index=False` にする。集計結果は index がカテゴリ名なので `index=True`（省略）のまま
- 同じ `sheet_name` に `startcol` をずらして 2 回書くと、1 枚のシートに表を並べられる
- Series も `to_excel` できる。見出しは「index の名前」と「Series の名前」（`カテゴリ` / `金額`）
- `to_period("M")` の月の見出しは、Excel では文字列 `2026-10` になる
- 日付の列は `2026-10-01 00:00:00` の形で書かれる。`ExcelWriter(..., datetime_format="YYYY-MM-DD")` は openpyxl では効かなかった。見た目は openpyxl の `number_format` で直す
- 出力先のフォルダがないと `OSError: Cannot save file into a non-existent directory`。先に作っておく

```python
from pathlib import Path
Path("output").mkdir(exist_ok=True)   # すでにあってもエラーにしない
```
