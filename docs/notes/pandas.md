# pandas メモ

pandas 3.1.2 で動かして確かめた内容。

## 目次

- [DataFrame と Series](#dataframe-と-series)
- [read_csv と parse_dates](#read_csv-と-parse_dates)
- [型（dtype）の確かめ方](#型dtypeの確かめ方)
- [中身をのぞく：head / tail / info / shape](#中身をのぞくhead--tail--info--shape)
- [列の取り出し](#列の取り出し)
- [空欄は NaN になる](#空欄は-nan-になる)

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
