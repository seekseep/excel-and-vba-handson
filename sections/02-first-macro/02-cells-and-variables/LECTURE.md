---
docs: true
title: セルと変数
---

# セルと変数

![セルから読んで、変数に入れて、計算して、セルに書く](./images/00-thumbnail.svg)

2-1 で作ったマクロの下に続けて書いていきます。セルに書く、セルから読んで計算する。この 2 つができれば、第 3 章の集計に必要な道具はそろいます。

## セルに書き込む

次は、メッセージではなくセルに書いてみます。さっきのマクロの下に続けて書きます。

:::::platform
::::excel
```vb
Sub WriteCells()
    Range("A1").Value = "税抜価格"
    Range("B1").Value = 1200
    Range("A2").Value = "税込価格"
End Sub
```

- `Range("A1")` … A1 のセル
- `.Value` … そのセルの値
- `=` … **右の値を左に入れる**。算数の「等しい」ではありません
::::
::::sheets
```js
function writeCells() {
  const sheet = SpreadsheetApp.getActiveSheet();
  sheet.getRange('A1').setValue('税抜価格');
  sheet.getRange('B1').setValue(1200);
  sheet.getRange('A2').setValue('税込価格');
}
```

- `SpreadsheetApp.getActiveSheet()` … いま開いているシート。`const sheet =` で `sheet` という名前を付けておき、以降はそれを使います
- `sheet.getRange('A1')` … そのシートの A1 のセル
- `.setValue(...)` … セルに値を書く
::::
:::::

2-1 と同じ手順で `WriteCells`（GAS は `writeCells`）を実行して、シートの A1・B1・A2 に値が入ったことを確かめてください。ブラウザ上で再現したデモでも試せます。

::::sheetdemo[WriteCells を実行すると、A1・B1・A2 に値が入る]{macro="WriteCells" macros="Hello,WriteCells" stage="write-cells"}
A1:B1 = 税抜価格, 1200
A2 = 税込価格
::::

セルは「行と列の番号」でも指せます。

:::::platform
::::excel
![B2 のセルは、番地なら Range("B2")、行と列の番号なら Cells(2, 2) で指す。番号は 2 行目, 2 列目の順で、行が先、列が後](./images/01-cell-address.svg)
::::
::::sheets
![B2 のセルは、番地なら getRange('B2')、行と列の番号なら getRange(2, 2) で指す。番号は 2 行目, 2 列目の順で、行が先、列が後](./images/01-cell-address-gas.svg)
::::
:::::

さっきの `WriteCells` を、行と列の番号で書き換えると次のようになります。動きはまったく同じです。

:::::platform
::::excel
:::code[WriteCells を書き換える（- の行を消し、+ の行を足す）]{filepath=Module1 offset=7 newOffset=7}
```vb
 Sub WriteCells()
-    Range("A1").Value = "税抜価格"
-    Range("B1").Value = 1200
-    Range("A2").Value = "税込価格"
+    Cells(1, 1).Value = "税抜価格"   ' A1 = 1 行目, 1 列目
+    Cells(1, 2).Value = 1200         ' B1 = 1 行目, 2 列目
+    Cells(2, 1).Value = "税込価格"   ' A2 = 2 行目, 1 列目
 End Sub
```
:::

同じ名前の `Sub` は 1 つのモジュールに 2 つ置けないので、新しく足さずに、さっきのコードを書き換えてください。
::::
::::sheets
:::code[writeCells を書き換える（- の行を消し、+ の行を足す）]{filepath=コード.gs offset=1 newOffset=1}
```js
 function writeCells() {
   const sheet = SpreadsheetApp.getActiveSheet();
-  sheet.getRange('A1').setValue('税抜価格');
-  sheet.getRange('B1').setValue(1200);
-  sheet.getRange('A2').setValue('税込価格');
+  sheet.getRange(1, 1).setValue('税抜価格'); // A1 = 1 行目, 1 列目
+  sheet.getRange(1, 2).setValue(1200);       // B1 = 1 行目, 2 列目
+  sheet.getRange(2, 1).setValue('税込価格'); // A2 = 2 行目, 1 列目
 }
```
:::

同じ名前の関数を 2 つ書くと後ろのほうだけが使われてまぎらわしいので、新しく足さずに、さっきのコードを書き換えてください。
::::
:::::

番号で指す書き方は、第 3 章で「2 行目から 31 行目まで順番に」処理するときに使います。

## セルから読んで、計算して、書く

B1 の税抜価格を読んで、税込価格（10%）を B2 に書きます。

:::::platform
::::excel
```vb
Sub CalcTaxIncluded()
    Dim price As Long
    Dim taxIncluded As Long

    price = Range("B1").Value
    taxIncluded = Int(price * 1.1)
    Range("B2").Value = taxIncluded
End Sub
```

- `Dim price As Long` … `price` という名前の **変数**（値を入れておく箱）を用意する。`As Long` は「整数を入れる箱」という意味。`Dim` は **ディム** と読みます（Dimension の略）
- モジュールの 1 行目には `Option Explicit` があります（2-1 で自動で入った行）。このおかげで、`Dim` していない名前（打ち間違いなど）を使うと、実行する前にエラーで教えてくれます
- `price = Range("B1").Value` … B1 の値を `price` に入れる
- `Int(price * 1.1)` … 1.1 倍して、小数点以下を切り捨てる
::::
::::sheets
```js
function calcTaxIncluded() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const price = sheet.getRange('B1').getValue();
  const taxIncluded = Math.floor(price * 1.1);
  sheet.getRange('B2').setValue(taxIncluded);
}
```

- `const price = ...` … `price` という名前の **変数**（値を入れておく箱）を作って、B1 の値を入れる
- `.getValue()` … セルの値を読む
- `Math.floor(price * 1.1)` … 1.1 倍して、小数点以下を切り捨てる
::::
:::::

`CalcTaxIncluded`（GAS は `calcTaxIncluded`）を実行して、B2 に `1320` と出れば成功です。

::::sheetdemo[CalcTaxIncluded を実行すると、B2 に税込価格が入る]{macro="CalcTaxIncluded" macros="Hello,WriteCells,CalcTaxIncluded"}
before A1:B1 = 税抜価格, 1200
before A2 = 税込価格
B2 = 1320
::::

B1 を `3000` に書き換えてもう一度実行すると、B2 は `3300` になります。

### 型と計算

VBA の変数には、何を入れる箱かを `As` で指定します（**型**）。この教材で使うのは次の 4 つです。

| 型 | 入れるもの | 例 |
|---|---|---|
| `Long` | 整数 | 行番号、個数、金額 |
| `String` | 文字列 | 顧客名、シート名 |
| `Double` | 小数 | 割合 |
| `Date` | 日付 | 発行日 |

計算の記号は `+`（足す）`-`（引く）`*`（掛ける）`/`（割る）です。

`=` は右側を先に計算してから、その結果を左の箱に入れます。だから同じ変数を両側に書くと、中身を入れ直せます（第 3 章の合計で使います）。

![total = total + 金額 は、右側の total + 金額 を先に計算してから、その結果を左の total の箱に入れ直す。くり返すと total は 0 → 1250 → 3750 と増えていく](./images/92-assign.svg)

GAS では型を書きません。そのかわり、あとで中身を変える変数は `let`、変えない変数は `const` で作ります。

:::notice[変数は必要なときだけ]
Excel ではセルそのものがデータの置き場所です。`Range("B1").Value * 1.1` のように、セルを直接使っても計算できます。変数は「何度も使う値」や「名前を付けたほうが読みやすい値」に絞って使えば十分です。
:::

## 保存する

:::::platform
::::excel
「ファイル」→「名前を付けて保存」で、ファイルの種類を **Excel マクロ有効ブック（\*.xlsm）** にして保存します。`.xlsx` で保存するとマクロが消えるので注意してください。

次にこのブックを開くと、上部に黄色いバー「セキュリティの警告」が出ます。自分で書いたブックなので「コンテンツの有効化」を押します。**出所の分からないブックでは押しません。**

- [Microsoft 365 ファイルでマクロを有効または無効にする（Microsoft サポート）](https://support.microsoft.com/ja-jp/office/12b036fd-d140-4e74-b45e-16fed1a7e5c6)
::::
::::sheets
スプレッドシートもスクリプトも自動で保存されます（エディタは `Ctrl` + `S` で保存）。
::::
:::::

## やってみよう

1. 送料 500 円を足した「支払金額」を A3・B3 に出すマクロを書く
2. `Hello` のメッセージを、B2 の税込価格を表示するように変える（ヒント: VBA は `"税込価格は " & Range("B2").Value & " 円です"`、GAS は `+` で文字列をつなぐ）

## この節を終えたときのディレクトリ

::tree[この節の完成コード]

:::faq

### マクロで書き込んだ結果を `Ctrl` + `Z` で元に戻せません

マクロの結果は `Ctrl` + `Z` で戻せません。実行の前に保存しておくか、スプレッドシートなら「ファイル」→「変更履歴」で戻してください。

### 保存しようとしたら「マクロなしのブックに保存できません」と出ました

`.xlsx` のまま保存しようとしています。「いいえ」を押し、**Excel マクロ有効ブック（\*.xlsm）** で保存し直してください。

### 整数なのに、なぜ `Integer` ではなく `Long` を使うのですか？

`Integer` には 32,767 までしか入らず、行番号や金額ですぐにあふれるからです。整数はすべて `Long` で書きます。

### B2 に `#####` と表示されます

列の幅が足りないだけです。列見出し（B と C）の境目をダブルクリックすると広がります。

:::
