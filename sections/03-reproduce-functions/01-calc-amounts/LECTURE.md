---
docs: true
title: 金額を計算する
---

# 金額を計算する

![同じ集計を、関数と VBA の 2 通りで出して見比べる](./images/00-thumbnail.svg)

そよかぜ文具店の 10 月の売上明細を集計します。まず Excel 関数で答えを出し、**同じ答えを VBA でも出します**。

この節では、関数で答えを用意したあと、各行の金額（単価 × 数量）を VBA で計算します。

![関数で答えを用意してから、各行の金額を VBA で出し、2 つを見比べる](./images/02-this-lecture.svg)

## 準備

:::download
[練習用ブックをダウンロード](./start-book)
[サンプルのスプレッドシートをコピー](./start-spreadsheet)
:::

マクロは、本文に沿って自分で書いていきます。節の最後の「この節の完成コード」からは、この節を終えた状態のブック（Excel は `.xlsm`、スプレッドシートは **完成版のスプレッドシートをコピー**）と完成コードを手に入れられます。答え合わせ用なので、まずは自分で入力し、詰まったときに見てください。

### マクロ有効ブックとして保存

:::::platform
::::excel
1. ダウンロードした練習用ブック `sales-3-1-start.xlsx`（マクロなし）を Excel で開く（保護ビューの黄色いバーが出たら「編集を有効にする」）
2. すぐに「名前を付けて保存」で **Excel マクロ有効ブック（\*.xlsm）** として保存する
3. 「開発」→「Visual Basic」で VBE を開き、「挿入」→「標準モジュール」
::::
::::sheets
スプレッドシートは、保存の形式を選ぶ必要はありません。コピーを作れば、そのままコードを書けます。

1. 上の **サンプルのスプレッドシートをコピー** を押し、「コピーを作成」を押す（自分のドライブにコピーができて開きます）
2. コピーしたスプレッドシートで「拡張機能」→「Apps Script」
::::
:::::

### シートの内容

「売上」シートの中身はこうなっています。

![売上シートの構成。A〜F 列が明細、H〜J 列が集計欄](./images/01-sheet-layout.svg)

## まずは関数で解く

VBA の前に、関数で答えを出しておきます。これが VBA の答え合わせになります。

| セル | 入れる式 | 意味 |
|---|---|---|
| F2 | `=D2*E2` | 金額 = 単価 × 数量。F31 までコピーする |
| I2 | `=SUM(F2:F31)` | 売上合計 |
| I5 | `=SUMIF($B$2:$B$31, H5, $F$2:$F$31)` | H5 の顧客の合計。I9 までコピーする |

それぞれの式が何をしているのかを、デモで 1 つずつ見てみましょう。色の枠が、その式が読んでいるセルです。

::::formulademo[関数で集計する。色の枠は、選んだセルの式が読んでいるセル]{book="book/sales.xlsx" sheet="売上"}
F2 = =D2*E2 | D2（単価）と E2（数量）を掛けて、2 行目の金額を出します
F3:F31 <- F2 | コピーすると、式の番地が 1 行ずつずれます。F3 は `=D3*E3`、F31 は `=D31*E31` になり、どの行も自分の行の単価と数量を掛けます
I2 = =SUM(F2:F31) | F2〜F31 の 30 個の金額を全部足します
I5 = =SUMIF($B$2:$B$31, H5, $F$2:$F$31) | B 列（顧客）が H5 と同じ「ひまわり商事」の行を探し、その行の F 列（金額）だけを足します。黄色の行が足された行です
I6:I9 <- I5 | コピーすると H5 は H6、H7…とずれますが、`$` を付けた B 列と F 列の範囲は動きません。どの顧客も、同じ 30 行の中から探します
::::

I2 が **68,580**、I5（ひまわり商事）が **13,420** になれば正解です。

- [SUM 関数（Microsoft サポート）](https://support.microsoft.com/ja-jp/excel/functions/sum-function)
- [SUMIF 関数（Microsoft サポート）](https://support.microsoft.com/ja-jp/excel/functions/sumif-function)

ここまでで集計は終わりました。ここからは、同じことを VBA にやらせます。

## 1 行分の金額を VBA で出す

いきなり全部ではなく、2 行目だけをやってみます。

:::::platform
::::excel
```vb
Option Explicit

Sub CalcAmounts()
    Cells(2, 6).Value = Cells(2, 4).Value * Cells(2, 5).Value
End Sub
```

`Cells(2, 6)` は 2 行目の 6 列目、つまり F2 です。`Cells(2, 4)`（D2: 単価）と `Cells(2, 5)`（E2: 数量）を掛けて入れています。
::::
::::sheets
```js
function calcAmounts() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('売上');
  const amount = sheet.getRange(2, 4).getValue() * sheet.getRange(2, 5).getValue();
  sheet.getRange(2, 6).setValue(amount);
}
```

`getSheetByName('売上')` で「売上」シートを名前で取ってきます。`getRange(2, 6)` は 2 行目の 6 列目、つまり F2 です。
::::
:::::

書けたら実行してみましょう。

:::::platform
::::excel
「開発」タブ →「マクロ」で `CalcAmounts` を選んで「実行」を押します（VBE で `Sub` の中にカーソルを置いて `F5` でも同じです）。
::::
::::sheets
Apps Script エディタの関数の選択欄で `calcAmounts` を選び、「▶ 実行」を押します。
::::
:::::

デモでは F 列を空にしてあるので、F2 にだけ金額が入り、3 行目から下は空のままなのが分かります。

::::sheetdemo[1 行分の CalcAmounts を実行すると、F2 にだけ金額が入る]{stage="one-row" book="book/sales.xlsx" sheet="売上" macro="CalcAmounts"}
F2 = 1250
::::

手元のブックで実行すると、F2 の式 `=D2*E2` が消えて、値の `1250` に置き換わります。

![関数のセルは式が残るので D2 を直すと計算し直す。VBA が書いたセルは値だけなので、もう一度実行するまで古いまま](./images/90-formula-vs-value.svg)

:::notice[VBA が書くのは「値」]
VBA が書いた値は、元のデータを直しても変わりません。もう一度マクロを実行するまで古いままです。関数と VBA の大きな違いの 1 つです。
:::

## くり返す（For）

3 行目、4 行目…と 31 行目まで同じことをしたいので、行番号を変数 `i` にして **くり返し** ます。

![For i = 2 To 31 で i が 2, 3, 4 … 31 と変わり、1 周ごとに i 行目の D × E を F に書く](./images/03-for-loop.svg)

:::::platform
::::excel
:::code[CalcAmounts を書き換える]{filepath=Module1}
```vb
Option Explicit

Sub CalcAmounts()
    Dim i As Long

    For i = 2 To 31
        Cells(i, 6).Value = Cells(i, 4).Value * Cells(i, 5).Value
    Next i
End Sub
```
:::

`For i = 2 To 31` 〜 `Next i` の間が、`i` を 1 ずつ増やしながら 30 回くり返されます。
::::
::::sheets
:::code[calcAmounts を書き換える]{filepath=コード.gs}
```js
function calcAmounts() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('売上');
  for (let i = 2; i <= 31; i++) {
    const amount = sheet.getRange(i, 4).getValue() * sheet.getRange(i, 5).getValue();
    sheet.getRange(i, 6).setValue(amount);
  }
}
```
:::

`for (let i = 2; i <= 31; i++) { }` は「`i` を 2 から始め、31 以下のあいだ、1 ずつ増やしながら `{ }` の中をくり返す」です。
::::
:::::

F2〜F31 がすべて値で埋まり、I2 の SUM が 68,580 のままなら成功です。

::::sheetdemo[For でくり返す CalcAmounts を実行すると、F2〜F31 がすべて埋まる]{stage="for-31" book="book/sales.xlsx" sheet="売上" macro="CalcAmounts"}
F2:F31 = 1250, 2500, 1360, 1650, 1800, 6800, 360, 1200, 1250, 600, 11000, 60, 1100, 8160, 1800, 6800, 1100, 8160, 600, 120, 900, 360, 250, 1250, 250, 500, 2500, 3200, 500, 1200
::::

### 最後の行を自動で探す

`31` と書いてしまうと、11 月に明細が 40 行になったときに直す必要があります。データのある最後の行を探す書き方に変えましょう。

:::::platform
::::excel
```vb
Dim lastRow As Long
lastRow = Cells(Rows.Count, 1).End(xlUp).Row
For i = 2 To lastRow
```

![A 列のいちばん下のセルから上へ飛ぶと、データのある最後の 31 行目で止まる](./images/91-last-row.svg)

シートのいちばん下の A 列（`Cells(Rows.Count, 1)`）から `.End(xlUp)`（`Ctrl` + `↑` と同じ）で上に飛び、止まったセルの `.Row`（行番号）を `lastRow` にします。
::::
::::sheets
```js
const lastRow = sheet.getLastRow();
for (let i = 2; i <= lastRow; i++) {
```

`getLastRow()` は、データのある最後の行番号を返します。
::::
:::::

## 動かしてみる

完成した `CalcAmounts` を実行すると、F 列の 2 行目から最後の行まで、上から順に金額が入ります。ブラウザ上で再現したデモで試してみましょう。

:::::platform
::::excel
「開発」タブ →「マクロ」で `CalcAmounts` を選んで「実行」を押します。
::::
::::sheets
Apps Script エディタの関数の選択欄で `calcAmounts` を選び、「▶ 実行」を押します。
::::
:::::

::::sheetdemo[CalcAmounts を実行すると、F 列に金額が入る]{book="book/sales.xlsx" sheet="売上" macro="CalcAmounts"}
F2:F31 = 1250, 2500, 1360, 1650, 1800, 6800, 360, 1200, 1250, 600, 11000, 60, 1100, 8160, 1800, 6800, 1100, 8160, 600, 120, 900, 360, 250, 1250, 250, 500, 2500, 3200, 500, 1200
::::

## この節を終えたときのディレクトリ

::tree[この節の完成コード]

:::faq

### 実行したら、F 列の式 `=D2*E2` が消えてしまいました

正常です。VBA が F 列に値を上書きしたためです。式に戻したいときは、練習用ブックをダウンロードし直してください。

### 別のシートを開いたまま実行したら、そのシートに書き込まれました

`Cells(...)` だけだと、いま開いているシートに書き込みます。「売上」シートを表示してから実行してください（シートの指定は 4-1 で扱います）。

### `For i = 2 To 31` は、なぜ 1 からではなく 2 から始めるのですか？

1 行目は見出しだからです。1 から始めると、VBA ではエラーになり、GAS では F1 に `NaN`（数ではない）が入ります。

:::
