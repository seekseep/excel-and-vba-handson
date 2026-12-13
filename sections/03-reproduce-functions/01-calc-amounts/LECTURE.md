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

:::::platform
::::excel
マクロは、本文に沿って自分で書いていきます。節の最後の「この節の完成コード」から、この節を終えた状態のブック（`.xlsm`）と完成コードを受け取れます。答え合わせ用なので、まずは自分で入力し、詰まったときに見てください。

### マクロ有効ブックとして保存

1. ダウンロードした練習用ブック `sales-3-1-start.xlsx`（マクロなし）を Excel で開く（保護ビューの黄色いバーが出たら「編集を有効にする」）
2. すぐに「名前を付けて保存」で **Excel マクロ有効ブック（\*.xlsm）** として保存する
3. 「開発」→「Visual Basic」で VBE を開き、「挿入」→「標準モジュール」
::::
::::sheets
マクロは、本文に沿って自分で書いていきます。節の最後の「この節の完成コード」から、この節を終えた状態のスプレッドシート（**完成版のスプレッドシートをコピー**）と完成コードを受け取れます。答え合わせ用なので、まずは自分で入力し、詰まったときに見てください。

### スプレッドシートをコピーする

1. 上の **サンプルのスプレッドシートをコピー** を押し、「コピーを作成」を押す（自分のドライブにコピーができて開きます）
2. コピーしたスプレッドシートで「拡張機能」→「Apps Script」
::::
:::::

### シートの内容

「売上」シートの中身はこうなっています。A〜F 列が 10 月の売上明細（F 列の金額は空）、H〜J 列が集計欄です。

::::sheetdemo[練習用ブックの「売上」シート]{book="book/sales.xlsx" sheet="売上"}
::::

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

## 小計を計算する

F 列の金額（単価 × 数量の小計）を VBA で出します。いきなり全部ではなく、2 行目だけをやってみます。

:::::platform
::::excel
```vb
Option Explicit

Sub CalcAmounts()
    Cells(2, 6).Value = Cells(2, 4).Value * Cells(2, 5).Value
End Sub
```

`Cells(2, 6)` は 2 行目の 6 列目、つまり F2 です。`Cells(2, 4)`（D2: 単価）と `Cells(2, 5)`（E2: 数量）を掛けて入れています。

書けたら、VBE で `CalcAmounts` の中をクリックし、ツールバーの **▶**（Sub/ユーザー フォームの実行）を押します:win[（:kbd[F5] でも同じです）]。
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

書けたら、Apps Script エディタの関数の選択欄で `calcAmounts` を選び、「▶ 実行」を押します。
::::
:::::

::::sheetdemo[2 行目だけの CalcAmounts を実行すると、F2 にだけ金額が入る]{stage="one-row" book="book/sales.xlsx" sheet="売上" macro="CalcAmounts"}
F2 = 1250
::::

手元のブックで実行すると、F2 の式 `=D2*E2` が消えて、値の `1250` に置き換わります。

## すべての小計を計算する

3 行目から 31 行目も同じです。まずは、2 行目の行をコピーして貼り付け、行番号だけを 3、4、…、31 と書き換えてみます。

:::::platform
::::excel
::diff[CalcAmounts を書き換える（+ の行を足す）]{file="stages/all-rows/vba/SalesSummary.bas" from="." fromFile="stages/one-row/vba/SalesSummary.bas" title="Module1" heading="none" context="3"}
::::
::::sheets
::diff[calcAmounts を書き換える（- の行を消し、+ の行を足す）]{file="stages/all-rows/gas/SalesSummary.gs" from="." fromFile="stages/one-row/gas/SalesSummary.gs" title="コード.gs" heading="none" context="3"}
::::
:::::

::::sheetdemo[30 行並べた CalcAmounts を実行すると、F2〜F31 がすべて埋まる]{stage="all-rows" book="book/sales.xlsx" sheet="売上" macro="CalcAmounts"}
F2:F31 = 1250, 2500, 1360, 1650, 1800, 6800, 360, 1200, 1250, 600, 11000, 60, 1100, 8160, 1800, 6800, 1100, 8160, 600, 120, 900, 360, 250, 1250, 250, 500, 2500, 3200, 500, 1200
::::

全部の行に入りました。ただ、ほとんど同じ行が 30 行も並び、明細が 1 行増えるたびに 1 行書き足すことになります。

## For を使って繰り返す

30 行の違いは、行番号（2、3、…、31）だけです。そこで行番号を変数 `i` にして、1 行を **くり返し** 実行させます。

:::::platform
::::excel
::diff[CalcAmounts を書き換える（- の行を消し、+ の行を足す）]{file="stages/for-31/vba/SalesSummary.bas" from="." fromFile="stages/all-rows/vba/SalesSummary.bas" title="Module1" heading="none" context="3"}

`For i = 2 To 31` 〜 `Next i` の間が、`i` を 2、3、…、31 と 1 ずつ増やしながら 30 回くり返されます。コピペした 30 行と同じことを 3 行で書けました。
::::
::::sheets
::diff[calcAmounts を書き換える（- の行を消し、+ の行を足す）]{file="stages/for-31/gas/SalesSummary.gs" from="." fromFile="stages/all-rows/gas/SalesSummary.gs" title="コード.gs" heading="none" context="3"}

`for (let i = 2; i <= 31; i++) { }` は「`i` を 2 から始め、31 以下のあいだ、1 ずつ増やしながら `{ }` の中をくり返す」です。コピペした 30 行と同じことを短く書けました。
::::
:::::

::::sheetdemo[For でくり返す CalcAmounts を実行すると、コピペ版と同じく F2〜F31 がすべて埋まる]{stage="for-31" book="book/sales.xlsx" sheet="売上" macro="CalcAmounts"}
F2:F31 = 1250, 2500, 1360, 1650, 1800, 6800, 360, 1200, 1250, 600, 11000, 60, 1100, 8160, 1800, 6800, 1100, 8160, 600, 120, 900, 360, 250, 1250, 250, 500, 2500, 3200, 500, 1200
::::

## 行が増えても計算できるようにする

`31` と書いてしまうと、11 月に明細が 40 行になったときに直す必要があります。データのある最後の行を探す書き方に変えましょう。

:::::platform
::::excel
::diff[CalcAmounts を書き換える（- の行を消し、+ の行を足す）]{file="example/vba/SalesSummary.bas" from="." fromFile="stages/for-31/vba/SalesSummary.bas" title="Module1" heading="none" context="10"}

![A 列のいちばん下のセルから上へ飛ぶと、データのある最後の 31 行目で止まる](./images/91-last-row.svg)

シートのいちばん下の A 列（`Cells(Rows.Count, 1)`）から `.End(xlUp)`（:kbd[Ctrl+↑] と同じ）で上に飛び、止まったセルの `.Row`（行番号）を `lastRow` にします。
::::
::::sheets
::diff[calcAmounts を書き換える（- の行を消し、+ の行を足す）]{file="example/gas/SalesSummary.gs" from="." fromFile="stages/for-31/gas/SalesSummary.gs" title="コード.gs" heading="none" context="10"}

![getLastRow() は、データのある最後の 31 行目の行番号を返す](./images/91-last-row-gas.svg)

`getLastRow()` は、データのある最後の行番号を返します。
::::
:::::

デモでは、32 行目に明細を 1 行足してあります。コードを直さなくても、32 行目まで金額が入ります。

::::sheetdemo[明細が 32 行目まであっても、F2〜F32 がすべて埋まる]{book="book/sales.xlsx" sheet="売上" range="A1:J32" macro="CalcAmounts"}
before A32:E32 = 2026/10/31, ひまわり商事, ノート, 180, 10
F2:F31 = 1250, 2500, 1360, 1650, 1800, 6800, 360, 1200, 1250, 600, 11000, 60, 1100, 8160, 1800, 6800, 1100, 8160, 600, 120, 900, 360, 250, 1250, 250, 500, 2500, 3200, 500, 1200
F32 = 1800
::::

## この節を終えたときのディレクトリ

::tree[この節の完成コード]

:::faq

### 実行したら、F 列の式 `=D2*E2` が消えてしまいました

正常です。VBA が F 列に値を上書きしたためです。式に戻したいときは、練習用ブックをダウンロードし直してください。

### 別のシートを開いたまま実行したら、そのシートに書き込まれました

`Cells(...)` だけだと、いま開いているシートに書き込みます。「売上」シートを表示してから実行してください（シートの指定は 4-1 で扱います）。

### くり返しは、なぜ 1 行目ではなく 2 行目から始めるのですか？

1 行目は見出しだからです。1 から始めると、:excel[見出しの文字を掛け算することになり、エラーで止まります。]:sheets[F1 に `NaN`（数ではない）が入ります。]

:::
