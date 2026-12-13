---
docs: true
title: 表の構造
---

# 表の構造

:::::platform
::::excel
![Excel の中にブック、ブックの中にシート、シートの中にセル](./images/00-thumbnail.svg)
::::
::::sheets
![スプレッドシートの中にシート、シートの中にセル](./images/00-thumbnail-gas.svg)
::::
:::::

第 3 章の集計は関数で十分でした。第 4 章では、**関数ではできない操作** をマクロでやってみせます。その前に、:excel[VBA から Excel]:sheets[Apps Script からスプレッドシート]がどう見えているかを整理します。

手元で一緒に動かしたい人は、練習用ブックを用意してください（見ているだけでも大丈夫です）。

:::download
[練習用ブックをダウンロード](./done-book)
[サンプルのスプレッドシートをコピー](./done-spreadsheet)
:::

:::::platform
::::excel
練習用ブック（ダウンロードした `sales-4-1.xlsm`）は第 3 章と同じ売上明細で、金額（F 列）まで埋まっています。デモのコードも入っているので、VBE（:kbd[Alt+F11]）を開き、左の一覧の `ObjectDemo` をダブルクリックしてから、マクロの中をクリックして **▶** で実行します。開くときに [マクロを有効にする](../../03-reproduce-functions/02-sum-and-sumif/LECTURE.md#ダウンロードしたブックのマクロを有効にする) 必要があります。
::::
::::sheets
練習用のスプレッドシート（上のボタンでコピーするサンプル）は第 3 章と同じ売上明細で、金額（F 列）まで埋まっています。デモのコードも入っているので、Apps Script エディタから実行します。
::::
:::::

## 表は部品の入れ子でできている

:excel[VBA から見ると、Excel は]:sheets[Apps Script から見ると、スプレッドシートは]「部品の中に部品が入っている」構造になっています。この部品のことを **オブジェクト** と呼びます。外側から内側へ、`.`（ドット）でたどって指定します。

:::::platform
::::excel
![VBA から見た Excel の入れ子。Excel そのもの（Application）の中にブック（Workbook）、その中にシート（Worksheet）、その中にセル・範囲（Range）がある。ThisWorkbook . Worksheets("売上") . Range("B2") . Value は「このブックの」「売上シートの」「B2 セルの」「値」と読み、先頭の ThisWorkbook と Worksheets("売上") を省略すると、いま開いているシートが対象になる](./images/01-nesting.svg)
::::
::::sheets
![Apps Script から見たスプレッドシートの入れ子。スプレッドシート（Spreadsheet）の中にシート（Sheet）、その中にセル・範囲（Range）がある。ss.getSheetByName('売上').getRange('B2').getValue() は「このスプレッドシートの」「売上シートの」「B2 セルの」「値を読む」と読む](./images/02-nesting-gas.svg)
::::
:::::

第 2〜3 章で書いた :excel[`Range("B2")`]:sheets[`sheet.getRange('B2')`] は、:excel[ブックとシートを省略した書き方]:sheets[シートを先に変数に入れてからたどる書き方]です。

オブジェクトの後ろに `.` で付けるものには、2 種類あります。

:::::platform
::::excel
![プロパティは部品の状態で、読んだり書き換えたりできる（.Value 値、.Name 名前、.Interior.Color 背景色）。メソッドは部品にさせる動作（.Copy コピー、.Delete 削除、.Add 追加）](./images/03-property-method.svg)
::::
::::sheets
![get／set は部品の状態で、get で読み set で書き換える（.getValue() 値を読む、.setValue() 値を書く、.setBackground() 背景色）。それ以外は部品にさせる動作（.copyTo() コピー、.deleteSheet() 削除、.insertSheet() 追加）](./images/03-property-method-gas.svg)
::::
:::::

:::::platform
::::excel
### デモ: 部品をたどってみる（`ShowObjects`）

`Debug.Print` で、ブックの名前やシートの数をイミディエイト ウィンドウ（:win[:kbd[Ctrl+G]]:mac[「表示」→「イミディエイト ウィンドウ」]）に書き出します。

```vb
Debug.Print "ブックの名前: " & ThisWorkbook.Name
Debug.Print "シートの数: " & ThisWorkbook.Worksheets.Count
Debug.Print "1 枚目のシート: " & ThisWorkbook.Worksheets(1).Name
Debug.Print "売上!B2 の値: " & ThisWorkbook.Worksheets("売上").Range("B2").Value
```
::::
::::sheets
### デモ: 部品をたどってみる（`showObjects`）

スプレッドシートも同じ入れ子です（スプレッドシート → シート → セル）。`console.log` で実行ログに書き出します。

```js
const ss = SpreadsheetApp.getActiveSpreadsheet();
console.log('スプレッドシートの名前: ' + ss.getName());
console.log('シートの数: ' + ss.getSheets().length);
console.log('1 枚目のシート: ' + ss.getSheets()[0].getName());
console.log('売上!B2 の値: ' + ss.getSheetByName('売上').getRange('B2').getValue());
```
::::
:::::

ブラウザ上で再現したデモで、何が書き出されるかを見てみましょう。

:::::platform
::::excel
VBE で `ShowObjects` の中をクリックし、ツールバーの **▶**（Sub/ユーザー フォームの実行）を押します。
::::
::::sheets
Apps Script エディタの関数の選択欄で `showObjects` を選び、「▶ 実行」を押します。
::::
:::::

::::sheetdemo[ShowObjects を実行すると、ブックとシートの情報が書き出される]{book="book/sales.xlsx" sheet="売上" macro="ShowObjects"}
log = ブックの名前: sales-4-1.xlsm
log = シートの数: 1
log = 1 枚目のシート: 売上
log = 売上!B2 の値: あおば設計事務所
log.sheets = スプレッドシートの名前: 4-1 Excel は部品の入れ子（完成） のコピー
log.sheets = シートの数: 1
log.sheets = 1 枚目のシート: 売上
log.sheets = 売上!B2 の値: あおば設計事務所
::::

## シートを変数に入れる（Set）

同じシートを何度も使うときは、変数に入れておくと短く書けます。

:::::platform
::::excel
```vb
Dim salesSheet As Worksheet
Set salesSheet = Worksheets("売上")

salesSheet.Range("A1").Value = "日付"
```

数や文字列ではなく **オブジェクトを変数に入れるときは、先頭に `Set` を付けます**。付け忘れると「オブジェクト変数または With ブロック変数が設定されていません」というエラーになります。よく出るエラーなので覚えておいてください。
::::
::::sheets
```js
const salesSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('売上');

salesSheet.getRange('A1').setValue('日付');
```

GAS では、数や文字列と同じように `const` で入れるだけです。VBA のような `Set` はありません。
::::
:::::

## この節を終えたときのディレクトリ

::tree[この節のデモのコード]

:::faq

### `.` でたどる名前（`Interior.Color` など）を全部覚えないといけませんか？

覚えなくて大丈夫です。VBE で部品の後ろに `.` を打つと、使える候補が一覧で出ます。

### `Set` を付けるかどうか、どう見分ければよいですか？

数・文字列・日付には付けず、`Worksheet` や `Range` のような部品（オブジェクト）には付けます。

### 「マクロの記録」で作ったコードには `Select` や `Activate` がたくさん出てきます。書いたほうがよいですか？

書かなくて大丈夫です。`Worksheets("売上").Range("B2").Value = ...` のように部品を直接指せば、選ぶ必要はありません。

### イミディエイト ウィンドウが見つかりません

VBE の「表示」→「イミディエイト ウィンドウ」で開きます:win[（:kbd[Ctrl+G] でも開きます）]。

:::
