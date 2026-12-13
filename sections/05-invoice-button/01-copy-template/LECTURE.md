---
docs: true
title: テンプレートをコピーして宛名を書く
---

# テンプレートをコピーして宛名を書く

![ボタンを押すと、5 社分の請求書シートと PDF ができる](./images/00-thumbnail.svg)

月末作業の残り、「顧客ごとに請求書を作って PDF にする」を自動化します。第 3 章の `For` と `If`、第 4 章のシート操作を組み合わせるだけで書けます。

:::::platform
::::excel
**この章の完成条件:** シートのボタンを押すと、顧客ごとの請求書シートと PDF ができる。
::::
::::sheets
**この章の完成条件:** メニューの項目を押すと、顧客ごとの請求書シートと PDF ができる。
::::
:::::

この節では、まず 1 社分の請求書シートを作って宛名を書くところまで進めます。

## 準備

:::download
[練習用ブックをダウンロード](./start-book)
[サンプルのスプレッドシートをコピー](./start-spreadsheet)
:::

:::::platform
::::excel
### マクロ有効ブックとして保存

1. ダウンロードした練習用ブック `invoice-5-1-start.xlsx` を Excel で開き、**Excel マクロ有効ブック（\*.xlsm）** として保存する。PDF はこのブックと同じフォルダにできるので、デスクトップなど分かりやすい場所に保存してください
2. 「開発」→「Visual Basic」で VBE を開き、「挿入」→「標準モジュール」
::::
::::sheets
### スプレッドシートをコピーする

1. 上の **サンプルのスプレッドシートをコピー** を押し、「コピーを作成」を押す。PDF はこのスプレッドシートと同じフォルダ（ふつうはマイドライブ）にできます
2. 「拡張機能」→「Apps Script」
::::
:::::

### シートの内容

ブックには **売上**（第 3 章と同じ 10 月の明細）、**顧客**（5 社の宛名と住所）、**請求書テンプレート**（請求書のひな形）の 3 枚のシートがあります。マクロはテンプレートをコピーし、ほかの 2 枚から値を書き込みます。

:::::platform
::::excel
この章のマクロを動かすボタンは、顧客シートの右側（F 列のあたり）に置いていきます。
::::
::::sheets
この章のマクロは、5-3 でメニューに項目を足して、そこから動かせるようにします。
::::
:::::

![請求書テンプレートのセル配置と、書く値の出どころ。E3 に今日の日付、A5〜A7 に顧客シートの 1 行（宛名・郵便番号と住所・ご担当者）、A12:E31 に売上シートのうちその顧客の行、E33 に明細の金額の合計、B9 に E33 と同じご請求金額](./images/01-template.svg)

## 1 社分の請求書シートを作る

まずは顧客シートの 2 行目（ひまわり商事）だけで考えます。テンプレートをコピーして名前を付け、宛名を書きます。

:::::platform
::::excel
```vb
Option Explicit

Sub CreateInvoices()
    Dim salesSheet As Worksheet
    Dim customerSheet As Worksheet
    Dim invoiceSheet As Worksheet
    Dim c As Long
    Dim customerName As String

    Set salesSheet = Worksheets("売上")
    Set customerSheet = Worksheets("顧客")

    c = 2
    customerName = customerSheet.Cells(c, 1).Value

    ' テンプレートを末尾にコピーして名前を付ける
    Worksheets("請求書テンプレート").Copy After:=Worksheets(Worksheets.Count)
    Set invoiceSheet = Worksheets(Worksheets.Count)
    invoiceSheet.Name = "請求書_" & customerName

    ' 宛名と発行日
    invoiceSheet.Range("A5").Value = customerName & " 御中"
    invoiceSheet.Range("A6").Value = customerSheet.Cells(c, 2).Value & " " & customerSheet.Cells(c, 3).Value
    invoiceSheet.Range("A7").Value = customerSheet.Cells(c, 4).Value
    invoiceSheet.Range("E3").Value = Date
End Sub
```

- `.Copy After:=Worksheets(Worksheets.Count)` … いちばん後ろの後ろ、つまり末尾にコピーする
- `Set invoiceSheet = Worksheets(Worksheets.Count)` … 末尾のシート（いまコピーしたもの）に `invoiceSheet` という名前を付ける
- `Date` … 今日の日付
::::
::::sheets
```js
function createInvoices() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const salesSheet = ss.getSheetByName('売上');
  const customerSheet = ss.getSheetByName('顧客');

  const c = 2;
  const customerName = customerSheet.getRange(c, 1).getValue();

  // テンプレートを末尾にコピーして名前を付ける
  const invoiceSheet = ss.getSheetByName('請求書テンプレート').copyTo(ss);
  invoiceSheet.setName('請求書_' + customerName);

  // 宛名と発行日
  invoiceSheet.getRange('A5').setValue(customerName + ' 御中');
  invoiceSheet.getRange('A6').setValue(customerSheet.getRange(c, 2).getValue() + ' ' + customerSheet.getRange(c, 3).getValue());
  invoiceSheet.getRange('A7').setValue(customerSheet.getRange(c, 4).getValue());
  invoiceSheet.getRange('E3').setValue(new Date());
}
```

- `.copyTo(ss)` … シートを同じスプレッドシートの末尾にコピーして、コピーしたシートを返す
- `new Date()` … 今の日時
::::
:::::

実行すると「請求書_ひまわり商事」シートができ、宛名が入ります。ブラウザ上で再現したデモでも試せます。

:::::platform
::::excel
ここで初めて、シートにボタンを置きます。ボタンがあれば、VBE を開かずに押すだけでマクロが動きます。

![Excel でボタンを置く手順。1「開発」タブ → 2「挿入」→ 3 フォーム コントロールの「ボタン」→ 4 空いているところをドラッグ。置くと「マクロの登録」が開く](./images/02-insert-button.svg)

1. 図の手順で、「顧客」シートの F2 のあたりにボタンを置く
2. 「マクロの登録」が開くので `CreateInvoices` を選んで「OK」
3. ボタンを右クリック →「テキストの編集」で「請求書を作る」に変える
4. セルをクリックしてボタンの選択を外してから、**請求書を作る** ボタンを押す
::::
::::sheets
Apps Script エディタの関数の選択欄で `createInvoices` を選び、「▶ 実行」を押します。
::::
:::::

::::sheetdemo[CreateInvoices を実行すると、請求書_ひまわり商事 シートができて宛名が入る]{book="book/invoice.xlsx" sheet="顧客" macro="CreateInvoices" openTab="added"}
tabs = 請求書_ひまわり商事 <- 請求書テンプレート
請求書_ひまわり商事!A5 = ひまわり商事 御中
請求書_ひまわり商事!A6 = 〒104-0000 東京都中央区ひまわり 2-4-6
請求書_ひまわり商事!A7 = 総務部 山田 様
請求書_ひまわり商事!E3 = 2026/10/31
::::

発行日（E3）には、実行した日の日付が入ります（デモでは月末の締めに合わせて 2026/10/31 にしています）。

確認したら、このシートは手で削除しておいてください（同じ名前のシートがあると次の実行がエラーになります）。

## この節を終えたときのディレクトリ

::tree[この節の完成コード]

:::faq

### `'` で始まる緑色の行は何ですか？

**コメント** です。:excel[`'`]:sheets[`//`] から行の終わりまでは、実行されないメモになります。

### 「その名前はすでに使用されています」というエラーが出ます

前に作った「請求書_ひまわり商事」シートが残っています。タブを右クリック →「削除」で消してから実行してください（5-2 で自動で消すようにします）。

### `.Copy` のあとに、なぜ `Worksheets(Worksheets.Count)` でシートを取り直すのですか？

VBA の `.Copy` は、できたシートを返さないからです。末尾にコピーしたので、末尾のシートで取り直しています。

### 発行日が `2026/10/31` ではなく `46326` のような数字になります

書き込んだセルの表示形式が日付になっていません。テンプレートの E3 に書いているかを確かめてください。

:::
