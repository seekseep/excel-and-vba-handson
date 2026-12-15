---
docs: true
title: デバッグする
---

# デバッグする

![ブレークポイントで止めて、1 行ずつ進めながら変数を見る](./images/00-thumbnail.svg)

結果がおかしいマクロを用意しました。途中の値を書き出しておかしな所に気づき、ブレークポイントで止めて原因を見つけます。題材は売上から離れて、テストの平均点です。

:::download
[練習用ブックをダウンロード](./done-book)
[サンプルのスプレッドシートをコピー](./done-spreadsheet)
:::

:::::platform
::::excel
ダウンロードした `scores-3-3.xlsm` を開きます（開くときに [マクロを有効にする](../02-sum-and-sumif/LECTURE.md#ダウンロードしたブックのマクロを有効にする) 必要があります）。マクロ `CalcAverage` がもう入っています。「開発」→「Visual Basic」で VBE を開き、左の一覧の `Average` をダブルクリックすると、コードが出ます。
::::
::::sheets
上の **サンプルのスプレッドシートをコピー** で、自分のドライブにコピーを作ります。関数 `calcAverage` がもう入っています。「拡張機能」→「Apps Script」でエディタを開き、`コード.gs` を開きます。
::::
:::::

## おかしなマクロ

「テスト」シートには 5 人の点数があり、上野さんは欠席なので空欄です。受けた 4 人（80・70・90・60 点）の平均は **75 点** のはずです。

:::::platform
::::excel
```vb
Option Explicit

Sub CalcAverage()
    Dim lastRow As Long
    Dim i As Long
    Dim total As Long
    Dim people As Long

    lastRow = Cells(Rows.Count, 1).End(xlUp).Row
    total = 0
    people = 0
    For i = 2 To lastRow
        If Cells(i, 2).Value <> "" Then
            total = total + Cells(i, 2).Value
        End If
        people = people + 1
    Next i
    Range("D2").Value = total / people
End Sub
```

VBE で `CalcAverage` の中をクリックし、ツールバーの **▶**（Sub/ユーザー フォームの実行）を押します。
::::
::::sheets
```js
function calcAverage() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('テスト');
  const lastRow = sheet.getLastRow();
  let total = 0;
  let people = 0;
  for (let i = 2; i <= lastRow; i++) {
    const score = sheet.getRange(i, 2).getValue();
    if (score !== '') {
      total = total + score;
    }
    people = people + 1;
  }
  sheet.getRange('D2').setValue(total / people);
}
```

関数の選択欄で `calcAverage` を選び、「▶ 実行」を押します。
::::
:::::

`total` に点数を足し、`people` で人数を数えて、最後に「合計 ÷ 人数」を D2（「平均点」の下）に書くマクロです。ところが、実行すると **60 点** になります。

::::sheetdemo[CalcAverage を実行すると、平均点が 75 ではなく 60 になる]{book="book/scores.xlsx" sheet="テスト" range="A1:E6" macro="CalcAverage"}
D2 = 60
::::

## 途中の値を出してみる

まずは、くり返しの中で `total`（合計）と `people`（人数）がどう変わっていくかを書き出してみます。

:::::platform
::::excel
`people = people + 1` の次の行に、次の 1 行を足します。

```vb
Debug.Print i, total, people
```

結果は **イミディエイト ウィンドウ** に出ます。VBE で開いてから、もう一度実行します。

- **Windows:** 「表示」→「イミディエイト ウィンドウ」（`Ctrl` + `G` でも開きます）
- **Mac:** 「表示」→「イミディエイト ウィンドウ」

VBE の下のほうに「イミディエイト」という枠が出れば準備できています。
::::
::::sheets
`people = people + 1;` の次の行に、次の 1 行を足します。

```js
console.log(i, total, people);
```

もう一度実行して、下の **実行ログ** を見ます。
::::
:::::

::::sheetdemo[ログを足した CalcAverage を実行すると、1 人ごとの i・total・people が出る]{stage="with-log" book="book/scores.xlsx" sheet="テスト" range="A1:E6" macro="CalcAverage"}
D2 = 60
log = 2             80            1
log = 3             150           2
log = 4             150           3
log = 5             240           4
log = 6             300           5
log.sheets = 2 80 1
log.sheets = 3 150 2
log.sheets = 4 150 3
log.sheets = 5 240 4
log.sheets = 6 300 5
::::

合計の `300` は合っていますが、最後の `people` が **5** です。受けたのは 4 人なので、人数の数え方がおかしいと分かります。4 行目（欠席の上野さん）で、`total` は増えていないのに `people` だけ増えています。

確かめたら、足した 1 行は消しておきます。

## ブレークポイントで原因を見つける

なぜ人数が増えてしまうのかを、マクロを途中で止めて 1 行ずつ見ていきます。止める場所の印を **ブレークポイント** といいます。

:::::platform
::::excel
- **置く**：止めたい行の左の灰色の帯をクリックすると、茶色の丸が付きます
- **実行する**：`CalcAverage` の中にカーソルを置いて `F5` を押すと、その行が黄色くなって止まります（黄色い行はまだ実行されていません）
- **変数を見る**：「表示」→「ローカル ウィンドウ」に、その時点の値が出ます
- **1 行進める**：:win[:kbd[F8]]:mac[:kbd[Shift+⌘+I]]
- **止める**：ツールバーの ■（リセット）
::::
::::sheets
- **置く**：止めたい行の行番号の左をクリックすると、紫の丸が付きます
- **実行する**：関数の選択欄で `calcAverage` を選んで **デバッグ** を押すと、その行に色が付いて止まります（色の付いた行はまだ実行されていません）
- **変数を見る**：右に開く「デバッガ」パネルの「変数」に、その時点の値が出ます
- **1 行進める**：「ステップ オーバー」
- **止める**：■（停止）
::::
:::::

くり返しの中の :excel[`If`]:sheets[`if`] の行にブレークポイントを置いて、`total` と `people` が変わる様子を見ます。「次へ ▶」か、光っているところを押すと 1 手ずつ進みます。

::::debugdemo[If の行で止めて、1 人ずつ total と people の変わり方を見る]{code="Average" macro="CalcAverage" book="scores-3-3.xlsm"}
break: If Cells(i, 2) | if (score
  くり返しの中の、点数があるかを調べる行にブレークポイントを置きます。
run: If Cells(i, 2) | if (score
  vars: lastRow = 6, i = 2, total = 0, people = 0
  vars.sheets: sheet = Sheet, score = 80
  1 人目（2 行目の青木さん、80 点）で止まりました。`total` も `people` もまだ `0` です。
  excel: Excel では `CalcAverage` の中にカーソルを置いてから、ツールバーの ▶ を押します。
step: total = total +
  点数が入っているので、足し算の行に進みます。
step: people = people +
  vars: total = 80
  `total` が `80` になりました。
step: Next i | for (let i
  vars: people = 1
  `people` が `1` になりました。ここまでは思ったとおりです。
continue: If Cells(i, 2) | if (score
  vars: i = 3
  vars.sheets: score = 70
  続きを実行すると、次の人（3 行目）でまた止まります。
continue: If Cells(i, 2) | if (score
  vars: i = 4, total = 150, people = 2
  vars.sheets: score = ""
  4 行目の上野さんです。欠席なので点数は空欄です。
step: people = people +
  空欄なので、足し算の行は飛ばされました。`total` は `150` のままで、ここも思ったとおりです。
step: Next i | for (let i
  vars: people = 3
  ところが `people` は `3` に増えました。欠席の上野さんまで、受けた人として数えています。
stop:
  原因が分かったので止めます。
::::

人数を数える行が :excel[`If` 〜 `End If`]:sheets[`if` の `{ }`] の外にあるので、点数が空欄の人も数えていました。最後は 5 人で割るので、300 ÷ 5 = 60 点になります。数える行を、点数があるときだけ動く場所に移します。

:::::platform
::::excel
::diff[CalcAverage を書き換える（- の行を消し、+ の行を足す）]{file="stages/fixed/vba/Average.bas" from="." fromFile="example/vba/Average.bas" title="Average" heading="none"}
::::
::::sheets
::diff[calcAverage を書き換える（- の行を消し、+ の行を足す）]{file="stages/fixed/gas/Average.gs" from="." fromFile="example/gas/Average.gs" title="コード.gs" heading="none"}
::::
:::::

もう一度実行して、D2 が 75 になれば成功です。

::::sheetdemo[直した CalcAverage を実行すると、平均点が 75 になる]{stage="fixed" book="book/scores.xlsx" sheet="テスト" range="A1:E6" macro="CalcAverage"}
D2 = 75
::::

## エラーで止まったときは

デバッガーは、エラーで止まったときにも使えます。

:::::platform
::::excel
「実行時エラー」の小窓で **デバッグ** を押すと、エラーになった行が黄色く表示され、その時点で止まった状態になります。ローカル ウィンドウで変数を確かめてから、■ で止めて直します。
::::
::::sheets
実行ログの赤いエラーに「`コード.gs:5`」のように、ファイル名と行番号が出ます。その行にブレークポイントを置いてデバッグ実行すると、エラーの直前の変数を確かめられます。
::::
:::::

どちらも「**どの行で**」「**そのとき変数が何だったか**」が分かれば、原因はかなり絞り込めます。AI に相談するときも、エラーの文面と、その行と変数の値を一緒に伝えると的確な答えが返ってきます。

## 完成チェック

- [ ] F 列の金額を VBA で埋めた（3-1）
- [ ] J2 に売上合計、J5 に顧客ごとの合計を VBA で出した（3-2）
- [ ] 平均点のマクロの間違いを、ログとブレークポイントで見つけて直した（3-3）

## この節を終えたときのディレクトリ

::tree[この節のコード（直す前の状態）]

:::faq

### 変数の値が何も表示されません

値が出るのは、マクロが **止まっているあいだだけ** です。ブレークポイントで止まった状態で、:excel[ローカル ウィンドウ]:sheets[デバッガの「変数」]を見てください。

### 黄色い行で止まったまま、先に進めなくなりました

マクロが途中で止まっている状態です。:excel[VBE のツールバーの ■（リセット）]:sheets[デバッガの ■（停止）]を押すと止まります。

### AI にコードを見せて直してもらえばよいのでは？

直ることも多いですが、合っているかを確かめるのは自分です。デバッガーで「どの行で、変数がいくつだったか」を確かめておくと、AI にも正確に伝えられます。

:::
