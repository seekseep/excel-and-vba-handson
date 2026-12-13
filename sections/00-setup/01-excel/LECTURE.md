---
docs: true
title: Excel の準備
---

# Excel の準備

![開発タブを出し、Alt + F11 で VBE を開く](./images/00-thumbnail.svg)

VBA を書いて動かすまでの準備です。始める前に一度通しておくと、すぐに手を動かせます。

## 使える Excel

| 環境 | VBA | 補足 |
|---|---|---|
| Windows の Excel（Microsoft 365 / 2021 / 2019） | ◯ | 教材はこれを前提に書いています |
| Mac の Excel（Microsoft 365） | ◯ | ショートカットと PDF の保存先が少し違います |
| Excel for the web（ブラウザ版） | ✕ | VBA は動きません。[スプレッドシート](../02-sheets/LECTURE.md) で参加してください |
| iPad / スマートフォンの Excel | ✕ | 同上 |

会社の PC では、情報システム部門の方針でマクロが禁止されていることがあります。その場合は無理に設定を変えず、個人の PC かスプレッドシートで参加してください。

## 開発タブを表示する

VBA の入口は「開発」タブです。初期状態では隠れています。

**Windows:** 「ファイル」→「オプション」→「リボンのユーザー設定」で、右側の一覧の **開発** にチェックを入れて「OK」。

**Mac:** メニューバーの「Excel」→「環境設定」→「リボンとツールバー」で、**開発** にチェックを入れて「保存」。

リボンに「開発」タブが出れば完了です。

詳しい手順は Microsoft の公式ドキュメントにもあります。

- [[開発] タブを表示する（Microsoft サポート）](https://support.microsoft.com/ja-jp/office/開発タブを表示する-e1192344-5e56-4d45-931b-e5fd9bea2d45)
- [Office VBA の基礎知識 ― [開発] タブを有効にするには（Microsoft Learn）](https://learn.microsoft.com/ja-jp/office/vba/library-reference/concepts/getting-started-with-vba-in-office#開発-タブを有効にするには)

## Visual Basic Editor（VBE）を開く

VBA を書く専用の画面です。どちらも「開発」タブ →「Visual Basic」でも開けます。

**Windows:** `Alt` + `F11` を押す。

**Mac:** `Option` + `F11` を押す（効かないときは `fn` も一緒に押す）。

![Mac の Excel で開いた VBE（Microsoft Visual Basic）の画面。左上にプロジェクト（VBAProject の Sheet1・ThisWorkbook）、左下にプロパティ、右下にイミディエイトのウィンドウがある](./images/01-vbe-window.jpg)

※ 画面は Mac の Excel です。Windows でも、ウィンドウの並びは同じです。

- [Office VBA の基礎知識 ― マクロと Visual Basic Editor（Microsoft Learn）](https://learn.microsoft.com/ja-jp/office/vba/library-reference/concepts/getting-started-with-vba-in-office#マクロと-visual-basic-editor)
- [Excel のキーボード ショートカット（Microsoft サポート）](https://support.microsoft.com/ja-jp/office/excel-のキーボード-ショートカット-1798d9d5-842a-42b8-9c99-9b7213f0040f) … `Alt` + `F11` で VBA エディターが開くことが載っています

### 変数の宣言を強制する（おすすめ）

VBE の「オプション」の「編集」タブでチェックを入れます。開き方と項目名が Windows と Mac で違います。

**Windows:** VBE のメニュー「ツール」→「オプション」→「編集」タブで、**変数の宣言を強制する** にチェックを入れて「OK」。

**Mac:** VBE を前に出した状態で、画面いちばん上のメニューバーの「Excel」→「環境設定…」（`⌘` + `,`）→「編集」タブで、**変数宣言が必要です** にチェックを入れて「OK」。Mac の「ツール」メニューにはオプションがありません。項目名は表示が途中で切れています。

![Mac の VBE のオプション画面。「編集」タブのコードの設定に「変数宣言が必要です」のチェックがある（表示は途中で切れている）](./images/02-mac-options.jpg)

※ 画面は Mac の Excel です。

新しいモジュールの先頭に `Option Explicit` が自動で入り、変数名の打ち間違いを実行前に教えてくれるようになります。
