# AGENTS.md - プロジェクト方針

## プロジェクト概要

Excel 作業を自動化しよう（はじめての VBA ハンズオン）のハンズオン教材。
handson-builder スキルの骨格（`sections/` ＋ Starlight の `site/`）を使っている。
サイトの部品と、`sections/` をページにする処理は、パッケージ [handson-kit](https://github.com/seekseep/handson-kit) にある。

- 題材: VBA 初心者向けの勉強会。架空の文具店（そよかぜ文具店）の月末作業（売上の集計・請求書づくり）を自動化する
- スタック: Office マクロ系。Excel（VBA）と Google スプレッドシート（Apps Script）の両方に対応し、本文は
  `:::::platform` で環境ごとに書き分ける。読者はナビゲーションバーの選択欄で環境を選ぶ
- 作るもの: 第 2 章で最初のマクロ、第 3 章で関数（SUM・SUMIF）の再現とデバッグ、第 4 章でシートとファイルの操作、
  第 5 章でボタン（スプレッドシートではメニュー）から請求書を作るマクロ。第 1 章・第 6 章・準備の章は本文だけの節
- 節の形: example 方式（Office マクロ系）。コードのある節は `example/vba/<Module>.bas` と `example/gas/<Module>.gs` を持つ。
  `::diff{file="example/vba/<Module>.bas"}` のように `example/` から書く
- 章ごとに別の練習用ブックで始め直す（第 2 章は空白のブック、第 3・4 章は `sales`、第 5 章は `invoice`）。
  そのため「前の節」（`::diff` / `::tree` の比べる相手）は同じ章の中だけでたどる（`site/astro.config.mjs` の `previousAcrossChapters`）
- 配るもの: コードの ZIP は配らない（ZIP のルート名も無い）。Excel には練習用ブック（`book/*.xlsm`・`book/*.xlsx`）、
  スプレッドシートには Google ドライブのサンプルの「コピーを作成」リンク（`sections/spreadsheets.json`）を配る

## 用語：章（セクション）と節（レクチャー）

| 用語 | 指すもの | 例 |
|---|---|---|
| **章** | `sections/<NN-section>/` | `03-reproduce-functions/` |
| **節** | `sections/<NN-section>/<NN-lecture>/` | `03-reproduce-functions/02-sum-and-sumif/` |

- 節のディレクトリは **その節を終えた時点のプロジェクト** を丸ごと持つ
  - `example/vba/*.bas`・`example/gas/*.gs` … その節を終えた状態のコード（`::tree`・`::diff` の元）
  - `stages/<name>/` … 本文の途中のデモ（`::::sheetdemo{stage="<name>"}`）に出す、その時点のコード。`::tree` には出さない
  - `book/*.xlsm` … 節を終えた状態のマクロ入りブック（Excel で配る）。`book/*.xlsx` … 節を始める状態（表計算デモが描く）。
    どちらも `tools/build_workbooks.py` が作る。`::tree` には出さない
  - `README.md` … GitHub で読む用の節の説明（ファイル一覧）
- 次の節は、前の節のディレクトリをコピーして差分を足して作る（`tools/copy-lecture.sh <前の節> <次の節>`。`stages/` はコピーしない）
- 本文は `LECTURE.md`（`docs: true`）
- 章の直下には README を置かない
- 説明図は `images/` に SVG で置く（`00-thumbnail.svg` を先頭サムネに）。図は genfig で `images/NN-xxx.py` から
  同じ名前の `.svg` を作る

## スキル（サブモジュール）

教材づくりで使うスキルは `.claude/skills/<name>` にサブモジュールで入れている。

| パス | リポジトリ |
|---|---|
| `.claude/skills/genfig` | `seekseep/genfig-skill` |

- clone するときは `git clone --recurse-submodules`、clone 済みなら `git submodule update --init`
- スキルを直すときは、スキルのリポジトリに PR を出してマージし、`git submodule update --remote` で上げてからコミットする

## 本文の書き方（センチネル）

書き方の一覧は handson-builder の `references/conventions.md`。よく使うもの:

- コードの変更は `::diff{file="example/vba/Invoice.bas"}` で示す。前の節の同じファイルとの差分を実ファイルから生成する
  （handson-kit がする）。新規ファイルは全行 `+`。本文にコードを手で二重に書かない
  - `::diff` は先頭に「`example/vba/Invoice.bas` を変更する」の見出しを自動で付ける（前の節に無ければ「作成する」、
    消したなら「削除する」）。本文に見出しと重なる文は書かない
  - Excel とスプレッドシートで別のファイルなので、`:::::platform` の `::::excel` に `.bas`、`::::sheets` に `.gs` の `::diff` を置く
  - 1 つの節で Sub を 1 つずつ足して、そのたびに実行して確かめる（途中の段階を順に見せる）ときは、手順のコードを本文に残す
    （途中の状態は `stages/` に置いて `::::sheetdemo{stage=...}` で見せる）。最終形は `::tree` で見える
- ページの最後は「この節を終えたときのディレクトリ」見出し → `::tree[この節の完成コード]` → `:::download` → `:::faq`
  - `::tree[...]` の `[...]` はエディタのヘッダの文言（この教材の拡張）。本文から「この節の完成コード」の名前で指している
  - `:::download` には `[...](./done-book)`（節を終えた状態のブック）と `[...](./done-spreadsheet)`（節を終えた状態の
    スプレッドシートの「コピーを作成」）を置く。スプレッドシートのリンクは選んでいる環境がスプレッドシートのときだけ、
    ブックのリンクは Excel のときだけ出る（`remark-download.mjs`）
- 節を始める状態は、冒頭の `:::download` に `[...](./start-book)` と `[...](./start-spreadsheet)` で配る
  （同じ章の前の節を終えた状態のブック。章の最初の節は `.xlsx`。handson-kit がする）
- 表計算のデモは `::::sheetdemo`、コードとシートの横並びは `::sheetcode`、デバッガーの操作は `::::debugdemo`
- よくある質問は `:::faq`、注意は `:::warning` / `:::danger` / `:::notice`
- 「次へ」の見出しやリンクは書かない（Starlight の前へ／次へと重複するため）

## サイト（site/）の開発

パッケージマネージャは **pnpm**（`site/package.json` の `packageManager` で固定）。

```sh
cd site
pnpm install
pnpm run dev      # http://localhost:4321（sections/ の変更もすぐ出る）
pnpm run build    # 本番ビルド
```

- `::tree`・`::diff` は `git ls-files --cached --others --exclude-standard` の結果を使う。
  `.gitignore` 済みのもの（`node_modules/`・`dist/` など）は入らない
- `site/public/downloads/` には handson-kit が練習用ブックをコピーする（ZIP にはしない）

## サイトへの公開ルール

- frontmatter に `docs: true` を持つマークダウンだけがサイトに載る
- サイトのトップは `sections/INTRODUCTION.md`（ルートの `README.md` は GitHub で読む用）
- 文章は必ず `sections/` 側に書く。`site/src/content/docs/` は自動生成なので直接編集しない
- 相対リンクは handson-kit が自動変換する（他の節 → サイト内 URL、ソースコード → GitHub blob、
  画像 → GitHub raw、`./start-book` / `./done-book` → 練習用ブック、`./start-spreadsheet` / `./done-spreadsheet` →
  サンプルのスプレッドシートの「コピーを作成」）
