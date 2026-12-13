# デバッグする

本文は [LECTURE.md](./LECTURE.md)。

```text
├── book/scores.xlsm
├── book/scores.xlsx
├── example/gas/Average.gs
├── example/vba/Average.bas
├── stages/fixed/      直したあとのコード（本文の差分とデモが使う）
└── stages/with-log/   ログを書き出す 1 行を足したコード（本文のデモが使う）
```

`example/` は配る状態のコードで、**わざと間違いを残してある**（欠席の人まで人数に数える）。`book/` は練習用ブックで、`tools/build_workbooks.py` が作ります（`.xlsm` は example/ のマクロ入り、`.xlsx` は表計算デモが描く状態）。この節だけは第 3 章の売上の題材から離れて、テストの点数の表を使う。
