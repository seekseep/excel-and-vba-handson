"""4-1: オブジェクトの 2 種類の要素。プロパティ（状態）とメソッド（動作）を左右に分ける（SPLITTING）。

キャンバスを表示幅（720px）にして、座標と字の大きさを表示どおりにしている。
"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

def draw(groups, out):
    c = Canvas(720, 300)
    c.text(360, 34, "部品（オブジェクト）の後ろに . を付けて書くもの", scale="label")
    for x, color, head, sub, rows in groups:
        w = 336
        c.sticky(x, 56, w, 228, color=color, weight="thin")
        c.text(x + w / 2, 90, head, scale="label", fill="#0f172a")
        c.text(x + w / 2, 116, sub, scale="label")
        for i, (code, meaning) in enumerate(rows):
            y = 134 + i * 48
            c.sticky(x + 24, y, w - 48, 38, color=color, rx=8, weight="thin")
            c.text(x + 40, y + 25, code, scale="label", font="technical", weight="700",
                   fill="#0f172a", align="left")
            c.text(x + w - 40, y + 25, meaning, scale="label", align="right")
    c.save(out)


# Excel 用
draw([
    (16, "blue", "プロパティ ＝ 部品の状態", "読んだり書き換えたりできる",
     [(".Value", "値"), (".Name", "名前"), (".Interior.Color", "背景色")]),
    (368, "purple", "メソッド ＝ 部品にさせる動作", "部品に命令して動かす",
     [(".Copy", "コピー"), (".Delete", "削除"), (".Add", "追加")]),
], "03-property-method.svg")

# スプレッドシート（Apps Script）用。値は get／set の組で読み書きする
draw([
    (16, "blue", "get／set ＝ 部品の状態", "get で読み、set で書き換える",
     [(".getValue()", "値を読む"), (".setValue()", "値を書く"), (".setBackground()", "背景色")]),
    (368, "purple", "それ以外 ＝ 部品にさせる動作", "部品に命令して動かす",
     [(".copyTo()", "コピー"), (".deleteSheet()", "削除"), (".insertSheet()", "追加")]),
], "03-property-method-gas.svg")
