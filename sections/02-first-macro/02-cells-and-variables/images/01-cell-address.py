"""セルの指し方（Excel は 01-cell-address.svg、スプレッドシートは 01-cell-address-gas.svg）。B2 は番地なら Range("B2")、番号なら Cells(2, 2)（行が先、列が後）（LINK）。

0-3 と 2-2 に同じ図を置く。直すときは両方の images/ で走らせる。
"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
sys.path.insert(0, "../../../../tools")
from genfig import Canvas
from figtable import table

def draw(ADDR, NUM, OUT):
    c = Canvas(1040, 520)
    h = 48
    widths = [56, 96, 96, 96, 96]
    gx, gy = 362, 70
    table(c, gx, gy, [
        ["", "A", "B", "C", "D"],
        ["1", "", "", "", ""],
        ["2", "", "", "", ""],
        ["3", "", "", "", ""],
        ["4", "", "", "", ""],
    ], widths, color="gray", h=h, scale="label",
        fills={(r, 0): "gray" for r in range(5)} | {(0, 2): "blue", (2, 0): "blue"})
    b2 = c.sticky(gx + 152, gy + h * 2, 96, h, color="yellow", rx=2)
    c.text(gx + 200, gy + h * 2 + h / 2 + 7, "B2", scale="label", fill="#0f172a")
    c.text(gx + 200, 56, "2 列目（B）", scale="body", fill="#1d4ed8")
    c.text(gx - 12, gy + h * 2 + h / 2 + 5, "2 行目", scale="body", fill="#1d4ed8", align="right")

    addr = c.sticky(40, 350, 290, 110, color="blue", weight="thin")
    c.text(185, 386, "番地で指す", scale="label")
    c.text(185, 428, ADDR, scale="label", font="technical", fill="#0f172a")

    num = c.sticky(710, 350, 290, 110, color="green", weight="thin")
    c.text(855, 386, "行, 列の番号で指す", scale="label")
    c.text(855, 428, NUM, scale="label", font="technical", fill="#0f172a")

    c.link((addr, "e"), (b2, "s"), route="elbow")
    c.link((num, "n"), (b2, "e"), route="elbow")
    c.text(520, 500, NUM + " は（2 行目, 2 列目）。行が先、列が後", scale="label", fill="#0f172a", font="technical")
    c.save(OUT)


draw('Range("B2")', "Cells(2, 2)", "01-cell-address.svg")
draw("getRange('B2')", "getRange(2, 2)", "01-cell-address-gas.svg")
