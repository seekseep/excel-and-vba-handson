"""5-3: ボタン／メニューは「イベント → 登録 → 手順のかたまり」（SOURCE-PATH-GOAL）。
Excel は 01-button-vs-menu.svg、スプレッドシートは 01-button-vs-menu-gas.svg。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

W, G, X0 = 270, 50, 30
cols = [X0 + k * (W + G) for k in range(3)]


def frame(height):
    c = Canvas(960, height)
    for x, head in zip(cols, ("イベント", "登録", "手順のかたまり")):
        c.text(x + W / 2, 44, head, scale="heading")
    return c


def box(c, x, y, color, lines, mono=()):
    n = c.sticky(x, y, W, 110, color=color, rx=8, weight="thin")
    k = len(lines)
    for i, s in enumerate(lines):
        yy = y + 55 + (i - (k - 1) / 2) * 34 + 8
        c.text(x + W / 2, yy, s, scale="label", font="technical" if i in mono else None)
    return n


def row(c, y, specs):
    nodes = [box(c, cols[i], y, *spec) for i, spec in enumerate(specs)]
    c.link(nodes[0], nodes[1])
    c.link(nodes[1], nodes[2])
    return nodes


c = frame(200)
row(c, 70, [("yellow", ["シートのボタンを押す"]),
            ("blue", ["「マクロの登録」で", "マクロを選ぶ"]),
            ("green", ["Sub", "CreateInvoices()"], (0, 1))])
c.save("01-button-vs-menu.svg")

c = frame(320)
s = row(c, 70, [("yellow", ["メニュー「請求書」の", "項目を押す"]),
                ("blue", [".addItem('項目名',", "'関数名')"], (0, 1)),
                ("green", ["function", "createInvoices()"], (0, 1))])
op = c.sticky(cols[1], 220, W, 80, color="gray", rx=8, weight="thin", dash="dashed")
c.text(cols[1] + W / 2, 254, "開いたとき（onOpen）に", scale="body")
c.text(cols[1] + W / 2, 284, "メニューを作って登録する", scale="body")
c.link(op, s[1], primary=False)
c.save("01-button-vs-menu-gas.svg")
