"""5-2（Excel は 03-delete-tabs.svg、スプレッドシートは 03-delete-tabs-gas.svg）: DeleteInvoices が消すシートと残すシート。「請求書_」で始まるかで分ける（SPLITTING）。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

def draw(code, out):
    c = Canvas(900, 360)
    c.text(450, 42, "シート名が「請求書_」で始まるか", scale="label")

    def tab(x, y, w, name, color):
        c.sticky(x, y, w, 44, color=color, rx=6, weight="thin")
        c.text(x + w / 2, y + 29, name, scale="body")

    c.text(40, 104, "◯ 残す", scale="heading", align="left", fill="#15803d")
    x = 170
    for name, w in (("売上", 80), ("顧客", 80), ("請求書テンプレート", 200)):
        tab(x, 76, w, name, "green")
        x += w + 12
    c.text(x + 10, 104, "4 文字目が「テ」なので残る", scale="body", align="left")

    c.text(40, 194, "✕ 消す", scale="heading", align="left", fill="#b91c1c")
    rows = [[("請求書_ひまわり商事", 210), ("請求書_あおば設計事務所", 250), ("請求書_みなと物産", 200)],
            [("請求書_さくら学習塾", 210), ("請求書_こもれび珈琲", 210)]]
    for r, row in enumerate(rows):
        x = 170
        for name, w in row:
            tab(x, 166 + r * 60, w, name, "red")
            x += w + 12
    c.text(450, 330, code, scale="label", font="technical")
    c.save(out)


draw('Left(ws.Name, 4) = "請求書_"', "03-delete-tabs.svg")
draw("sheet.getName().startsWith('請求書_')", "03-delete-tabs-gas.svg")
