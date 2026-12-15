"""5-3: PDF ができる場所（CONTAINER）。Excel は 03-pdf-location.svg、スプレッドシートは 03-pdf-location-gas.svg。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

RED = "#b91c1c"

c = Canvas(720, 400)
c.sticky(30, 30, 660, 220, color="yellow", weight="thin", rx=12)
c.text(56, 70, "ブックと同じフォルダ（PC）", scale="label", align="left")
c.node(190, 160, "invoice.xlsm", emoji_cp="1f4d7", w=80, h=70, label_scale="label")   # 📗
c.node(500, 160, "請求書_〇〇.pdf × 5", emoji_cp="1f4c4", w=80, h=70, label_scale="label")  # 📄
c.node(90, 330, "", emoji_cp="2601", w=70, h=60)   # ☁️
c.text(150, 320, "✕ OneDrive 上のブック", scale="label", align="left", fill=RED)
c.text(150, 354, "保存先が https://… で書き出せない", scale="body", align="left")
c.save("03-pdf-location.svg")

c = Canvas(720, 320)
c.sticky(30, 30, 660, 220, color="green", weight="thin", rx=12)
c.text(56, 70, "スプレッドシートと同じドライブのフォルダ", scale="label", align="left")
c.node(190, 160, "スプレッドシート", emoji_cp="1f4ca", w=80, h=70, label_scale="label")   # 📊
c.node(500, 160, "請求書_〇〇.pdf × 5", emoji_cp="1f4c4", w=80, h=70, label_scale="label")
c.text(360, 290, "ふつうはマイドライブ", scale="label")
c.save("03-pdf-location-gas.svg")
