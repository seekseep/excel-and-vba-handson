"""3-1: この節の流れ。関数で答えを用意してから、各行の金額を VBA で出して見比べる（SOURCE-PATH-GOAL）。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

c = Canvas(1000, 400)
c.text(500, 44, "この節の流れ：答えを用意してから、VBA で出す", scale="heading")

rows = c.node(80, 210, "売上明細\n30 行", emoji_cp="1f4d2", label_scale="label")        # 📒

func = c.sticky(160, 105, 320, 210, color="yellow", weight="thin")
c.text(320, 150, "① 関数で答えを用意", scale="heading")
c.text(320, 208, "F2: =D2*E2", scale="heading", font="technical")
c.text(320, 252, "F31 までコピー", scale="label")
c.text(320, 290, "SUM・SUMIF も", scale="label")

vba = c.sticky(520, 105, 320, 210, color="blue", weight="thin")
c.text(680, 150, "② VBA で金額を出す", scale="heading")
c.text(680, 208, "For i = 2 To 31", scale="heading", font="technical")
c.text(680, 252, "単価 × 数量 を", scale="label")
c.text(680, 290, "1 行ずつ F 列に書く", scale="label")

ok = c.node(925, 210, "①と②を\n見比べる", emoji_cp="2705", label_scale="label")   # ✅

c.link(rows, func)
c.link(func, vba)
c.link(vba, ok)
c.save("02-this-lecture.svg")
