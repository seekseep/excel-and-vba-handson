"""0-1: 変数の宣言を強制する設定の場所（Mac はメニューが画面いちばん上のメニューバーにある）。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

c = Canvas(720, 300)
steps = [
    ("1", "「ツール」", "Mac は画面の\nいちばん上"),
    ("2", "「オプション」", "開いた画面の\n「編集」タブ"),
    ("3", "☑ 変数の宣言を\n強制する", "チェックを入れて\n「OK」"),
]
W, H, GAP = 210, 230, 35
prev = None
for k, (num, big, small) in enumerate(steps):
    x = 20 + k * (W + GAP)
    s = c.sticky(x, 35, W, H, color="yellow" if k == 2 else "blue", weight="thin")
    c.text(x + 26, 70, num, scale="heading")
    c.text(x + W / 2, 125, big, scale="title")
    c.text(x + W / 2, 210, small, scale="label")
    if prev:
        c.link(prev, s)
    prev = s
c.save("02-option-explicit.svg")
