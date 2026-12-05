"""1-1: 今日の進め方。2 章 → 3 章（目標・小）→ 4 章 → 5 章（目標・中）（SOURCE-PATH-GOAL）。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

c = Canvas(1240, 330)
steps = [
    (140, "2 章", "はじめてのマクロ", "VBA を書く画面に慣れる", "1f44b", False),          # 👋
    (460, "3 章（目標・小）", "関数を VBA で", "集計をあえて VBA で\n「関数で十分」を体験", "1f9ee", True),  # 🧮
    (780, "4 章", "VBA だけの操作", "シートを作る・保存する", "1f527", False),            # 🔧
    (1100, "5 章（目標・中）", "ボタンで請求書", "押すと 5 社分の\n請求書ができる", "1f4c4", True),  # 📄
]
nodes = []
for x, chapter, title, detail, cp, goal in steps:
    if goal:
        c.sticky(x - 135, 36, 270, 280, color="yellow", weight="thin", dash="dashed")
    c.text(x, 70, chapter, scale="label")
    n = c.node(x, 160, title, emoji_cp=cp, label_scale="label")
    c.text(x, n.below(26), detail, scale="caption")
    nodes.append(n)
for a, b in zip(nodes, nodes[1:]):
    c.link(a, b)
c.save("03-roadmap.svg")
