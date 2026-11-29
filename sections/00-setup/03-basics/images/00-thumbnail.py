"""0-3 サムネ: 同じ考え方（変数・条件・くり返し・セル）を VBA と GAS の 2 通りで書く（SPLITTING）。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

c = Canvas(900, 380)
idea = c.node(160, 190, "変数・If・For・セル", emoji_cp="1f4a1")    # 💡
vba = c.node(680, 90, "VBA（Excel）", emoji_cp="2699")              # ⚙️
gas = c.node(680, 280, "GAS（スプレッドシート）", emoji_cp="1f4dc")  # 📜
c.link(idea, vba, label="書き方 1")
c.link(idea, gas, label="書き方 2")
c.save("00-thumbnail.svg")
