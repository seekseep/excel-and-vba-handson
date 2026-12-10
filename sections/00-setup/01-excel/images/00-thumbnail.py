"""0-1 サムネ: 開発タブを出す → Alt + F11 で VBE を開く（SOURCE-PATH-GOAL）。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

c = Canvas(640, 300)
c.text(320, 52, "VBA を書く前の 2 つの準備", scale="heading")
tab = c.node(170, 170, "開発タブを出す", emoji_cp="1f6e0")          # 🛠️
vbe = c.node(470, 170, "Alt + F11 で VBE", emoji_cp="1f4bb")      # 💻
c.link(tab, vbe)
c.save("00-thumbnail.svg")
