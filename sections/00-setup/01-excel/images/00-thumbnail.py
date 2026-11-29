"""0-1 サムネ: 開発タブを出す → Alt + F11 で VBE を開く → .xlsm で保存する（SOURCE-PATH-GOAL）。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

c = Canvas(880, 300)
c.text(440, 52, "VBA を書く前の 3 つの準備", scale="heading")
tab = c.node(150, 170, "開発タブを出す", emoji_cp="1f6e0")          # 🛠️
vbe = c.node(440, 170, "Alt + F11 で VBE", emoji_cp="1f4bb")      # 💻
save = c.node(730, 170, ".xlsm で保存", emoji_cp="1f4be")          # 💾
c.link(tab, vbe)
c.link(vbe, save)
c.save("00-thumbnail.svg")
