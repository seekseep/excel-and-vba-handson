"""0-2 サムネ: 練習用のシートをコピー → Apps Script エディタを開く → 初回だけ承認する（SOURCE-PATH-GOAL）。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

c = Canvas(880, 300)
c.text(440, 52, "GAS を書く前の 3 つの準備", scale="heading")
copy = c.node(150, 170, "シートをコピー", emoji_cp="1f4c4")         # 📄
editor = c.node(440, 170, "Apps Script を開く", emoji_cp="1f4dc")  # 📜
auth = c.node(730, 170, "初回だけ承認", emoji_cp="1f511")           # 🔑
c.link(copy, editor)
c.link(editor, auth)
c.save("00-thumbnail.svg")
