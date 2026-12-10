"""6-3: 新しいシートを作るときの 5 つの手順（SOURCE-PATH-GOAL）。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

c = Canvas(720, 600)
steps = [
    ("1. 見せる表を描く", "最後に何を見たいか", "1f3af"),          # 🎯
    ("2. 1 件を決める", "1 行は何の 1 回か", "1f9e9"),             # 🧩
    ("3. 列を決める", "1 列に 1 種類、1 セルに 1 つの値", "1f4cf"),  # 📏
    ("4. マスタに分ける", "何度も出てくるものにコードを振る", "1f5c2"),  # 🗂️
    ("5. 入力を助ける", "テーブル・プルダウン、日付は日付で", "2705"),  # ✅
]
for k, (title, detail, cp) in enumerate(steps):
    y = 30 + k * 114
    box = c.sticky(30, y, 660, 96, color="blue" if k < 4 else "green", weight="thin")
    c.emoji(cp, 52, y + 18, 60)
    c.text(136, y + 42, title, scale="heading", align="left")
    c.text(136, y + 76, detail, scale="label", align="left")
c.save("02-design-steps.svg")
