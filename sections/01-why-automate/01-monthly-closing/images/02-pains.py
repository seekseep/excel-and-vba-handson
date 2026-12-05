"""1-1: 手作業のつらさ 4 つ（毎月・間違える・任せられない・量が増える）。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

c = Canvas(1040, 300)
c.text(520, 48, "1 時間で終わっても、手作業には 4 つのつらさが残る", scale="label")
pains = [
    (140, "毎月やってくる", "1 年で 12 時間", "1f501"),          # 🔁
    (390, "間違える", "見落とし・転記ミス\n＝信用に関わる", "274c"),  # ❌
    (640, "人に任せられない", "手順が店長の\n頭の中だけ", "1f512"),  # 🔒
    (890, "量が増えると破綻", "取引先が\n50 社になったら？", "1f4c8"),  # 📈
]
for x, title, detail, cp in pains:
    n = c.node(x, 150, title, emoji_cp=cp, label_scale="label")
    c.text(x, n.below(26), detail, scale="caption")
c.save("02-pains.svg")
