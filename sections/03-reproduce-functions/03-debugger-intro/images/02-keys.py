"""3-3: デバッガーの操作の押し方（表そのもの）。Excel（VBE）は 02-keys.svg、スプレッドシート（Apps Script）は 02-keys-gas.svg。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
sys.path.insert(0, "../../../../tools")
from genfig import Canvas
from figtable import table

STEPS = ["① 置く", "② 実行する", "③ 変数を見る", "④ 1 行進める", "続きを一気に", "⑤ 止める"]


def draw(title, head, keys, color, out):
    c = Canvas(720, 340)
    c.text(360, 44, title, scale="heading")
    rows = [["手順", head]] + [[s, k] for s, k in zip(STEPS, keys)]
    table(c, 40, 76, rows, [180, 460], color="blue", h=34, scale="label", fills={(0, 1): color})
    c.save(out)


draw("Excel（VBE）での押し方", "Excel（VBE）", [
    "左の灰色の帯をクリック（F9）",
    "マクロの中で F5",
    "表示 → ローカル ウィンドウ",
    "F8（Mac は ⌘ + Shift + I）",
    "F5",
    "■ リセット",
], "green", "02-keys.svg")

draw("Apps Script エディタでの押し方", "スプレッドシート（Apps Script）", [
    "行番号の左をクリック",
    "「デバッグ」（「実行」では止まらない）",
    "右の「デバッガ」パネルの「変数」",
    "ステップ オーバー",
    "再開（▶）",
    "■ 停止",
], "yellow", "02-keys-gas.svg")
