"""5-2: 顧客のくり返しの中に、売上のくり返しが入る（フローチャート）。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

c = Canvas(1000, 1130)
X = 400          # 本流の列
R = 770          # 右の列（内側のくり返しを抜けたあと）

def box(cx, cy, label, color="gray", w=380, h=58, scale="body", mono=False):
    if not mono:
        return c.node(cx, cy, label, shape="square", color=color, w=w, h=h, label_scale=scale)
    n = c.node(cx, cy, "", shape="square", color=color, w=w, h=h)
    c.text(cx, cy + 7, label, scale=scale, font="technical", fill="#0f172a")
    return n

def q(cx, cy, label):
    return c.node(cx, cy, label, shape="diamond", color="yellow", w=300, h=100, label_scale="body")

start = c.node(X, 45, "開始", shape="ellipse", color="gray", w=140, h=50, label_scale="body")
c0 = box(X, 130, "c = 2（最初の顧客）", color="blue", mono=True)
qc = q(X, 245, "c は最後の顧客の行まで？")
end = c.node(90, 245, "終了", shape="ellipse", color="gray", w=120, h=50, label_scale="body")
copy = box(X, 385, "テンプレートをコピー・宛名（5-1）", w=420)
init = box(X, 465, "lineRow = 12 ／ total = 0", color="yellow", mono=True)
c.text(X + 205, 470, "1 社ごとに初期化", scale="body", align="left", fill="#b45309")
i0 = box(X, 545, "i = 2（最初の売上）", color="green", mono=True)
qi = q(X, 665, "i は最後の売上の行まで？")
qk = q(X, 815, "この顧客の行？")
w = box(X, 945, "請求書の lineRow 行に書き写す\ntotal に足す・lineRow + 1", color="green", h=72)
inc_i = box(X, 1045, "i = i + 1（次の売上）", color="green", mono=True)
tot = box(R, 665, "E33 と B9 に total を書く", color="orange", w=300)
inc_c = box(R, 775, "c = c + 1（次の顧客）", color="blue", w=300, mono=True)

for a, b in [(start, c0), (c0, qc), (copy, init), (init, i0), (i0, qi), (w, inc_i), (tot, inc_c)]:
    c.link(a, b)
c.link(qc, copy)
c.link(qc, end)
c.link(qi, qk)
c.link(qi, tot)
c.link(qk, w)
for x, y, t in [(X + 14, 322, "はい"), (X + 14, 742, "はい"), (X + 14, 892, "はい"),
                (198, 230, "いいえ"), (588, 650, "いいえ"), (X - 175, 800, "いいえ")]:
    c.text(x, y, t, scale="body", align="left")

# いいえ（この顧客の行ではない）→ i = i + 1 へ（左を回る）
L1 = X - 240
c.link((qk, "w"), (L1, 815), head=False)
c.link((L1, 815), (L1, 1045), head=False)
c.link((L1, 1045), (inc_i, "w"))

# i = i + 1 → i の判定へ戻る（さらに左を回る）
L2 = X - 320
c.link((inc_i, "s"), (X, 1105), head=False)
c.link((X, 1105), (L2, 1105), head=False)
c.link((L2, 1105), (L2, 665), head=False)
c.link((L2, 665), (qi, "w"))
c.text(L2 + 10, 640, "Next i", scale="label", align="left", font="technical")

# c = c + 1 → c の判定へ戻る（右を回る）
R2 = R + 190
c.link((inc_c, "e"), (R2, 775), head=False)
c.link((R2, 775), (R2, 245), head=False)
c.link((R2, 245), (qc, "e"))
c.text(R2 - 10, 225, "Next c", scale="label", align="right", font="technical")
c.save("01-nested-loop.svg")
