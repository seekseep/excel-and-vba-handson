"""3-2: SUM と SUMIF の使いどころ。10 月の明細から「月の合計」と「顧客ごとの合計」を出す（SPLITTING + SOURCE-PATH-GOAL）。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

c = Canvas(1000, 440)
c.text(500, 44, "月末の締め：10 月の明細から 2 つの数字を出す", scale="heading")

rows = c.node(110, 240, "10 月の売上明細\n30 行・5 社", emoji_cp="1f4d2", label_scale="label")      # 📒

q_total = c.sticky(250, 90, 360, 120, color="blue", weight="thin")
c.text(430, 138, "10 月は全部でいくら？", scale="label")
c.text(430, 186, "全部の行を足す → SUM", scale="label")

q_cust = c.sticky(250, 270, 360, 120, color="yellow", weight="thin")
c.text(430, 318, "ひまわり商事にいくら請求？", scale="label")
c.text(430, 370, "その会社の行だけ → SUMIF", scale="label")

report = c.node(830, 145, "68,580 円\n店長に月の報告", emoji_cp="1f4c8", label_scale="label")   # 📈
invoice = c.node(830, 325, "13,420 円\n請求書に書く", emoji_cp="1f9fe", label_scale="label")     # 🧾

c.link(rows, q_total)
c.link(rows, q_cust)
c.link(q_total, report)
c.link(q_cust, invoice)
c.save("01-use-case.svg")
