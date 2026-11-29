"""6-1: 人が見るために整えた表を、1 行に 1 件のデータの表に並べ直す（SOURCE-PATH-GOAL）。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
sys.path.insert(0, "../../../../tools")
from genfig import Canvas
from figtable import table

c = Canvas(920, 400)
x0, h0 = 40, 32
c.text(x0 + 156, 80, "人が見るために整えた表", scale="heading")
left = table(c, x0, 124, [
    ["顧客", "商品", "10月", "11月"],
    ["", "付箋", "5", "3"],
    ["", "ノート", "2", "4"],
    [("小計", 2), "7", "7"],
    [("", 4)],
    ["", "付箋", "10", "6"],
    ["", "ホッチキス", "1", "2"],
], [110, 90, 56, 56], color="orange", h=h0,
    fills={(3, 0): "yellow", (3, 2): "yellow", (3, 3): "yellow"},
    vmerges=[(1, 0, 2, "ひまわり商事"), (5, 0, 2, "みなと物産")])

x1 = 560
c.text(x1 + 163, 80, "データの表（1 行に 1 件）", scale="heading")
right = table(c, x1, 110, [
    ["月", "顧客", "商品", "数量"],
    ["10月", "ひまわり商事", "付箋", "5"],
    ["10月", "ひまわり商事", "ノート", "2"],
    ["10月", "みなと物産", "付箋", "10"],
    ["10月", "みなと物産", "ホッチキス", "1"],
    ["11月", "ひまわり商事", "付箋", "3"],
    ["11月", "ひまわり商事", "ノート", "4"],
    ["11月", "みなと物産", "付箋", "6"],
    ["11月", "みなと物産", "ホッチキス", "2"],
], [60, 120, 90, 56], color="green", h=28)
c.link(left, right, label="並べ直す")
c.save("00-thumbnail.svg")
