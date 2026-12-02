# -*- coding: utf-8 -*-
"""三类常用技术插图的可运行示例（总线连接图 / 竖向流程图 / 位域图）。

运行：python examples/figures_demo.py
输出：./img/*.png

要点：所有连线为整条折线、末端单箭头；箭头长度小于框间距；单色黑白灰。
"""
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "scripts"))

from figlib import Cv, PALETTES

P = PALETTES["mono"]


def fig_bus_connect(out_name="demo_bus.png"):
    """CPU + 三片存储器的总线式连接图。"""
    cv = Cv(112, 78)
    ink, ac = P["ink"], P["ac"]
    BUS, CSY = 56, 18

    cv.line([(6, BUS), (106, BUS)], color=ink, lw=5.0)
    cv.text(34, 58.8, "系统总线：A15~A0、D7~D0、MREQ、R/W", fs=7.8, ha="left")

    cv.box(6, 62, 24, 14, fc=P["lt"], ec=ac, lw=1.2, head="CPU", fs=9.0,
           text="16 位地址线\n8 位数据线", tc=ink)
    cv.line([(16, 62), (16, BUS)], color=ac, lw=1.2)
    cv.dot(16, BUS, color=ac)

    chips = [(38, "ROM   2K×8", "系统程序区", "D0000H～D07FFH", "CS0", "OE", P["lt"]),
             (64, "RAM1 1K×4", "用户区高 4 位", "D0800H～D0BFFH", "CS1", "WE", P["warm_lt"]),
             (90, "RAM2 1K×4", "用户区低 4 位", "D0800H～D0BFFH", "CS1", "WE", P["warm_lt"])]
    for x, name, sub, rng, cslab, rwlab, fill in chips:
        cv.box(x, 26, 22, 20, fc=fill, ec=ink, lw=1.1, head=name, fs=8.4,
               text=sub + "\n" + rng, tc=ink)
        cv.line([(x + 6, 46), (x + 6, BUS)], color=ac, lw=1.0)
        cv.dot(x + 6, BUS, color=ac)
        cv.line([(x + 15, 46), (x + 15, BUS)], color=ink, lw=0.9, dash=(0, (3, 2)))
        cv.dot(x + 15, BUS, color=ink)
        cv.line([(x + 3, 26), (x + 3, CSY)], color=ink, lw=1.0)
        cv.dot(x + 3, CSY, color=ink)
        cv.text(x + 4.8, 23.2, cslab, fs=6.8, ha="left")
        cv.text(x + 16.2, 47.4, rwlab, fs=6.8, ha="left")

    cv.box(6, 6, 24, 14, fc="#ffffff", ec=ink, lw=1.1, head="地址译码器",
           head_fc=P["mid"], fs=8.2, text="74138 与门电路", tc=ink)
    cv.line([(24, 20), (24, BUS)], color=ink, lw=1.0)
    cv.dot(24, BUS, color=ink)
    cv.text(25.4, 36, "A15~A10、MREQ", fs=6.6, rotation=90, va="center")

    cv.line([(30, CSY), (93, CSY)], color=ink, lw=1.0)
    cv.text(31, CSY + 1.7, "片选分配", fs=6.6, ha="left")
    return cv.save(out_name)


def fig_flow(out_name="demo_flow.png"):
    """竖向指令周期流程图：框内两行（微操作 + 控制信号），左侧节拍与阶段标注。"""
    steps = [("PC → 总线 → MAR", "PCo、MARi"),
             ("M(MAR) → MDR", "MREQ、读、MDRi"),
             ("MDR → 总线 → IR", "MDRo、IRi"),
             ("PC＋1 → PC", "PC＋1"),
             ("(PC)＋D → EAR", "加法器、EARi"),
             ("EAR → 总线 → MAR", "EARo、MARi"),
             ("MDR → 总线 → ACC", "MDRi、MDRo、ACCi")]
    splits = [(0, 3, "取指周期", "#000000"), (4, 6, "执行周期", "#555555")]

    n = len(steps)
    pitch, h = 10.3, 7.6
    bx, bw = 14, 68
    top = 6 + pitch * n
    cv = Cv(bx + bw + 4, top + 6)

    for i, (txt, ctl) in enumerate(steps):
        y = top - pitch * (i + 1)
        first = i <= splits[0][1]
        cv.box(bx, y, bw, h, fc=P["lt"] if first else P["warm_lt"], ec=P["ac"],
               lw=1.0, round_=0.8, text="", tc=P["ink"])
        cv.text(bx + bw / 2, y + h * 0.66, txt, fs=8.4)
        cv.text(bx + bw / 2, y + h * 0.26, ctl, fs=6.4, color="#555555")
        if i < n - 1:
            # 关键：整条折线一次画完，箭头长度 < 框间距（pitch - h = 2.7）
            cv.arrow_polyline([(bx + bw / 2, y), (bx + bw / 2, y - pitch + h)],
                              lw=0.9, ms=4.4)
        cv.text(bx - 1.6, y + h / 2, "T%d" % i, fs=7.0, color="#888888", ha="right")

    for (i0, i1, lab, cc) in splits:
        y_top = top - pitch * i0
        y_bot = top - pitch * (i1 + 1)
        cx = 4.0
        cv.line([(cx, y_bot), (cx, y_top)], color=cc, lw=1.5)
        cv.line([(cx - 0.9, y_top), (cx + 0.9, y_top)], color=cc, lw=1.5)
        cv.line([(cx - 0.9, y_bot), (cx + 0.9, y_bot)], color=cc, lw=1.5)
        cv.text(cx - 1.2, (y_top + y_bot) / 2, lab, fs=6.8, color=cc, rotation=90)
    return cv.save(out_name)


def fig_bitfield(out_name="demo_bitfield.png"):
    """16 位指令字的位域划分：横向字段条 + 位号尺。"""
    cv = Cv(104, 58)
    ink, ac = P["ink"], P["ac"]
    X0, U = 10, 3.6

    for i in range(16):
        xx = X0 + i * U
        cv.line([(xx, 48), (xx, 50.2)], color=ink, lw=0.7)
        cv.text(xx + U / 2, 46.8, str(15 - i), fs=7.4, color="#666666")
    cv.line([(X0, 50.2), (X0 + 16 * U, 50.2)], color=ink, lw=0.9)

    rows = [(36, [("OP", 4), ("A1", 4), ("A2", 4), ("A3", 4)], "三地址"),
            (23, [("OP", 8), ("A1", 4), ("A2", 4)], "二地址"),
            (10, [("OP", 12), ("A1", 4)], "单地址")]
    for y, fields, name2 in rows:
        xx = X0
        cv.text(X0 - 1.6, y + 3.4, name2, fs=9.0, ha="right")
        for i, (lab, nbit) in enumerate(fields):
            fw = U * nbit
            cv.box(xx, y, fw, 6.6, fc=P["lt"] if i == 0 else "#ffffff",
                   ec=ac if i == 0 else "#999999", lw=0.9, round_=0,
                   text="%s\n%d 位" % (lab, nbit), fs=8.2, tc=ink)
            xx += fw
    return cv.save(out_name)


if __name__ == "__main__":
    print(fig_bus_connect())
    print(fig_flow())
    print(fig_bitfield())
