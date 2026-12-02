# -*- coding: utf-8 -*-
"""图形基元：方框、总线、箭头、标注。坐标系为任意单位，纵横比 1:1。"""
import os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Polygon, Rectangle, FancyArrowPatch
from matplotlib.lines import Line2D

plt.rcParams["font.sans-serif"] = ["SimHei", "Microsoft YaHei", "SimSun"]
plt.rcParams["axes.unicode_minus"] = False
plt.rcParams["svg.fonttype"] = "path"

# 图片输出目录：优先环境变量 FIG_OUT，否则为当前工作目录下的 img/
OUT = os.environ.get("FIG_OUT") or os.path.join(os.getcwd(), "img")
os.makedirs(OUT, exist_ok=True)


class Cv:
    def __init__(self, w=100, h=60):
        self.w, self.h = w, h
        self.fig, self.ax = plt.subplots(figsize=(w / 18.0, h / 18.0))
        self.ax.set_xlim(0, w)
        self.ax.set_ylim(0, h)
        self.ax.set_aspect("equal")
        self.ax.axis("off")
        self.fig.subplots_adjust(left=0, right=1, bottom=0, top=1)

    # ---------- 基本图元 ----------
    def box(self, x, y, w, h, text="", fc="#ffffff", ec="#333333", lw=1.0,
            fs=11, tc=None, head=None, head_fc=None, head_tc="#ffffff",
            round_=0.6, align="center", pad_t=0.0, dash=None, zorder=3, weight="normal"):
        style = "round,pad=0,rounding_size=%.2f" % round_ if round_ > 0 else "square,pad=0"
        p = FancyBboxPatch((x, y), w, h, boxstyle=style, linewidth=lw,
                           edgecolor=ec, facecolor=fc, zorder=zorder,
                           linestyle=dash if dash else "solid")
        self.ax.add_patch(p)
        top = y + h
        if head:
            if MONO:
                head_fc, head_tc = "#E9E9E9", "#000000"
            hh = min(6.5, h * 0.34)
            band = Rectangle((x + 0.35, top - hh + 0.35), w - 0.7, hh - 0.7,
                             facecolor=head_fc or ec, edgecolor="none", zorder=zorder + 1)
            self.ax.add_patch(band)
            self.text(x + w / 2, top - hh / 2 + 0.1, head, fs=fs, color=head_tc,
                      weight="bold", zorder=zorder + 2)
            top = top - hh
        if text:
            tx = x + w / 2
            if align == "left":
                tx = x + 2.2
            self.text(tx, (y + top - pad_t) / 2, text, fs=fs, color=tc or "#111111",
                      va="center", ha=align, zorder=zorder + 2, weight=weight, linespacing=1.55)

    def text(self, x, y, s, fs=11, color="#111111", ha="center", va="center",
             weight="normal", rotation=0, bbox=None, zorder=5, linespacing=1.4):
        self.ax.text(x, y, s, fontsize=fs, color=color, ha=ha, va=va,
                     fontweight=weight, rotation=rotation, zorder=zorder,
                     bbox=bbox, linespacing=linespacing)

    def text_ov(self, x, y, s, fs=8.6, color="#111111", ha="center", va="center",
                gap=0.62, lw=0.9):
        """写上划线的文本（用于低电平有效信号名）。"""
        t = self.ax.text(x, y, s, fontsize=fs, color=color, ha=ha, va=va, zorder=5)
        self.fig.canvas.draw()
        bb = t.get_window_extent(self.fig.canvas.get_renderer())
        inv = self.ax.transData.inverted()
        (x0, y0), (x1, y1) = inv.transform([[bb.x0, bb.y0], [bb.x1, bb.y1]])
        self.ax.add_line(Line2D([x0 + 0.1, x1 - 0.1], [y1 + gap, y1 + gap],
                                color=color, lw=lw, zorder=6))

    def line(self, pts, color="#333333", lw=1.0, dash=None, zorder=2, arrow=False,
             ms=7, arrow_end=True):
        xs = [p[0] for p in pts]
        ys = [p[1] for p in pts]
        if arrow:
            if len(pts) == 2:
                return self.arrow_polyline(pts, color=color, lw=lw, ms=ms)
            for i in range(len(pts) - 1):
                self.ax.annotate("", xy=pts[i + 1], xytext=pts[i],
                                 arrowprops=dict(arrowstyle="->", color=color, lw=lw,
                                                 shrinkA=0, shrinkB=0,
                                                 mutation_scale=ms,
                                                 linestyle=dash if dash else "solid"),
                                 zorder=zorder)
        else:
            self.ax.add_line(Line2D(xs, ys, color=color, linewidth=lw,
                                    linestyle=dash if dash else "solid", zorder=zorder,
                                    solid_capstyle="round", solid_joinstyle="round"))

    def arrow_polyline(self, pts, color="#333333", lw=1.0, ms=5.0, zorder=2):
        """折线 + 末端实心小箭头；线止于箭头底边，避免拼接感。"""
        import math
        (x0, y0), (x1, y1) = pts[-2], pts[-1]
        ang = math.atan2(y1 - y0, x1 - x0)
        L, W = ms * 0.42, ms * 0.20
        bx, by = x1 - L * math.cos(ang), y1 - L * math.sin(ang)
        shaft = list(pts[:-1]) + [(bx, by)]
        self.ax.add_line(Line2D([p[0] for p in shaft], [p[1] for p in shaft], color=color,
                                linewidth=lw, zorder=zorder,
                                solid_joinstyle="round", solid_capstyle="round"))
        p1 = (bx + W * math.sin(ang), by - W * math.cos(ang))
        p2 = (bx - W * math.sin(ang), by + W * math.cos(ang))
        self.ax.add_patch(Polygon([(x1, y1), p1, p2], closed=True, facecolor=color,
                                  edgecolor=color, lw=0.3, zorder=zorder + 1,
                                  joinstyle="round"))

    def bus(self, pts, color="#333333", width=3.2, zorder=2):
        self.ax.add_line(Line2D([p[0] for p in pts], [p[1] for p in pts], color=color,
                                linewidth=width, zorder=zorder, solid_capstyle="projecting"))

    def dot(self, x, y, color="#333333", s=14, zorder=6):
        self.ax.plot([x], [y], marker="o", markersize=3.4, color=color, zorder=zorder)

    def bubble(self, x, y, r=0.85, color="#333333", fc="#ffffff"):
        self.ax.add_patch(plt.Circle((x, y), r, facecolor=fc, edgecolor=color,
                                     linewidth=1.0, zorder=6))

    def save(self, name):
        """保存后按非白像素裁剪，保证图上无多余留白。"""
        path = os.path.join(OUT, name)
        self.fig.savefig(path, dpi=420, facecolor="white", bbox_inches="tight", pad_inches=0.10)
        plt.close(self.fig)
        try:
            from PIL import Image, ImageChops
            im = Image.open(path).convert("RGB")
            bg = Image.new("RGB", im.size, (255, 255, 255))
            diff = ImageChops.difference(im, bg).convert("L").point(lambda v: 255 if v > 8 else 0)
            box = diff.getbbox()
            if box:
                m = 14
                box = (max(box[0] - m, 0), max(box[1] - m, 0),
                       min(box[2] + m, im.size[0]), min(box[3] + m, im.size[1]))
                im.crop(box).save(path)
        except Exception:
            pass
        return path


MONO = True   # 全局单色模式：所有图形仅用黑、白、灰

PALETTES = {
    "mono":  dict(ink="#000000", ac="#000000", lt="#F0F0F0", mid="#D9D9D9",
                  warm="#000000", warm_lt="#FFFFFF"),
    "blue":  dict(ink="#1f2d3d", ac="#2f5f8f", lt="#e9eef6", mid="#9db4cf",
                  warm="#b4763a", warm_lt="#f7ecdf"),
    "green": dict(ink="#1b2a22", ac="#2f6d4e", lt="#e7f0ea", mid="#9dc0ab",
                  warm="#a2612c", warm_lt="#f8ecdf"),
    "orange": dict(ink="#3a2a1e", ac="#a85a2b", lt="#fbeade", mid="#d9a884",
                   warm="#2f5f8f", warm_lt="#e8eef5"),
    "red":   dict(ink="#3a1f22", ac="#9b2c35", lt="#f7e7e8", mid="#d49aa0",
                  warm="#2f5f8f", warm_lt="#e9eef6"),
    "purple": dict(ink="#2c2338", ac="#5f4b8b", lt="#eee9f7", mid="#b3a4d0",
                   warm="#a2612c", warm_lt="#f8ecdf"),
    "teal":  dict(ink="#16303a", ac="#1f6b7a", lt="#e2eff2", mid="#8fbcc5",
                  warm="#a2612c", warm_lt="#f8ecdf"),
}
