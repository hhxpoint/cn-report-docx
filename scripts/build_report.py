# -*- coding: utf-8 -*-
"""把「内容块列表」渲染为 docx。

内容与排版解耦：内容模块只产出 blocks，本模块负责套用统一版式。

blocks 元素格式（元组，末项可选为 dict 选项）：
    ("h1", 文本, {"align": "left"/"center", "page_break": False, "size": 16})
    ("h2", 文本)
    ("h3", 文本)
    ("p", 文本, {"indent": True, "align": "justify"})
    ("list", [条目...])            # 自动编号（1）（2）
    ("num", [条目...])             # 1）2）
    ("fig", 图片路径, "图 2-1  说明", {"w": 14.2, "note": "注：…"})
    ("tab", 表头列表, 行列表, {"cap": "表 2-1  说明", "w": [3,6,5], "size": 10.5, "note": "…"})
    ("formula", "CS0 = A15 · A14"), # 居中公式行
    ("quote", 文本)                 # 左侧竖线强调块
    ("note", 文本)                  # 小字注释
    ("pb",)                         # 强制分页
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import docxkit as K
from docx.shared import Cm


def render(spec, out_path):
    doc = K.new_doc(body_size=spec.get("body", 12), line=spec.get("line", 1.5))
    K.cover(doc,
            title=spec.get("title", ("课程设计报告",)),
            info={"sid": spec.get("sid", ""), **spec.get("info", {})},
            college=spec.get("college", ""),
            date=spec.get("date", ""),
            title_size=spec.get("cover_size", 38),
            subtitle=spec.get("subtitle"), rule=spec.get("rule", False))
    K.start_body(doc, header=spec.get("header", ""), page_from=1)

    for b in spec.get("blocks", []):
        kind = b[0]
        o = b[-1] if isinstance(b[-1], dict) else {}
        if kind == "h1":
            K.h1(doc, b[1], align=o.get("align", "left"),
                 page_break=o.get("page_break", False),
                 size=o.get("size", 16), before=o.get("before", 16 if o.get("page_break") else 0))
        elif kind == "h2":
            K.h2(doc, b[1], align=o.get("align", "left"))
        elif kind == "h3":
            K.h3(doc, b[1], align=o.get("align", "left"))
        elif kind == "p":
            K.p_(doc, b[1], indent=o.get("indent", True), align=o.get("align", "justify"),
                 size=o.get("size", spec.get("body", 12)))
        elif kind == "list":
            K.bullets(doc, b[1], size=o.get("size", spec.get("body", 12)),
                      marker=o.get("marker", "（%d）"))
        elif kind == "num":
            K.numlist(doc, b[1], size=o.get("size", spec.get("body", 12)))
        elif kind == "fig":
            K.fig(doc, b[1], b[2], o.get("w", 14.2), note=o.get("note"))
        elif kind == "tab":
            K.table(doc, b[1], b[2], caption=o.get("cap"), widths=o.get("w"),
                    size=o.get("size", 10.5), note=o.get("note"))
        elif kind == "formula":
            K.formula_line(doc, b[1], size=o.get("size", 12))
        elif kind == "quote":
            K.quote_block(doc, b[1])
        elif kind == "note":
            K.p_(doc, b[1], indent=False, size=9, align="left")
        elif kind == "pb":
            doc.add_page_break()
        else:
            raise ValueError("未知块类型：%r" % (kind,))

    refs = spec.get("refs")
    if refs:
        K.h1(doc, spec.get("refs_title", "参考文献"), size=15, before=18, after=8)
        for i, item in enumerate(refs, 1):
            par = doc.add_paragraph()
            K._spacing(par, before=1, after=1, line=1.35)
            par.paragraph_format.left_indent = Cm(0.9)
            par.paragraph_format.first_line_indent = Cm(-0.9)
            K._set_run_font(par.add_run("[%d] " % i), cn="宋体", size=10.5)
            K._add_rich(par, item, size=10.5)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    doc.save(out_path)
    return out_path


if __name__ == "__main__":
    demo = {
        "sid": "2024001",
        "title": ("课程设计报告",),
        "header": "课程设计报告",
        "college": "××学院",
        "date": "2026 年 6 月",
        "blocks": [
            ("h1", "一、设计任务"),
            ("p", "本设计以 **3K×8** 存储器为例，说明内容块驱动的排版流程。"),
            ("tab", ["项目", "取值"], [["容量", "3K×8"], ["起始地址", "D1D000H"]],
             {"cap": "表 1-1  设计参数", "w": [6, 8]}),
            ("list", ["确定器件数量", "划分地址空间", "完成连线校核"]),
        ],
    }
    print(render(demo, "out/demo.docx"))
