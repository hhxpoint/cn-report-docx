# cn-report-docx

一个用于生成**中文技术报告 / 课程设计报告（.docx）**的 WorkBuddy Skill：从参数提取、章节架构、正文写作，到黑白技术插图、Word 排版、交付前质检，形成一条可复用的流水线。

这套规则不是凭空写的，是在一份《计算机组成原理》大作业、六份同题不同稿的反复返工中磨出来的——箭头压字、图内注释重复、画布过宽导致字号只剩 4.5pt、表格跨页只剩一行、六份稿子只换配色被一眼看穿，这些坑都固化成了硬规则。

## 安装

```bash
git clone https://github.com/hhxpoint/cn-report-docx.git ~/.workbuddy/skills/cn-report-docx
```

安装后，提到"中文报告 / 课程设计 / 实验报告 / 大作业 / 排版规范 / 去口语化"时会自动启用。

## 目录

```
cn-report-docx/
├── SKILL.md                  # 主流程与硬规则（入口）
├── references/
│   ├── writing.md            # 行文规范、口语→书面对照、同题多份差异化
│   ├── typography.md         # Word 排版细则（页面/样式/三线表/图注/页码/封面）
│   ├── diagrams.md           # 制图规范（尺度换算/箭头/连线/单色层次/踩坑）
│   └── checklist.md          # 交付前检查清单
├── scripts/
│   ├── docxkit.py            # 排版 API：封面、标题、正文、三线表、插图、页码
│   ├── figlib.py             # 图形基元：Canvas/box/line/arrow_polyline/text_ov
│   ├── build_report.py       # 内容块列表 → docx
│   └── qa_pdf.py             # 转 PDF + 页数/空白/彩色/口语词检查
└── examples/
    └── figures_demo.py       # 三类常用图的可运行示例
```

## 快速开始

```python
import sys; sys.path.insert(0, "scripts")
import docxkit as K
from build_report import render
from figlib import Cv, PALETTES

# 1) 画图
cv = Cv(100, 40)
cv.box(10, 10, 30, 12, text="示例", head="模块")
cv.arrow_polyline([(40, 16), (60, 16)], ms=4.4)
cv.save("img/fig1.png")

# 2) 组装
spec = {
    "sid": "2024001",
    "title": ("课程设计报告",),
    "header": "课程设计报告",
    "blocks": [
        ("h1", "一、设计任务"),
        ("p", "本设计……"),
        ("fig", "img/fig1.png", "图 1-1  系统结构", {"w": 14.0}),
    ],
}
render(spec, "out/report.docx")
```

质检：

```bash
python scripts/qa_pdf.py out/report.docx --strict
```

## 核心主张

1. **参数必须可回推**。报告里每个数字都要能指向题目原文，派生规则要写进正文。
2. **图内不写注释**。注释属于图注，写两遍显得业余。
3. **一条折线只画一个箭头**。逐段加箭头，拐角就会冒出半截箭头。
4. **箭头要短于框间距**。否则箭头根部会伸进上一格，压住框内第二行字——这是最隐蔽的错误。
5. **画布宽度决定纸上字号**。18 单位/英寸、插入 14cm，字号系数约 0.9；低于 0.85 必然小于 7pt。
6. **同题多份不能只换颜色**。章节体例、论证角度、图表版式都要错开。
7. **交付前逐页看图**。缩略图看不出问题，必须放大。

## 依赖

`python-docx`、`matplotlib`、`Pillow`；质检另需 `pymupdf`。Windows 下用 Word COM 转 PDF（需已安装 Office），其他平台回退到 LibreOffice。

## 许可

MIT
