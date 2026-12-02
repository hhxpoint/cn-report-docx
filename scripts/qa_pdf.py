# -*- coding: utf-8 -*-
"""交付前机器检查：页数、页尾空白、图片是否含彩色、口语词扫描。

用法：
    python qa_pdf.py out/*.docx            # 自动转 PDF 后检查
    python qa_pdf.py out/a.docx --pdf out/a.pdf   # 已有 PDF 时跳过转换
    python qa_pdf.py out/a.docx --strict   # 有告警时退出码非 0
"""
import io
import os
import re
import sys
import glob
import zipfile
import argparse

COLLOQ = ["其实", "说白了", "好比", "打个比方", "坑", "搞定", "咱们", "大家",
          "我们", "你看", "差不多", "顺手", "兜底", "打架", "认人", "抽屉",
          "门卫", "暗号", "临时工", "花不了", "书上", "随手", "顶两片"]

PS_TEMPLATE = r'''
$w = New-Object -ComObject Word.Application
$t = $w.GetType()
[void]$t.InvokeMember("Visible",[System.Reflection.BindingFlags]::SetProperty,$null,$w,@($false))
[void]$t.InvokeMember("DisplayAlerts",[System.Reflection.BindingFlags]::SetProperty,$null,$w,@(0))
$d = $t.InvokeMember("Documents",[System.Reflection.BindingFlags]::GetProperty,$null,$w,$null)
$doc = $d.GetType().InvokeMember("Open",[System.Reflection.BindingFlags]::InvokeMethod,$null,$d,@("{src}"))
$doc.GetType().InvokeMember("ExportAsFixedFormat",[System.Reflection.BindingFlags]::InvokeMethod,$null,$doc,@("{dst}",17))
$doc.GetType().InvokeMember("Close",[System.Reflection.BindingFlags]::InvokeMethod,$null,$doc,@(0))
$w.GetType().InvokeMember("Quit",[System.Reflection.BindingFlags]::InvokeMethod,$null,$w,$null)
'''


def to_pdf(docx_path):
    """优先用 Word COM（Windows），失败则尝试 LibreOffice。"""
    pdf = os.path.splitext(docx_path)[0] + ".pdf"
    if os.path.exists(pdf) and os.path.getmtime(pdf) >= os.path.getmtime(docx_path):
        return pdf
    try:
        import subprocess
        script = PS_TEMPLATE.format(src=os.path.abspath(docx_path), dst=os.path.abspath(pdf))
        subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", script],
                       check=True, capture_output=True, timeout=180)
        if os.path.exists(pdf):
            return pdf
    except Exception:
        pass
    for exe in ("soffice", "libreoffice"):
        try:
            import subprocess
            subprocess.run([exe, "--headless", "--convert-to", "pdf",
                            "--outdir", os.path.dirname(os.path.abspath(docx_path)),
                            docx_path], check=True, capture_output=True, timeout=180)
            if os.path.exists(pdf):
                return pdf
        except Exception:
            continue
    return None


def check_images(docx_path):
    """统计内嵌图片中带彩色像素的张数（RGB 三通道差 > 12 视为彩色）。"""
    try:
        from PIL import Image
    except ImportError:
        return None, 0
    with zipfile.ZipFile(docx_path) as z:
        media = [n for n in z.namelist() if n.startswith("word/media/")]
        colored = 0
        for n in media:
            try:
                im = Image.open(io.BytesIO(z.read(n))).convert("RGB").resize((64, 64))
            except Exception:
                continue
            for r, g, b in list(im.getdata()):
                if max(r, g, b) - min(r, g, b) > 12:
                    colored += 1
                    break
    return len(media), colored


def check_pages(pdf_path, gap_limit=6.0):
    import pymupdf
    doc = pymupdf.open(pdf_path)
    H = doc[0].rect.height
    gaps = []
    for i, pg in enumerate(doc):
        if i == doc.page_count - 1:
            continue          # 末页通常有留白，不参与判定
        body = [b for b in pg.get_text("blocks")
                if b[4].strip() and b[3] < H - 50 and b[1] > 40]
        if not body:
            continue
        gap = (H - 70 - max(b[3] for b in body)) / 28.35
        if gap > gap_limit:
            gaps.append((i + 1, round(gap, 1)))
    return doc.page_count, gaps


def check_text(docx_path):
    from docx import Document
    d = Document(docx_path)
    txt = "\n".join(p.text for p in d.paragraphs)
    hits = []
    for w in COLLOQ:
        for m in re.finditer(w, txt):
            hits.append((w, txt[max(0, m.start() - 12):m.start() + 12].replace("\n", " ")))
    return hits


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("files", nargs="+")
    ap.add_argument("--pdf", help="已存在的 PDF 路径（仅单文件时有效）")
    ap.add_argument("--strict", action="store_true")
    ap.add_argument("--gap", type=float, default=6.0, help="页尾空白告警阈值（cm）")
    args = ap.parse_args()

    files = []
    for f in args.files:
        files.extend(glob.glob(f))
    warn = False
    for f in files:
        print("=" * 60)
        print(os.path.basename(f))
        imgs, colored = check_images(f)
        print("  图片：%s 张，其中彩色 %s 张" % (imgs, colored))
        if colored:
            warn = True
            print("  ⚠ 存在彩色插图（如需黑白请检查 MONO 开关）")

        pdf = args.pdf if args.pdf else to_pdf(f)
        if not pdf:
            print("  ⚠ 无法转换为 PDF，跳过版面检查")
            warn = True
        else:
            pages, gaps = check_pages(pdf, args.gap)
            print("  页数：%d" % pages)
            if gaps:
                warn = True
                print("  页尾空白 > %.0fcm：%s" % (args.gap, gaps))

        hits = check_text(f)
        if hits:
            warn = True
            print("  口语词命中 %d 处：%s" % (len(hits), hits[:6]))
    print("=" * 60)
    print("检查完成：%s" % ("有告警" if warn else "通过"))
    sys.exit(1 if (warn and args.strict) else 0)


if __name__ == "__main__":
    main()
