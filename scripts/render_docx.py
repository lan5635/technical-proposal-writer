#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""render_docx.py —— eval 流程固化的"渲染自检"步骤。
把生成的 .docx 用 libreoffice 渲染成逐页 PNG，供人工/自检看真实排版
（编号是否各小节重置、编号/符号缩进、表格是否换行等——这些 XML 抽查看不出，
上一轮就是栽在"只验 XML 没渲染"）。

用法:
  python3 render_docx.py <docx> <out_dir> [--dpi N] [--pages 10,14]
  python3 render_docx.py --iteration <iteration_dir> [--dpi N]   # 批量渲染该迭代下所有 run 的 *.docx

输出: out_dir/page-NN.png（或在每个 run 的 outputs/rendered/ 下）。
依赖: soffice/libreoffice + pdftoppm(poppler-utils)。
"""
import sys, os, subprocess, tempfile, glob, shutil


def _soffice():
    return shutil.which("soffice") or shutil.which("libreoffice")


def render(docx, out_dir, dpi=110, pages=None):
    os.makedirs(out_dir, exist_ok=True)
    soffice = _soffice()
    if not soffice:
        print("ERROR: 未找到 libreoffice/soffice"); return 1
    if not shutil.which("pdftoppm"):
        print("ERROR: 未找到 pdftoppm（apt 装 poppler-utils）"); return 1
    with tempfile.TemporaryDirectory() as tmp:
        profile = "file://" + os.path.join(tmp, "lo_profile")  # 独立 profile 避免实例锁冲突
        r = subprocess.run(
            [soffice, "-env:UserInstallation=" + profile, "--headless",
             "--convert-to", "pdf", "--outdir", tmp, docx],
            capture_output=True, text=True, timeout=240)
        pdfs = glob.glob(os.path.join(tmp, "*.pdf"))
        if not pdfs:
            print("ERROR: PDF 转换失败:", (r.stdout or "")[-300:], (r.stderr or "")[-300:]); return 1
        pdf = pdfs[0]
        base = os.path.join(out_dir, "page")
        cmd = ["pdftoppm", "-png", "-r", str(dpi)]
        if pages:  # 只渲指定页，提速
            for p in pages:
                subprocess.run(cmd + ["-f", str(p), "-l", str(p), pdf, base], check=True)
        else:
            subprocess.run(cmd + [pdf, base], check=True)
    pngs = sorted(glob.glob(os.path.join(out_dir, "page*.png")))
    print(f"  ✓ {os.path.basename(docx)} → {len(pngs)} 页 PNG")
    return 0


def render_iteration(iteration_dir, dpi=110):
    docxs = glob.glob(os.path.join(iteration_dir, "**", "*.docx"), recursive=True)
    if not docxs:
        print("未找到 .docx:", iteration_dir); return 1
    rc = 0
    for d in sorted(docxs):
        # 渲染到该 docx 同级 outputs 下的 rendered/ 子目录（generate_review 可直接展示图片）
        out_dir = os.path.join(os.path.dirname(d), "rendered")
        rc |= render(d, out_dir, dpi)
    return rc


if __name__ == "__main__":
    a = sys.argv
    dpi = int(a[a.index("--dpi") + 1]) if "--dpi" in a else 110
    if "--iteration" in a:
        sys.exit(render_iteration(a[a.index("--iteration") + 1], dpi))
    if len(a) < 3:
        print(__doc__); sys.exit(1)
    pages = None
    if "--pages" in a:
        pages = [int(x) for x in a[a.index("--pages") + 1].split(",") if x.strip()]
    sys.exit(render(a[1], a[2], dpi, pages))
