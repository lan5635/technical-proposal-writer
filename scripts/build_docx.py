#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_docx.py — 把技术建议书 content.md 渲染为符合行业标杆公文样式的 .docx。

用法:
    python3 build_docx.py --content content.md --out 技术建议书.docx [--cover] [--toc]
                          [--title "项目名称"] [--subtitle "解决方案技术建议书"]
                          [--company "XX公司"] [--date 2026-06-25] [--theme-color]

依赖: python-docx  (pip install python-docx)
所有格式由下方 SPEC 唯一定义；改格式只改 SPEC（并同步 references/style-guide.md）。

content.md 约定:
    # / ## / ### / #### / #####   -> 1~5 级标题（脚本自动加 X.X.X 编号，正文只写标题文字）
    | a | b |                       -> 表格；紧随的 | --- | 行表示上一行为表头
    图x.x 标题 / 表x.x 标题          -> 居中图/表题注（小五 宋体）
    * 项 / - 项                      -> 符号列表
    1. 项                            -> 编号列表
    其它非空行                        -> 正文段落（仿宋12 1.5倍 两端对齐 首行缩进2字符）
    行首 > 会被剥除（兼容引用示例）
"""
import argparse
import re
import sys
from datetime import date

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_COLOR_INDEX
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    sys.exit("缺少依赖：pip install python-docx")

# ============================ 格式规范（唯一事实源） ============================
SPEC = {
    "page": {"w_cm": 21.0, "h_cm": 29.7,
             "top_cm": 2.54, "bottom_cm": 2.54, "left_cm": 3.18, "right_cm": 3.18},
    "body": {"cn": "仿宋", "west": "Arial", "size": 12, "line": 1.5, "first_line_chars": 200},
    "headings": {  # size, align, before, after, line
        1: {"size": 18, "align": "center", "before": 17,  "after": 16.5, "line": 2.41},
        2: {"size": 16, "align": "left",   "before": 13,  "after": 13,   "line": 1.73},
        3: {"size": 15, "align": "left",   "before": 13,  "after": 13,   "line": 1.73},
        4: {"size": 14, "align": "left",   "before": 14,  "after": 14.5, "line": 1.57},
        5: {"size": 12, "align": "left",   "before": 14,  "after": 14.5, "line": 1.57},
        6: {"size": 12, "align": "left",   "before": 12,  "after": 3.2,  "line": 1.5},
    },
    "head_cn": "仿宋", "head_west": "Arial",
    "cover": {"font": "微软雅黑", "title": 26, "subtitle": 16, "date": 14, "org": 10},
    "table": {"cn": "仿宋", "west": "Arial", "size": 9, "header_fill": "DCE6F1"},
    "caption": {"cn": "宋体", "west": "Arial", "size": 9},
    "color": {"theme": "1F497D", "accent": "4F81BD"},
}
THEME_COLOR = False  # 由 --theme-color 置位


# ============================ 底层样式工具 ============================
def force_fonts(rpr, cn, west):
    """显式写死中/西文字体并清除主题字体引用(asciiTheme等)。
    不清主题引用时，内置 Heading 样式会回退到主题 majorEastAsia(常为空)，
    被 Word 替换成 MS Gothic 等错误字体——这是标题字体跑偏的根因。"""
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rfonts.get(qn(attr)) is not None:
            del rfonts.attrib[qn(attr)]
    rfonts.set(qn("w:ascii"), west)
    rfonts.set(qn("w:hAnsi"), west)
    rfonts.set(qn("w:cs"), west)
    rfonts.set(qn("w:eastAsia"), cn)


def set_run_font(run, cn=None, west=None, size=None, bold=None, color=None):
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    if west is not None:
        rfonts.set(qn("w:ascii"), west)
        rfonts.set(qn("w:hAnsi"), west)
    if cn is not None:
        rfonts.set(qn("w:eastAsia"), cn)


def set_first_line_chars(pf, chars):
    """以"字符数"设首行缩进（chars=200 表示 2 字符），最忠实于中文公文。"""
    ppr = pf._element.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    ind.set(qn("w:firstLineChars"), str(chars))
    ind.set(qn("w:firstLine"), "200")  # 兜底磅值，Word 优先用 chars


def clear_first_line_indent(pf):
    """清除首行缩进（含字符制 firstLineChars）。表格单元格必须用这个而非
    first_line_indent=Pt(0)——后者只写 firstLine=0，而单元格段落会继承 Normal 样式的
    firstLineChars=200（2字符），Word 优先采用 chars，导致本可一行显示的内容被迫换行。"""
    ppr = pf._element.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    ind.set(qn("w:firstLineChars"), "0")
    ind.set(qn("w:firstLine"), "0")


def set_list_indent(pf):
    """列表段缩进对齐规范公文正文观感：首行缩进 2 字符、左缩进 0、无悬挂。
    内置 List Number/Bullet 引用的编号定义自带 left=1800twips(≈3.18cm) 等过大左缩进，
    会把编号/符号推到页面中部、看着像居中；这里在段落级覆盖为正文式 2 字符首行缩进。"""
    ppr = pf._element.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    for a in ("w:hanging", "w:hangingChars"):
        if ind.get(qn(a)) is not None:
            del ind.attrib[qn(a)]
    ind.set(qn("w:left"), "0")
    ind.set(qn("w:leftChars"), "0")
    ind.set(qn("w:firstLineChars"), "200")
    ind.set(qn("w:firstLine"), "480")  # 2 字符兜底磅值，Word 优先用 chars


_CUSTOM_DECIMAL_ABS = "900"  # 自定义 decimal abstractNum 的固定 id


def _ensure_custom_decimal_abstract(numbering):
    """确保存在一个自定义 decimal abstractNum 并返回其 id（仅建一次）。
    与内置 List Number 的差异（正是两处观感问题的根治）：
      ① suff=space —— 数字后用空格而非制表符，消除"编号→标题"间的大空隙；
      ② pPr/ind = 左0 + 首行缩进2字符 —— 贴合规范公文正文节奏，不再像居中。"""
    for an in numbering.findall(qn("w:abstractNum")):
        if an.get(qn("w:abstractNumId")) == _CUSTOM_DECIMAL_ABS:
            return _CUSTOM_DECIMAL_ABS

    def child(tag, val):
        e = OxmlElement(tag); e.set(qn("w:val"), val); return e

    an = OxmlElement("w:abstractNum")
    an.set(qn("w:abstractNumId"), _CUSTOM_DECIMAL_ABS)
    an.append(child("w:multiLevelType", "singleLevel"))
    lvl = OxmlElement("w:lvl"); lvl.set(qn("w:ilvl"), "0")
    # CT_Lvl 子元素顺序：start, numFmt, suff, lvlText, lvlJc, pPr
    lvl.append(child("w:start", "1"))
    lvl.append(child("w:numFmt", "decimal"))
    lvl.append(child("w:suff", "space"))
    lvl.append(child("w:lvlText", "%1."))
    lvl.append(child("w:lvlJc", "left"))
    ppr = OxmlElement("w:pPr"); ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), "0"); ind.set(qn("w:firstLineChars"), "200"); ind.set(qn("w:firstLine"), "480")
    ppr.append(ind); lvl.append(ppr)
    an.append(lvl)
    # abstractNum 必须排在所有 <w:num> 之前
    first_num = numbering.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(an)
    else:
        numbering.append(an)
    return _CUSTOM_DECIMAL_ABS


def new_ordered_list(doc):
    """为一个小节新建独立有序编号实例并返回 numId。每个实例都带 startOverride=1，
    强制从 1 重新计数——只靠"不同 numId 共用同一 abstractNum"在 WPS/Word 里会跨实例
    连续累加（上一轮就是栽在这），必须显式 startOverride 才真正重置。
    失败返回 None（退化为样式默认编号，无回归）。"""
    try:
        numbering = doc.part.numbering_part.element
    except Exception:
        return None
    abs_id = _ensure_custom_decimal_abstract(numbering)
    ids = [int(n.get(qn("w:numId"))) for n in numbering.findall(qn("w:num")) if n.get(qn("w:numId"))]
    nid = (max(ids) + 1) if ids else 1
    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(nid))
    ai = OxmlElement("w:abstractNumId"); ai.set(qn("w:val"), str(abs_id)); num.append(ai)
    lo = OxmlElement("w:lvlOverride"); lo.set(qn("w:ilvl"), "0")
    so = OxmlElement("w:startOverride"); so.set(qn("w:val"), "1")
    lo.append(so); num.append(lo)
    numbering.append(num)
    return nid


def shade_cell(cell, fill):
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), fill)
    tcpr.append(shd)


def set_compress_punctuation(doc):
    settings = doc.settings.element
    for tag in ("w:compressPunctuation",):
        if settings.find(qn(tag)) is None:
            settings.append(OxmlElement(tag))


def configure_base_styles(doc):
    """配置 Normal 与 Heading 1-6 样式。"""
    b = SPEC["body"]
    normal = doc.styles["Normal"]
    normal.font.size = Pt(b["size"])
    force_fonts(normal.element.get_or_add_rPr(), b["cn"], b["west"])
    pf = normal.paragraph_format
    pf.line_spacing = b["line"]
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    set_first_line_chars(pf, b["first_line_chars"])

    align_map = {"center": WD_ALIGN_PARAGRAPH.CENTER, "left": WD_ALIGN_PARAGRAPH.LEFT}
    for lvl, h in SPEC["headings"].items():
        st = doc.styles[f"Heading {lvl}"]
        st.font.size = Pt(h["size"])
        st.font.bold = True
        force_fonts(st.element.get_or_add_rPr(), SPEC["head_cn"], SPEC["head_west"])
        if THEME_COLOR:
            st.font.color.rgb = RGBColor.from_string(SPEC["color"]["theme"])
        hpf = st.paragraph_format
        hpf.alignment = align_map[h["align"]]
        hpf.space_before = Pt(h["before"])
        hpf.space_after = Pt(h["after"])
        hpf.line_spacing = h["line"]
        hpf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        hpf.first_line_indent = Pt(0)


def setup_page(doc):
    p = SPEC["page"]
    sec = doc.sections[0]
    sec.page_width = Cm(p["w_cm"])
    sec.page_height = Cm(p["h_cm"])
    sec.top_margin = Cm(p["top_cm"])
    sec.bottom_margin = Cm(p["bottom_cm"])
    sec.left_margin = Cm(p["left_cm"])
    sec.right_margin = Cm(p["right_cm"])


# ============================ 页面级构件 ============================
def add_cover(doc, title, subtitle, company, the_date):
    c = SPEC["cover"]
    for _ in range(6):
        doc.add_paragraph()
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(p.add_run(title), cn=c["font"], west=c["font"], size=c["title"], bold=True,
                 color=SPEC["color"]["theme"] if THEME_COLOR else None)
    if subtitle:
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_run_font(p.add_run(subtitle), cn=c["font"], west=c["font"], size=c["subtitle"], bold=True)
    for _ in range(10):
        doc.add_paragraph()
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(p.add_run(the_date), cn=c["font"], west=c["font"], size=c["date"], bold=True)
    if company:
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_run_font(p.add_run(company), cn=c["font"], west=c["font"], size=c["org"])
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_run_font(p.add_run("版权所有  侵权必究"), cn=c["font"], west=c["font"], size=c["org"])
    doc.add_page_break()


def add_toc(doc):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(p.add_run("目  录"), cn=SPEC["cover"]["font"], west=SPEC["cover"]["font"],
                 size=18, bold=True)
    par = doc.add_paragraph()
    run = par.add_run()
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve")
    instr.text = r'TOC \o "1-3" \h \z \u'
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    tip = OxmlElement("w:t"); tip.text = "右键此处选择“更新域”生成目录 (F9)"
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    for e in (fld_begin, instr, fld_sep, tip, fld_end):
        run._element.append(e)
    doc.add_page_break()


# ============================ 内容元素 ============================
def add_heading(doc, level, number, text):
    p = doc.add_paragraph(style=f"Heading {min(level,6)}")
    run = p.add_run(f"{number} {text}" if number else text)
    # 运行级再写死字体，彻底避免回退到主题字体(MS Gothic 等)
    set_run_font(run, cn=SPEC["head_cn"], west=SPEC["head_west"], bold=True,
                 color=SPEC["color"]["theme"] if THEME_COLOR else None)
    return p


def add_fig_hint(doc, text):
    """配图提示行：黄色文字底纹，供用户复制关键词去生成图片。"""
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run(text)
    set_run_font(run, cn=SPEC["body"]["cn"], west=SPEC["body"]["west"], size=10.5)
    run.font.highlight_color = WD_COLOR_INDEX.YELLOW
    return p


def add_body(doc, text):
    """正文段落，支持行内 **加粗**（用于"加粗引导式"原则名等）。"""
    p = doc.add_paragraph()
    # 按 ** 切分：split 后奇数下标为加粗段
    segs = re.split(r"\*\*(.+?)\*\*", text)
    if len(segs) == 1:
        segs = [text]
    for idx, seg in enumerate(segs):
        if seg == "":
            continue
        seg = re.sub(r"(?<!\*)\*(?!\*)", "", seg)  # 去残留单星号
        run = p.add_run(seg)
        set_run_font(run, cn=SPEC["body"]["cn"], west=SPEC["body"]["west"],
                     size=SPEC["body"]["size"], bold=(idx % 2 == 1) or None)
    return p


def add_caption(doc, text):
    c = SPEC["caption"]
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    set_run_font(p.add_run(text), cn=c["cn"], west=c["west"], size=c["size"])
    return p


def add_list_item(doc, text, ordered, num_id=None):
    style = "List Number" if ordered else "List Bullet"
    p = doc.add_paragraph(style=style)
    if ordered and num_id is not None:
        # 显式覆盖该段的编号实例，使本小节列表用独立 numId（从 1 重新计数）
        ppr = p._p.get_or_add_pPr()
        old = ppr.find(qn("w:numPr"))
        if old is not None:
            ppr.remove(old)
        numpr = OxmlElement("w:numPr")
        ilvl = OxmlElement("w:ilvl"); ilvl.set(qn("w:val"), "0"); numpr.append(ilvl)
        nid = OxmlElement("w:numId"); nid.set(qn("w:val"), str(num_id)); numpr.append(nid)
        pstyle = ppr.find(qn("w:pStyle"))  # numPr 须排在 pStyle 之后
        if pstyle is not None:
            pstyle.addnext(numpr)
        else:
            ppr.insert(0, numpr)
    set_list_indent(p.paragraph_format)  # 列表缩进收紧为规范公文正文式 2 字符首行缩进
    set_run_font(p.add_run(text), cn=SPEC["body"]["cn"], west=SPEC["body"]["west"],
                 size=SPEC["body"]["size"])
    return p


def _disp_len(s):
    """显示宽度：CJK 记 2，其它记 1。"""
    return sum(2 if ord(ch) >= 0x2E80 else 1 for ch in s)


def _col_natural_cm(rows, c):
    """该列"不换行所需"的自然宽度：最长内容(含表头)的显示宽 × 单位宽 + 内边距。
    9pt 下每显示单位≈0.16cm（CJK 记 2 单位≈0.32cm，西文/数字记 1≈0.16cm）。"""
    dmax = max((_disp_len(r[c]) for r in rows if c < len(r)), default=1)
    return max(0.95, dmax * 0.18 + 0.6)  # 0.18/单位略宽于0.16 + 0.6内边距，确保不换行


def _proportional(rows, n_cols, usable_cm, min_cm):
    """退化分配：按内容比例 + 每列最小宽，归一到 usable。"""
    weights = [max(max((_disp_len(r[c]) for r in rows if c < len(r)), default=1), 3) for c in range(n_cols)]
    total = sum(weights) or 1
    adj = [max(usable_cm * w / total, min_cm) for w in weights]
    scale = usable_cm / sum(adj)
    return [x * scale for x in adj]


def compute_col_widths(rows, n_cols, usable_cm, has_header=False, min_cm=2.0):
    """让短文本列不换行：内容短的列（序号#、单位、是否、备注、短编号等，自然宽 ≤ SHORT_CM）
    按"刚好放下不换行"的自然宽度固定；省下的宽度全部按内容比例让给长内容列
    （详细描述/规格/标准名称等）。长列才允许换行，短列不再被强行挤成两行。"""
    SHORT_CM = 4.2  # 自然宽≤此值视为"短列"（≈10个汉字以内），固定不换行
    natural = [_col_natural_cm(rows, c) for c in range(n_cols)]
    short = [c for c in range(n_cols) if natural[c] <= SHORT_CM]
    longc = [c for c in range(n_cols) if c not in short]
    fixed = sum(natural[c] for c in short)
    rest = usable_cm - fixed
    # 退化：没有长内容列，或短列已占满放不下长列 → 回到按比例全分配
    if not longc or rest < len(longc) * 1.5:
        return _proportional(rows, n_cols, usable_cm, min_cm)
    weights = [max((_disp_len(r[c]) for r in rows if c < len(r)), default=1) for c in longc]
    tw = sum(weights) or 1
    widths = [0.0] * n_cols
    for c in short:
        widths[c] = natural[c]
    for i, c in enumerate(longc):
        widths[c] = rest * weights[i] / tw
    return widths


def set_table_fixed_layout(table):
    tblPr = table._tbl.tblPr
    layout = tblPr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tblPr.append(layout)
    layout.set(qn("w:type"), "fixed")


def set_grid_cols(table, widths_cm):
    """改写 tblGrid 的 gridCol 宽度——Word/WPS 实际按 gridCol 渲染列宽，
    仅设单元格 tcW 不生效（会回退成均分），这是列宽不突出重点的真正根因。"""
    tbl = table._tbl
    grid = tbl.find(qn("w:tblGrid"))
    if grid is None:
        grid = OxmlElement("w:tblGrid")
        tbl.insert(list(tbl).index(tbl.tblPr) + 1, grid)
    for gc in grid.findall(qn("w:gridCol")):
        grid.remove(gc)
    for w in widths_cm:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(round(Cm(w).emu / 635.0))))  # EMU→dxa(twips)
        grid.append(gc)


def add_table(doc, rows, has_header):
    t = SPEC["table"]
    n_cols = max(len(r) for r in rows)
    sec = doc.sections[0]
    usable_cm = (sec.page_width - sec.left_margin - sec.right_margin) / 360000.0  # EMU→cm
    widths = compute_col_widths(rows, n_cols, usable_cm, has_header=has_header)
    table = doc.add_table(rows=0, cols=n_cols)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_fixed_layout(table)
    set_grid_cols(table, widths)  # 关键：写 gridCol，列宽才真正生效
    for ri, row in enumerate(rows):
        cells = table.add_row().cells
        is_header = has_header and ri == 0
        for ci in range(n_cols):
            txt = row[ci] if ci < len(row) else ""
            cell = cells[ci]
            cell.width = Cm(widths[ci])  # 固定列宽，突出重点列
            para = cell.paragraphs[0]
            for r in list(para.runs):  # 清掉空 run，避免无格式残留
                r._element.getparent().remove(r._element)
            clear_first_line_indent(para.paragraph_format)  # 清字符制缩进，避免单元格内容被迫换行
            para.paragraph_format.line_spacing = 1.0
            para.paragraph_format.space_before = Pt(6 if is_header else 3)
            para.paragraph_format.space_after = Pt(6 if is_header else 3)
            set_run_font(para.add_run(txt), cn=t["cn"], west=t["west"], size=t["size"],
                         bold=is_header)
            if is_header:
                shade_cell(cell, t["header_fill"])
    return table


# ============================ Markdown 解析 ============================
RE_HEAD = re.compile(r"^(#{1,6})\s+(.*)$")
RE_HINT = re.compile(r"^(图提示|表提示|配图提示|提示词)\s*[：:]\s*(.*)$")
RE_CAPTION = re.compile(r"^(图|表)\s*\d+([.\-]\d+)*\s*[　 ]?.*")
RE_OL = re.compile(r"^\s*\d+[.)、]\s+(.*)$")
RE_UL = re.compile(r"^\s*[*\-+]\s+(.*)$")
RE_TROW = re.compile(r"^\s*\|.*\|\s*$")
RE_TSEP = re.compile(r"^\s*\|?[\s:\-|]+\|?\s*$")


def split_row(line):
    line = line.strip()
    if line.startswith("|"):
        line = line[1:]
    if line.endswith("|"):
        line = line[:-1]
    return [c.strip() for c in line.split("|")]


def render(doc, md_text):
    lines = md_text.splitlines()
    counters = [0, 0, 0, 0, 0, 0]
    cur_ol_num = None  # 当前小节的有序编号实例；遇标题置空→下个编号列表从 1 重新计数
    i = 0
    while i < len(lines):
        raw = lines[i]
        line = raw.rstrip()
        # 剥除引用前缀
        stripped = re.sub(r"^>\s?", "", line)
        if not stripped.strip():
            i += 1
            continue

        # 表格块
        if RE_TROW.match(stripped):
            block = []
            while i < len(lines) and RE_TROW.match(lines[i].strip()):
                block.append(lines[i].strip())
                i += 1
            has_header = len(block) >= 2 and RE_TSEP.match(block[1]) and "-" in block[1]
            rows = []
            for bi, bl in enumerate(block):
                if has_header and bi == 1:
                    continue
                rows.append(split_row(bl))
            add_table(doc, rows, has_header)
            continue

        m = RE_HEAD.match(stripped)
        if m:
            level = len(m.group(1))
            counters[level - 1] += 1
            for k in range(level, len(counters)):
                counters[k] = 0
            number = ".".join(str(counters[x]) for x in range(level))
            add_heading(doc, level, number, m.group(2).strip())
            cur_ol_num = None  # 进入新小节，后续编号步骤重新从 1 开始
            i += 1
            continue

        if RE_HINT.match(stripped):
            add_fig_hint(doc, stripped)
            i += 1
            continue

        if RE_CAPTION.match(stripped):
            add_caption(doc, stripped)
            i += 1
            continue

        m = RE_OL.match(stripped)
        if m:
            if cur_ol_num is None:  # 本小节第一条编号项→分配独立编号实例
                cur_ol_num = new_ordered_list(doc)
            add_list_item(doc, m.group(1).strip(), ordered=True, num_id=cur_ol_num)
            i += 1
            continue

        m = RE_UL.match(stripped)
        if m:
            add_list_item(doc, m.group(1).strip(), ordered=False)
            i += 1
            continue

        # 普通正文：保留 **加粗**，由 add_body 渲染为加粗 run
        add_body(doc, stripped)
        i += 1


# ============================ 入口 ============================
def main():
    global THEME_COLOR
    ap = argparse.ArgumentParser(description="技术建议书 Markdown → docx")
    ap.add_argument("--content", required=True)
    ap.add_argument("--out", default="技术建议书.docx")
    ap.add_argument("--cover", action="store_true")
    ap.add_argument("--toc", action="store_true")
    ap.add_argument("--title", default="")
    ap.add_argument("--subtitle", default="解决方案技术建议书")
    ap.add_argument("--company", default="")
    ap.add_argument("--date", default=date.today().isoformat())
    ap.add_argument("--theme-color", action="store_true", help="标题与封面标题用主题深蓝")
    args = ap.parse_args()
    THEME_COLOR = args.theme_color

    with open(args.content, encoding="utf-8") as f:
        md = f.read()

    # 标题缺省取首个 # 标题
    title = args.title
    if not title:
        m = re.search(r"^#\s+(.*)$", md, re.M)
        title = m.group(1).strip() if m else "技术建议书"

    doc = Document()
    setup_page(doc)
    configure_base_styles(doc)
    set_compress_punctuation(doc)

    if args.cover:
        add_cover(doc, title, args.subtitle, args.company, args.date)
    if args.toc:
        add_toc(doc)

    render(doc, md)
    doc.save(args.out)
    print(f"✓ 已生成 {args.out}")
    print("  提示：在 Word/WPS 中按 F9 或右键“更新域”刷新目录页码。")


if __name__ == "__main__":
    main()
