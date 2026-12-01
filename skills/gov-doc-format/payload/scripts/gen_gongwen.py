# -*- coding: utf-8 -*-
"""
公文排版 · 按《党政机关公文格式》(GB/T 9704-2012) 生成 Word 文档
=============================================================
用法:
    python3 gen_gongwen.py config.json

config.json 结构（所有字段均可选，缺省按规范默认）:
{
  "mode": "white" | "red",            // 默认 "white"（白头）；"red" 为红头文件
  "title": "某市教育体育局关于政务云资源优化调整有关情况的报告",  // 或 title_lines 直接给分好的行
  "title_lines": ["第1行", "第2行"],  // 可选，优先于 title；未提供时自动按上长下短分两行
  "issuer_title": "某市教育体育局文件",   // 红头发文机关标志（红头必填）
  "doc_number": "某教体〔2026〕X号",       // 发文字号（红头模式可选）
  "classification": "",                    // 密级（可选：秘密/机密/绝密）
  "urgency": "",                           // 紧急程度（可选：特急/加急）
  "recipient": "市数据局：",                // 主送机关（顶格，含冒号）
  "body": [                                // 正文块，按顺序
    {"type": "para", "text": "根据贵局工作部署，……"},
    {"type": "h1", "text": "一、同意按优化建议调整的项目"},
    {"type": "h2", "text": "（一）……"},
    {"type": "h3", "text": "1.……"},
    {"type": "para", "text": "……"}
  ],
  "signature": "某市教育体育局",         // 发文机关署名
  "date": "2026年9月2日",                  // 成文日期（用阿拉伯数字）
  "note": "（联系人：×××；联系电话：×××）", // 附注（可选，置于落款下方）
  "cc": "抄送：×××。",                    // 版记·抄送（红头模式可选）
  "print_org": "×××办公室",               // 版记·印发机关（红头模式可选）
  "print_date": "2026年9月2日印发",        // 版记·印发日期（红头模式可选）
  "output": "报告.docx"                    // 输出路径（相对脚本运行目录或绝对路径）
}
"""
import json
import sys
import os

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ---------- 版式常量（GB/T 9704-2012） ----------
FS = "仿宋_GB2312"        # 正文
HEITI = "黑体"            # 一级标题
KAITI = "楷体_GB2312"     # 二级标题
XBS = "方正小标宋简体"     # 标题 / 发文机关标志
SONG = "宋体"             # 页码、密级等
TIMES = "Times New Roman" # 西文/数字

SZ_TITLE = 22      # 二号
SZ_BODY = 16       # 三号
SZ_PAGE = 14       # 四号（页码）
SZ_SIGN = 22       # 红头发文机关标志字号（可调）
RED = RGBColor(0xFF, 0x00, 0x00)
BLACK = RGBColor(0x00, 0x00, 0x00)
LINE = Pt(28)      # 行距固定值 28 磅（每页约 22 行）

MARGIN_TOP = Cm(3.7)
MARGIN_BOTTOM = Cm(3.5)
MARGIN_LEFT = Cm(2.8)
MARGIN_RIGHT = Cm(2.6)


def set_run(run, east, size, bold=False, color=None):
    run.font.name = TIMES
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color if color is not None else BLACK


def first_line_indent_2ch(par):
    """首行缩进2字符（w:firstLineChars=200，按字符宽度生效）"""
    pPr = par._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:firstLineChars"), "200")
    ind.set(qn("w:firstLine"), "640")  # 兜底 2*16pt=32pt=640twips


def fixed_line(par, val=LINE):
    pf = par.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = val


def add_par(doc, text, east=FS, size=SZ_BODY, bold=False, color=None,
            align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=True, line=LINE,
            right_indent=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = align
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    fixed_line(p, line)
    if indent:
        first_line_indent_2ch(p)
    if right_indent is not None:
        pf.right_indent = right_indent
    if text:
        r = p.add_run(text)
        set_run(r, east, size, bold, color)
    return p


def add_border_bottom(par, color="FF0000", sz=12, space=1):
    """给段落加下边框（红色反线用）"""
    pPr = par._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(sz))
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)
    pPr.append(pBdr)


def char_w(ch):
    """三号字单个字符宽度(pt)：汉字≈16，数字/半角≈8"""
    return 8.0 if (ord(ch) < 128) else 16.0


def split_title(text, max_chars=18):
    """自动将长标题分为两行，上长下短、长度接近。max_chars 为一行容纳字符数（二号22pt，版心15.6cm≈442pt，约20字，取18更稳）"""
    if len(text) <= max_chars:
        return [text]
    best = None
    for k in range(1, len(text)):
        if len(text[:k]) >= len(text[k:]):  # 上长下短
            diff = abs(len(text[:k]) - len(text[k:]))
            if best is None or diff < best[0]:
                best = (diff, k)
    if best is None:
        k = (len(text) + 1) // 2
    else:
        k = best[1]
    return [text[:k], text[k:]]


def add_page_field(run):
    fld1 = OxmlElement("w:fldChar"); fld1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = "PAGE"
    fld2 = OxmlElement("w:fldChar"); fld2.set(qn("w:fldCharType"), "end")
    run._r.append(fld1); run._r.append(instr); run._r.append(fld2)


def setup_footer(section, left=False):
    """页脚：— N —，4号宋体；单页码居右空一字、双页码居左空一字"""
    footer = section.even_page_footer if left else section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0]
    fp.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT if left else WD_ALIGN_PARAGRAPH.RIGHT
    fp.paragraph_format.right_indent = Pt(14) if not left else None
    fp.paragraph_format.left_indent = Pt(14) if left else None
    fp.paragraph_format.space_before = Pt(0)
    fp.paragraph_format.space_after = Pt(0)
    r1 = fp.add_run("— ")
    set_run(r1, SONG, SZ_PAGE)
    r2 = fp.add_run()
    set_run(r2, SONG, SZ_PAGE)
    add_page_field(r2)
    r3 = fp.add_run(" —")
    set_run(r3, SONG, SZ_PAGE)


def enable_even_odd(doc):
    settings = doc.settings.element
    eo = settings.find(qn("w:evenAndOddHeaders"))
    if eo is None:
        eo = OxmlElement("w:evenAndOddHeaders")
        settings.append(eo)


def build(config):
    mode = config.get("mode", "white")
    doc = Document()

    # 页面设置
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = MARGIN_TOP
    sec.bottom_margin = MARGIN_BOTTOM
    sec.left_margin = MARGIN_LEFT
    sec.right_margin = MARGIN_RIGHT
    sec.header_distance = Cm(1.5)
    sec.footer_distance = Cm(2.8)

    normal = doc.styles["Normal"]
    normal.font.name = TIMES
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), FS)
    normal.font.size = Pt(SZ_BODY)

    enable_even_odd(doc)
    setup_footer(sec, left=False)
    setup_footer(sec, left=True)

    # ---------- 红头版头 ----------
    if mode == "red":
        issuer = config.get("issuer_title", "")
        if issuer:
            add_par(doc, "", indent=False, line=Pt(20))
            add_par(doc, issuer, east=XBS, size=SZ_SIGN, bold=True, color=RED,
                    align=WD_ALIGN_PARAGRAPH.CENTER, indent=False, line=Pt(48))
            add_par(doc, "", indent=False, line=Pt(20))
        doc_number = config.get("doc_number", "")
        if doc_number:
            add_par(doc, doc_number, align=WD_ALIGN_PARAGRAPH.CENTER,
                    indent=False, line=Pt(28))
        line_par = add_par(doc, "", indent=False, line=Pt(6))
        add_border_bottom(line_par, color="FF0000", sz=18, space=0)
        add_par(doc, "", indent=False, line=Pt(22))
    # 白头模式：标题直接从版心第一行起排，不加前导空行，避免内容超一页致落款落单页

    # ---------- 标题（二号小标宋居中，上长下短） ----------
    title_lines = config.get("title_lines") or split_title(config.get("title", ""))
    for tl in title_lines:
        add_par(doc, tl, east=XBS, size=SZ_TITLE,
                align=WD_ALIGN_PARAGRAPH.CENTER, indent=False, line=Pt(30))
    add_par(doc, "", indent=False, line=Pt(28))

    # ---------- 主送机关（顶格） ----------
    recipient = config.get("recipient", "")
    if recipient:
        add_par(doc, recipient, indent=False)

    # ---------- 正文 ----------
    for block in config.get("body", []):
        t = block.get("type", "para")
        text = block.get("text", "")
        if t == "h1":
            add_par(doc, text, east=HEITI)
        elif t == "h2":
            add_par(doc, text, east=KAITI)
        elif t == "h3":
            add_par(doc, text, east=FS, bold=True)
        else:
            add_par(doc, text)

    # ---------- 落款：署名居中于日期，日期右空四字 ----------
    signature = config.get("signature", "")
    date = config.get("date", "")
    if signature or date:
        add_par(doc, "", indent=False)
        date_w = sum(char_w(c) for c in date) if date else 0
        sig_w = sum(char_w(c) for c in signature) if signature else 0
        if signature:
            right_indent = Pt(64 + date_w / 2 - sig_w / 2)
            add_par(doc, signature, align=WD_ALIGN_PARAGRAPH.RIGHT,
                    indent=False, right_indent=right_indent)
        if date:
            add_par(doc, date, align=WD_ALIGN_PARAGRAPH.RIGHT,
                    indent=False, right_indent=Pt(64))  # 右空四字
    note = config.get("note", "")
    if note:
        add_par(doc, note, align=WD_ALIGN_PARAGRAPH.LEFT, indent=True)

    # ---------- 版记（红头文件可选） ----------
    cc = config.get("cc", "")
    print_org = config.get("print_org", "")
    print_date = config.get("print_date", "")
    if mode == "red" and (cc or print_org or print_date):
        add_par(doc, "", indent=False, line=Pt(20))
        sep = add_par(doc, "", indent=False, line=Pt(4))
        add_border_bottom(sep, color="000000", sz=8, space=0)
        if cc:
            add_par(doc, cc, east=FS, size=Pt(14), align=WD_ALIGN_PARAGRAPH.LEFT, indent=False)
        if print_org or print_date:
            line2 = add_par(doc, f"{print_org}    {print_date}", east=FS, size=Pt(14),
                            align=WD_ALIGN_PARAGRAPH.RIGHT, indent=False)
            add_border_bottom(line2, color="000000", sz=8, space=0)

    output = config.get("output", "公文.docx")
    doc.save(output)
    return output


def main():
    if len(sys.argv) < 2:
        print("用法: python3 gen_gongwen.py config.json")
        sys.exit(1)
    with open(sys.argv[1], "r", encoding="utf-8") as f:
        config = json.load(f)
    out = build(config)
    print("已生成:", os.path.abspath(out))


if __name__ == "__main__":
    main()
