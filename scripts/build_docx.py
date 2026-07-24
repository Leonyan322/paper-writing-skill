# -*- coding: utf-8 -*-
# 论文 docx 生成器：读取结构化内容文件 paper.json，按规定格式排版输出 .docx。
# 设计：内容与排版分离——模型只产出 paper.json（可被 lint 校验的中间产物），
#       本脚本负责把规格表里的字体/字号/行距/缩进/分页全部落实，保证一致可复现。
# 运行：D:\Anaconda\python.exe build_docx.py paper.json 输出.docx
#       回读自检：D:\Anaconda\python.exe build_docx.py --readback 输出.docx
# 注意：不要 print 中文到终端（Windows 控制台编码坑）；状态信息只输出 ASCII。
#
# paper.json 结构：
# {
#   "title": "论文总标题",
#   "out":   "C:/Users/27377/Desktop/论文.docx",   # 可选，命令行参数优先
#   "blocks": [
#     {"type": "toc"},                                  # 目录域
#     {"type": "h1", "text": "摘  要", "bold": true},   # 一级标题；bold 仅摘要/ABSTRACT 用
#     {"type": "body", "text": "正文段落……"},
#     {"type": "keywords", "text": "关键词：A；B；C"},
#     {"type": "h1", "text": "第一章 绪论"},
#     {"type": "h2", "text": "1.1 小节标题"},
#     {"type": "figure", "image": "paper_figures/fig1.png", "caption": "图1 示意图"},
#     {"type": "h1", "text": "参考文献"},
#     {"type": "ref", "text": "[1] 作者. 题名[J]. 期刊, 年, 卷(期): 页码."}
#   ]
# }

import sys
import os
import json
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ---- 字体常量（中文字体名用 Word 内部名）----
HEI = "SimHei"        # 黑体（标题）
SONG = "SimSun"       # 宋体（正文）
FANG = "FangSong"     # 仿宋（图注）
WEST = "Times New Roman"


def set_run_font(run, cn_font, size_pt, bold=False, west_font=WEST):
    # 功能：统一设置 run 的中西文字体、字号、加粗、黑色
    # 参数：run-文本块；cn_font-中文字体名；size_pt-磅值；bold-是否加粗；west_font-西文字体
    run.font.name = west_font
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(0, 0, 0)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rfonts)
    rfonts.set(qn("w:ascii"), west_font)
    rfonts.set(qn("w:hAnsi"), west_font)
    rfonts.set(qn("w:eastAsia"), cn_font)  # 关键：中文字体


def set_line_20pt(pf):
    # 功能：固定行距 20pt
    pf.line_spacing = Pt(20)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY


def add_para(doc, text, cn_font, size_pt, align, bold=False,
             first_line_indent=False, space_before=0, space_after=0, hanging=False):
    # 功能：按规格新增一个段落
    # 参数：align-WD_ALIGN_PARAGRAPH；first_line_indent-首行缩进2字符；hanging-悬挂缩进
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    set_line_20pt(pf)
    pf.space_before = Pt(space_before)   # 显式设置，覆盖 Word 模板默认间距
    pf.space_after = Pt(space_after)
    if first_line_indent:
        pf.first_line_indent = Pt(size_pt * 2)   # 首行缩进 2 字符
    if hanging:
        pf.left_indent = Pt(size_pt * 2)
        pf.first_line_indent = Pt(-size_pt * 2)  # 悬挂缩进
    r = p.add_run(text)
    set_run_font(r, cn_font, size_pt, bold)
    return p


# ---- 各元素封装（规格内置，与规格表一致）----
def title(doc, t):
    return add_para(doc, t, HEI, 18, WD_ALIGN_PARAGRAPH.CENTER)  # 总标题 小二号黑体居中


def h1(doc, t, bold=False):
    # 章/摘要/参考文献 三号黑体居中，Heading 1 样式，每章另起一页
    p = add_para(doc, t, HEI, 16, WD_ALIGN_PARAGRAPH.CENTER, bold=bold,
                 space_before=12, space_after=9)
    p.style = doc.styles["Heading 1"]
    p.paragraph_format.page_break_before = True
    set_line_20pt(p.paragraph_format)
    return p


def h2(doc, t):
    # 节标题 四号黑体左对齐，Heading 2 样式
    p = add_para(doc, t, HEI, 14, WD_ALIGN_PARAGRAPH.LEFT, space_before=2.5, space_after=2.5)
    p.style = doc.styles["Heading 2"]
    set_line_20pt(p.paragraph_format)
    return p


def body(doc, t):
    # 正文段落：宋体小四，两端对齐，首行缩进，[n]引用渲染为上标
    import re
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p.paragraph_format
    set_line_20pt(pf)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Pt(24)  # 首行缩进 2 字符（12pt × 2）
    # 按引用标记 [n] 切分，奇数位 = 引用，偶数位 = 正文
    parts = re.split(r'(\[\d+(?:[,，\d\-]*\d)?\])', t)
    for part in parts:
        if not part:
            continue
        r = p.add_run(part)
        if re.fullmatch(r'\[\d+(?:[,，\d\-]*\d)?\]', part):
            r.font.superscript = True
        set_run_font(r, SONG, 12, False)
    return p


def caption(doc, t):
    return add_para(doc, t, FANG, 12, WD_ALIGN_PARAGRAPH.CENTER, bold=True)


def keywords(doc, t):
    # 关键词：前缀加粗，正文不加粗。按首个中文/英文冒号切分前缀
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_line_20pt(p.paragraph_format)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    sep = "：" if "：" in t else (":" if ":" in t else None)
    if sep:
        prefix, rest = t.split(sep, 1)
        r1 = p.add_run(prefix + sep)
        set_run_font(r1, SONG, 12, True)   # 前缀加粗
        r2 = p.add_run(rest)
        set_run_font(r2, SONG, 12, False)
    else:
        r = p.add_run(t)
        set_run_font(r, SONG, 12, False)
    return p


def ref_item(doc, t):
    return add_para(doc, t, SONG, 12, WD_ALIGN_PARAGRAPH.JUSTIFY, hanging=True)


def add_figure(doc, image_path, caption_text, width_cm=None):
    # 功能：插入居中图片并加图注；图片缺失时插占位提示，不中断生成
    # 注意：图片段落不设固定行距（EXACTLY 会裁切图片），仅图注段落用固定行距
    if not image_path or not os.path.exists(image_path):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(f"[图片缺失：{image_path}]")
        set_run_font(r, SONG, 12, False)
        if caption_text:
            caption(doc, caption_text)
        return
    if width_cm is None:
        width_cm = 21.0 - 3.17 - 3.17  # 正文区域宽度约 14.66 cm
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_img = p_img.add_run()
    r_img.add_picture(image_path, width=Cm(width_cm))
    if caption_text:
        caption(doc, caption_text)


def add_toc(doc):
    # 功能：插入 TOC 域（\o "1-2" 收集 Heading 1/2），用户在 Word 右键更新域生成目录
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_line_20pt(p_title.paragraph_format)
    p_title.paragraph_format.space_before = Pt(12)
    p_title.paragraph_format.space_after = Pt(9)
    r = p_title.add_run("目  录")
    set_run_font(r, HEI, 16, True)

    p_toc = doc.add_paragraph()
    set_line_20pt(p_toc.paragraph_format)
    r_begin = p_toc.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    r_begin._element.append(fld_begin)
    r_instr = p_toc.add_run()
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = ' TOC \\o "1-2" \\h \\z \\u '
    r_instr._element.append(instr)
    r_sep = p_toc.add_run()
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep._element.append(fld_sep)
    r_ph = p_toc.add_run("（请在 Word 中右键此处 → 更新域，自动生成目录）")
    set_run_font(r_ph, SONG, 10.5, False)
    r_end = p_toc.add_run()
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end._element.append(fld_end)


def add_page_number(doc):
    # 功能：页脚右下角插入 PAGE 域（五号宋体）
    section = doc.sections[0]
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_begin = p.add_run()
    fb = OxmlElement("w:fldChar"); fb.set(qn("w:fldCharType"), "begin")
    r_begin._element.append(fb)
    r_instr = p.add_run()
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = " PAGE "
    r_instr._element.append(it)
    r_end = p.add_run()
    fe = OxmlElement("w:fldChar"); fe.set(qn("w:fldCharType"), "end")
    r_end._element.append(fe)
    for rr in p.runs:
        set_run_font(rr, SONG, 10.5, False)


def set_page(doc):
    # 功能：A4 与页边距
    s = doc.sections[0]
    s.page_width = Cm(21); s.page_height = Cm(29.7)
    s.top_margin = Cm(2.54); s.bottom_margin = Cm(2.54)
    s.left_margin = Cm(3.17); s.right_margin = Cm(3.17)


# ---- 块分发：把 paper.json 的 blocks 渲染成段落 ----
_DISPATCH_SIMPLE = {
    "body": body, "keywords": keywords, "ref": ref_item,
}


def render_block(doc, blk):
    # 功能：按 block 的 type 渲染一个内容块
    # 参数：blk-dict，含 type 及对应字段；未知 type 抛错（避免静默漏内容）
    t = blk.get("type")
    if t == "toc":
        add_toc(doc)
    elif t == "h1":
        h1(doc, blk["text"], bold=blk.get("bold", False))
    elif t == "h2":
        h2(doc, blk["text"])
    elif t == "figure":
        add_figure(doc, blk.get("image"), blk.get("caption", ""), blk.get("width_cm"))
    elif t in _DISPATCH_SIMPLE:
        _DISPATCH_SIMPLE[t](doc, blk["text"])
    else:
        raise ValueError(f"未知的 block type: {t!r}（检查 paper.json）")


def build(json_path, out_path=None):
    # 功能：读取 paper.json 组装并保存 docx
    # 参数：json_path-内容文件；out_path-输出路径（优先于 json 内 out 字段）
    # 返回：实际输出路径
    with open(json_path, "r", encoding="utf-8") as f:
        data = json.load(f)
    out = out_path or data.get("out")
    if not out:
        raise ValueError("未指定输出路径：命令行第二参数或 paper.json 的 out 字段二选一")
    doc = Document()
    set_page(doc)
    add_page_number(doc)
    title(doc, data["title"])
    for blk in data.get("blocks", []):
        render_block(doc, blk)
    # 覆盖前自动备份（仅首次，避免重跑覆盖原始备份）
    if os.path.exists(out):
        bak = out + ".bak"
        if not os.path.exists(bak):
            import shutil
            shutil.copyfile(out, bak)
    doc.save(out)
    return out


def readback(docx_path):
    # 功能：回读自检——重开 docx 统计字数/图片/分页/样式，写 UTF-8 报告并返回 dict
    # 字数口径：Word"字数"≈汉字+中文标点+英文单词数+数字串数；"字符数"=各段len求和
    import re
    doc = Document(docx_path)
    char_count = 0   # 字符数口径
    word_count = 0   # Word字数口径
    n_h1 = n_h2 = n_body = 0
    for p in doc.paragraphs:
        txt = p.text
        char_count += len(txt)
        # Word字数：汉字逐字 + 连续 ASCII（英文单词/数字串）按串计
        han = len(re.findall(r"[一-鿿]", txt))
        ascii_tokens = len(re.findall(r"[A-Za-z0-9]+", txt))
        word_count += han + ascii_tokens
        style = p.style.name if p.style else ""
        if style == "Heading 1":
            n_h1 += 1
        elif style == "Heading 2":
            n_h2 += 1
        elif txt.strip():
            n_body += 1
    # 图片数
    n_img = sum(1 for n in doc.part.package.iter_parts()
                if "media" in n.partname)
    report = {
        "docx": docx_path,
        "字符数口径": char_count,
        "Word字数口径": word_count,
        "一级标题数": n_h1,
        "二级标题数": n_h2,
        "图片数": n_img,
    }
    rpt_path = docx_path + ".readback.txt"
    with open(rpt_path, "w", encoding="utf-8") as f:
        for k, v in report.items():
            f.write(f"{k}: {v}\n")
    return report


if __name__ == "__main__":
    args = sys.argv[1:]
    if args and args[0] == "--readback":
        rep = readback(args[1])
        # 仅输出 ASCII 状态，详细中文写入 .readback.txt
        print("readback done ->", args[1] + ".readback.txt")
    elif len(args) >= 1:
        out = build(args[0], args[1] if len(args) > 1 else None)
        print("docx built")
    else:
        print("usage: build_docx.py paper.json [out.docx] | --readback out.docx")
