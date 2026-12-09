#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
reformat_docx.py —— 把「已有 .docx」按公司公文/材料版式重排（可复用工具）

与 render_docx.py（Markdown 从零生成）互补：本脚本面向**已经存在**的 docx，
直接对其段落套用公司格式，无需先把内容搬到 Markdown。

套用的格式（依据 company-doc-format/references/format-rules.md）：
    页面      A4；上 3.7 / 下 3.5 / 左 2.8 / 右 2.6 cm；页眉 1.5 / 页脚 2.6 cm
    版式      奇偶页不同（w:evenAndOddHeaders，非 titlePg）
    网格      每行 28 字
    标题      方正小标宋简体 三号 居中
    一级(一、) 黑体（公文四号 / 普通文章小四），首行缩进 2 字符（每个自然段空 2 字格，format-rules.md §三）
    二级（一） 楷体_GB2312（公文四号 / 普通文章小四），首行缩进 2 字符（每个自然段空 2 字格）
    正文      仿宋_GB2312（公文四号 / 普通文章小四）；西文 Times New Roman；1.5 倍行距；
             两端对齐；首行缩进 2 字符；不加粗
    （三/四级 1.（1）按正文仿宋处理；正文字号随 --doc-type 切换：official=四号14pt、article=小四12pt）

⚠️ 字体坑（踩过两次，勿改）：
    run.font.name 只写西文槽位（ascii/hAnsi）；中文字体必须单独写 w:eastAsia
    且写到最后，否则中文回退宋体。段落标记(pPr/rPr/rFonts)也要同步设。

用法：
    # 直接套格式（文档结构本就干净）
    python reformat_docx.py 源.docx -o 输出.docx

    # 文档被某些工具导出损坏：段落重复 / 标题被 \r 塞进正文 / 句子重叠
    # 用 --clean 做「尽力而为」的清洗（去重 + 抽标题 + 去重叠碎片）后再套格式
    python reformat_docx.py 损坏.docx --clean -o 输出.docx

    # 标题不是首段，或首段是主送机关：显式指定标题段（0 基）
    python reformat_docx.py 源.docx --title-index 0 -o 输出.docx
    python reformat_docx.py 源.docx --no-title -o 输出.docx

    # 公文模式：正文字号四号(14pt)、缩进 28pt（普通文章默认小四/缩进 24pt）
    python reformat_docx.py 源.docx --doc-type official -o 输出.docx

说明：
    - 本脚本不新增落款/文号/红头（规范规定不编造，需用户给）。
    - --clean 是启发式清洗，重残稿建议套完后人工核对一遍。
"""
import os
import re
import sys

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# —— 字体 / 字号（与 format-rules.md 对齐）——
FONT_TITLE = "方正小标宋简体"
FONT_H1 = "黑体"
FONT_H2 = "楷体_GB2312"
FONT_BODY_ZH = "仿宋_GB2312"
FONT_EN = "Times New Roman"
SIZE_TITLE = Pt(16)   # 三号
SIZE_BODY = Pt(12)    # 默认小四（普通文章 / 材料）；公文模式 --doc-type official 时在 main 中改为四号 Pt(14)
INDENT_2CHAR = Pt(24)  # 默认 24pt（小四=12pt → 24pt）；公文模式改为 28pt（四号=14pt → 28pt）


# ----------------------------------------------------------------------------
# 字体写入（正确顺序：西文 → 中文最后）
# ----------------------------------------------------------------------------
def set_rfonts(rFonts, zh, en):
    rFonts.set(qn("w:ascii"), en)
    rFonts.set(qn("w:hAnsi"), en)
    rFonts.set(qn("w:cs"), en)
    rFonts.set(qn("w:eastAsia"), zh)   # ← 必须最后
    rFonts.set(qn("w:hint"), "eastAsia")


def fix_run(run, zh, size=None, bold=False):
    run.font.name = FONT_EN
    rPr = run._element.get_or_add_rPr()
    set_rfonts(rPr.get_or_add_rFonts(), zh, FONT_EN)
    # 清掉字符样式引用，防止样式里的字体把显式设置盖回去
    rStyle = rPr.find(qn("w:rStyle"))
    if rStyle is not None:
        rPr.remove(rStyle)
    if size is not None:
        run.font.size = size
    run.font.bold = bold


def fix_para_mark(para, zh, size=None):
    """同步段落标记（¶）字体，否则空段落/光标处默认字体不对"""
    pPr = para._p.get_or_add_pPr()
    rPr = pPr.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        pPr.insert(0, rPr)
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    set_rfonts(rFonts, zh, FONT_EN)
    if size is not None:
        for tag in ("w:sz", "w:szCs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rPr.append(el)
            # size 是 python-docx Length（EMU）：必须用 .pt 换半磅，直接 size*2 会写出 304800 这类非法值
            el.set(qn("w:val"), str(int(size.pt * 2)))


# ----------------------------------------------------------------------------
# 页面设置
# ----------------------------------------------------------------------------
def set_page(doc):
    s = doc.sections[0]
    s.page_height = Cm(29.7)
    s.page_width = Cm(21.0)
    s.top_margin = Cm(3.7)
    s.bottom_margin = Cm(3.5)
    s.left_margin = Cm(2.8)
    s.right_margin = Cm(2.6)
    s.header_distance = Cm(1.5)
    s.footer_distance = Cm(2.6)
    # 奇偶页不同：必须写 evenAndOddHeaders（不是 titlePg）
    # ⚠️ evenAndOddHeaders 的合法位置是 settings.xml，不是 sectPr——
    #    写进 sectPr 属于 schema 外元素，Word 会静默忽略 →「奇偶页不同」从未勾上（2026-12-06 修复）
    settings = doc.settings.element
    eoh = settings.find(qn("w:evenAndOddHeaders"))
    if eoh is None:
        eoh = OxmlElement("w:evenAndOddHeaders")
        settings.insert_element_before(eoh, "w:compat", "w:rsids", "w:mathPr",
                                       "w:themeFontLang", "w:clrSchemeMapping",
                                       "w:shapeDefaults", "w:decimalSymbol", "w:listSeparator")
    # 文档网格：每行 28 字、每页 22 行（取自公司真实模板实测合法值）
    # ⚠️ 网格 type 合法值只有 default / lines / linesAndChars；曾经写的 "docGrid" 是非法枚举，
    #    且 linePitch=360(18pt) 会让 1.5 倍行距（需求约 23pt）被网格吸附顶到 2 格 = 行距视觉翻倍。
    #    正确做法：网格按模板写 579/-849，段落一律 snapToGrid=0（见 emit），行距按字面 1.5 倍生效。
    sectPr = s._sectPr
    dg = sectPr.find(qn("w:docGrid"))
    if dg is None:
        dg = OxmlElement("w:docGrid")
        sectPr.append(dg)
    dg.set(qn("w:type"), "linesAndChars")
    dg.set(qn("w:linePitch"), "579")   # 22 行/页
    dg.set(qn("w:charSpace"), "-849")   # 28 字/行


def set_normal_style(doc):
    st = doc.styles["Normal"]
    st.font.name = FONT_EN
    st.font.size = SIZE_BODY
    rPr = st.element.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rPr.insert(0, rf)
    set_rfonts(rf, FONT_BODY_ZH, FONT_EN)


# ----------------------------------------------------------------------------
# 段落分类
# ----------------------------------------------------------------------------
_CN_NUM = "一二三四五六七八九十"
_RE_H2 = re.compile(r"^（([" + _CN_NUM + r"]+)）(.*)$")
_RE_H1 = re.compile(r"^([" + _CN_NUM + r"]+)、(.*)$")


def is_title_like(rest):
    """标题性短句判定：较短、不含句末标点、不含内部句号"""
    if not rest:
        return True
    if len(rest) > 30:
        return False
    if re.search(r"[。；！？：]", rest):
        return False
    return True


def classify(text):
    """返回 'h1' / 'h2' / 'body'。序数引出完整叙述句时按正文。"""
    t = text.strip()
    m = _RE_H2.match(t)
    if m:
        return "h2" if is_title_like(m.group(2)) else "body"
    m = _RE_H1.match(t)
    if m:
        return "h1" if is_title_like(m.group(2)) else "body"
    return "body"


def looks_like_title(text):
    """首段是否当作标题：不以序数开头、不以主送冒号结尾、较短"""
    t = text.strip()
    if not t:
        return False
    if _RE_H1.match(t) or _RE_H2.match(t):
        return False
    if t.endswith("：") or t.endswith(":"):
        return False
    return len(t) <= 50


# ----------------------------------------------------------------------------
# 套格式写入一个段落
# ----------------------------------------------------------------------------
def emit(doc, kind, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    # 不对齐文档网格（snapToGrid=0）：否则 1.5 倍行距会被行网格顶到 2 格，行距视觉翻倍
    pPr = p._p.get_or_add_pPr()
    if pPr.find(qn("w:snapToGrid")) is None:
        s2g = OxmlElement("w:snapToGrid")
        s2g.set(qn("w:val"), "0")
        pPr.insert_element_before(s2g, "w:spacing", "w:ind", "w:jc",
                                  "w:textAlignment", "w:outlineLvl", "w:rPr")
    run = p.add_run(text)
    if kind == "title":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fix_run(run, FONT_TITLE, size=SIZE_TITLE)
        fix_para_mark(p, FONT_TITLE, size=SIZE_TITLE)
    elif kind == "h1":
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.first_line_indent = INDENT_2CHAR
        fix_run(run, FONT_H1, size=SIZE_BODY)
        fix_para_mark(p, FONT_H1, size=SIZE_BODY)
    elif kind == "h2":
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.first_line_indent = INDENT_2CHAR
        fix_run(run, FONT_H2, size=SIZE_BODY)
        fix_para_mark(p, FONT_H2, size=SIZE_BODY)
    else:  # body
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.first_line_indent = INDENT_2CHAR
        fix_run(run, FONT_BODY_ZH, size=SIZE_BODY)
        fix_para_mark(p, FONT_BODY_ZH, size=SIZE_BODY)
    return p


# ----------------------------------------------------------------------------
# 两种入口
# ----------------------------------------------------------------------------
def collect_blocks(doc, clean):
    """返回 [(kind, text), ...]。clean=True 时做尽力而为的损坏清洗。"""
    if not clean:
        blocks = []
        title_done = False
        for i, p in enumerate(doc.paragraphs):
            t = p.text.strip()
            if not t:
                continue
            if i == 0 and not title_done and looks_like_title(t):
                blocks.append(("title", t))
                title_done = True
            else:
                blocks.append((classify(t), t))
        return blocks

    # ---- clean 模式：去重 + 抽标题 + 去重叠碎片 ----
    # 先在「源段落」级别去重，再切片段，避免整段重复（P[2]==P[3]）漏网。
    segments = []
    last_seg = ""
    prev_kept = ""

    def _longest_common_substring(a, b):
        if not a or not b:
            return 0
        n, m = len(a), len(b)
        dp = [[0] * (m + 1) for _ in range(n + 1)]
        best = 0
        for i in range(1, n + 1):
            for j in range(1, m + 1):
                if a[i - 1] == b[j - 1]:
                    dp[i][j] = dp[i - 1][j - 1] + 1
                    if dp[i][j] > best:
                        best = dp[i][j]
        return best

    for p in doc.paragraphs:
        raw = p.text.replace("\r", "\n").replace("\u000b", "\n")
        stripped = raw.strip()
        if not stripped:
            continue
        # 源段落级去重：精确重复 / 被上一段包含 / 与上一段长公共子串≥60%（重叠碎片）
        if stripped == prev_kept:
            continue
        if stripped in prev_kept:
            continue
        if (prev_kept and len(stripped) >= 20 and
                _longest_common_substring(prev_kept, stripped) >= 0.6 * len(stripped)):
            continue
        prev_kept = stripped
        # 切片段（\n 处），逐片段判定
        for seg in raw.split("\n"):
            s = seg.strip()
            if not s:
                continue
            if s == last_seg:           # 片段级精确重复（如标题既内嵌又独立出现）
                continue
            segments.append(s)
            last_seg = s

    title_assigned = False
    blocks = []
    for seg in segments:
        if (not title_assigned) and looks_like_title(seg):
            blocks.append(("title", seg))
            title_assigned = True
        else:
            blocks.append((classify(seg), seg))
    return blocks


def main():
    import argparse
    ap = argparse.ArgumentParser(description="按公司版式重排已有 docx")
    ap.add_argument("src", help="源 .docx")
    ap.add_argument("-o", "--out", help="输出 .docx（默认 源文件名（公司格式）.docx）")
    ap.add_argument("--clean", action="store_true", help="尽力而为地清洗损坏稿（去重/抽标题/去重叠）")
    ap.add_argument("--title-index", type=int, default=None,
                    help="把第 N 段（0 基）强制作为标题；与 --no-title 互斥")
    ap.add_argument("--no-title", action="store_true", help="不自动判定标题")
    ap.add_argument("--doc-type", choices=["official", "article"], default="article",
                    help="正文字号：official=公文四号(14pt)/缩进28pt，article=普通文章小四(12pt)/缩进24pt（默认）")
    args = ap.parse_args()

    # 公文模式切换正文与标题层级字号、缩进（其余页面/字体规则不变）
    if args.doc_type == "official":
        global SIZE_BODY, INDENT_2CHAR
        SIZE_BODY = Pt(14)      # 公文四号
        INDENT_2CHAR = Pt(28)   # 四号 × 2

    src = os.path.abspath(args.src)
    if not os.path.isfile(src):
        sys.exit(f"源文件不存在：{src}")
    out = args.out or os.path.join(
        os.path.dirname(src),
        os.path.splitext(os.path.basename(src))[0] + "（公司格式）.docx")
    out = os.path.abspath(out)
    if src == out:
        sys.exit("输出文件不能与源文件相同")

    doc = Document(src)
    blocks = collect_blocks(doc, args.clean)

    # 显式标题：把指定段改 title
    if args.title_index is not None:
        if 0 <= args.title_index < len(blocks):
            blocks[args.title_index] = ("title", blocks[args.title_index][1])
    if args.no_title:
        blocks = [("body", t) if k == "title" else (k, t) for k, t in blocks]

    new = Document()
    set_page(new)
    set_normal_style(new)
    n_title = n_h1 = n_h2 = n_body = 0
    for kind, text in blocks:
        emit(new, kind, text)
        if kind == "title":
            n_title += 1
        elif kind == "h1":
            n_h1 += 1
        elif kind == "h2":
            n_h2 += 1
        else:
            n_body += 1

    try:
        new.save(out)
    except PermissionError:
        sys.exit(f"输出文件被占用（可能已在 Word 打开），请关闭后重试：{out}")

    print(f"读取：{src}（doc-type={args.doc_type}）")
    print(f"段落：标题{n_title} 一级{n_h1} 二级{n_h2} 正文{n_body} → 共 {len(blocks)}")
    print(f"已保存：{out}")

    # ---- 校验 eastAsia 是否全部到位 ----
    chk = Document(out)
    bad = 0
    for p in chk.paragraphs:
        for r in p.runs:
            rPr = r._element.find(qn("w:rPr"))
            rf = rPr.find(qn("w:rFonts")) if rPr is not None else None
            if rf is None or rf.get(qn("w:eastAsia")) is None:
                bad += 1
    print(f"校验：缺 eastAsia 字体的 run = {bad}（应为 0）")


if __name__ == "__main__":
    main()
